#!/usr/bin/env python3
"""찬양 슬라이드 제작기 — 3개 국어(영어·한글·중국어 간체) 예배 자막 PPT.

사용법
  python make_slides.py songs/곡.yaml            # PPT + 원고 + 미리보기 + 검수
  python make_slides.py songs/곡.yaml --no-preview
  python make_slides.py a.yaml b.yaml --name "2026-04-12 주일예배"   # 여러 곡을 한 파일로(곡 사이 빈 슬라이드)
  python make_slides.py --init 입력.txt          # 사용자 입력(제목/가사) → songs/{제목}.yaml 뼈대
  python make_slides.py --import-pptx 기존.pptx  # 기존 예배 PPT → 곡별 YAML (새 배치로 다시 만들 때)
  python make_slides.py --download-fonts         # Noto Sans KR/SC를 fonts/에 내려받기(미리보기·측정용)

종료 코드: 0 = 검수 통과, 1 = 검수 실패(출력물은 만들어지지만 고쳐야 함), 2 = 입력 오류
"""
from __future__ import annotations

import argparse
import glob
import os
import re
import shutil
import subprocess
import sys
import tempfile
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path

import yaml
from lxml import etree
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_FILL
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

ROOT = Path(__file__).resolve().parent
EMU_PER_IN = 914400
LANGS = ("en", "ko", "zh")
LANG_LABEL = {"en": "영어", "ko": "한글", "zh": "중국어"}
SHAPE_NAME = {"en": "LYRIC_EN", "ko": "LYRIC_KO", "zh": "LYRIC_ZH"}
ANCHORS = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}
DESIGN_CENTER_RATIO = 0.30  # layout.yaml boxes 기본 좌표가 맞춰진 block_center_ratio
TOL_IN = 0.005

OPEN_BEFORE_CJK = re.compile(r"[(\[{][\u1100-\u11FF\u3130-\u318F\uAC00-\uD7AF\u3400-\u9FFF]")
HANGUL = re.compile(r"[\u1100-\u11FF\u3130-\u318F\uAC00-\uD7AF]")
HAN = re.compile(r"[\u3400-\u4DBF\u4E00-\u9FFF\uF900-\uFAFF]")
LATIN = re.compile(r"[A-Za-z]")
# 찬양 가사에 자주 나오는 번체 전용 글자(간체 검사용)
TRADITIONAL = set("們這為愛與來讓獻從歸頌讚聖靈稱實眾國門開說話時們個樣將遠請謝榮權寶貴憐賜醫療氣軟弱誰處應變認識獨領導願順隨盡無邊環")


class InputError(Exception):
    pass


# ───────────────────────────── 설정 ─────────────────────────────

def load_yaml(path: Path) -> dict:
    with open(path, encoding="utf-8") as f:
        return yaml.safe_load(f) or {}


def load_config(layout_path: Path | None = None, settings_path: Path | None = None):
    layout = load_yaml(layout_path or ROOT / "layout.yaml")
    settings = load_yaml(settings_path or ROOT / "settings.yaml")
    return layout, settings


# ───────────────────────────── 폰트 측정 ─────────────────────────────

FONT_FILES = {
    # (패밀리, 굵게) → 찾을 파일 이름 패턴 (앞쪽 우선). 가변 폰트는 wght 축으로 굵기를 맞춘다.
    ("Noto Sans KR", False): ["NotoSansKR-Regular.ttf", "NotoSansKR-Regular.otf", "NotoSansKR[[]wght[]].ttf",
                              "NotoSansKR-VariableFont_wght.ttf", "NotoSansCJKkr-Regular.otf"],
    ("Noto Sans KR", True): ["NotoSansKR-Bold.ttf", "NotoSansKR-Bold.otf", "NotoSansKR[[]wght[]].ttf",
                             "NotoSansKR-VariableFont_wght.ttf", "NotoSansCJKkr-Bold.otf"],
    ("Noto Sans SC", False): ["NotoSansSC-Regular.ttf", "NotoSansSC-Regular.otf", "NotoSansSC[[]wght[]].ttf",
                              "NotoSansSC-VariableFont_wght.ttf", "NotoSansCJKsc-Regular.otf"],
    ("Noto Sans SC", True): ["NotoSansSC-Bold.ttf", "NotoSansSC-Bold.otf", "NotoSansSC[[]wght[]].ttf",
                             "NotoSansSC-VariableFont_wght.ttf", "NotoSansCJKsc-Bold.otf"],
}
FONT_DOWNLOADS = {
    "NotoSansKR[wght].ttf": "https://raw.githubusercontent.com/google/fonts/main/ofl/notosanskr/NotoSansKR%5Bwght%5D.ttf",
    "NotoSansSC[wght].ttf": "https://raw.githubusercontent.com/google/fonts/main/ofl/notosanssc/NotoSansSC%5Bwght%5D.ttf",
}


def font_dirs() -> list[Path]:
    home = Path.home()
    dirs = [ROOT / "fonts", home / ".fonts", home / ".local/share/fonts", Path("/usr/share/fonts"),
            Path("/usr/local/share/fonts"), home / "Library/Fonts", Path("/Library/Fonts"),
            Path("C:/Windows/Fonts")]
    if os.environ.get("LOCALAPPDATA"):
        dirs.append(Path(os.environ["LOCALAPPDATA"]) / "Microsoft/Windows/Fonts")
    return [d for d in dirs if d.is_dir()]


def find_font_file(family: str, bold: bool) -> Path | None:
    for pattern in FONT_FILES.get((family, bold), []):
        for d in font_dirs():
            hits = sorted(glob.glob(str(d / "**" / pattern), recursive=True))
            if hits:
                return Path(hits[0])
    return None


class Measurer:
    """폰트 파일로 글자 폭과 줄 높이를 잰다. 폰트가 없으면 근사값을 쓴다."""

    REF_PX = 200

    def __init__(self):
        self._fonts: dict = {}
        self._cmaps: dict = {}
        self._line_factor: dict = {}
        self.missing: set[str] = set()

    def _load(self, family: str, bold: bool):
        key = (family, bold)
        if key in self._fonts:
            return self._fonts[key]
        font = None
        path = find_font_file(family, bold)
        if path:
            try:
                from PIL import ImageFont
                font = ImageFont.truetype(str(path), self.REF_PX)
                try:
                    axes = font.get_variation_axes()
                    if axes:
                        font.set_variation_by_axes([700 if bold else 400])
                except Exception:
                    pass
                self._read_metrics(family, path)
            except Exception:
                font = None
        if font is None:
            self.missing.add(f"{family}{' Bold' if bold else ''}")
        self._fonts[key] = font
        return font

    def _read_metrics(self, family: str, path: Path):
        if family in self._cmaps:
            return
        try:
            from fontTools.ttLib import TTFont
            t = TTFont(str(path), lazy=True)
            upm = t["head"].unitsPerEm
            os2 = t["OS/2"]
            # PowerPoint(Windows)는 win 지표로 줄 높이를 잡는다
            self._line_factor[family] = (os2.usWinAscent + os2.usWinDescent) / upm
            self._cmaps[family] = set(t.getBestCmap().keys())
        except Exception:
            pass

    def line_factor(self, family: str) -> float:
        self._load(family, False)
        return self._line_factor.get(family, 1.448)

    def missing_glyphs(self, family: str, text: str) -> list[str]:
        self._load(family, False)
        cmap = self._cmaps.get(family)
        if cmap is None:
            return []
        return sorted({ch for ch in text if not ch.isspace() and ord(ch) not in cmap})

    def width_pt(self, text: str, family: str, bold: bool, size_pt: float) -> float:
        font = self._load(family, bold)
        # 여는 괄호 바로 뒤에 한글·한자가 오면 렌더러가 약 0.7em 띄운다: "(거룩하신" → "( 거룩하신"
        extra = 0.75 * size_pt * len(OPEN_BEFORE_CJK.findall(text))
        if font is not None:
            return font.getlength(text) * size_pt / self.REF_PX + extra
        w = 0.0
        for ch in text:
            if HAN.match(ch) or HANGUL.match(ch):
                w += 1.0
            elif ch == " ":
                w += 0.26
            else:
                w += 0.58 if bold else 0.55
        return w * size_pt + extra


def wrap_line(line: str, lang: str, width_pt: float, measure) -> list[str]:
    """PowerPoint처럼 상자 폭에서 줄을 나눈다 (영어·한글은 단어, 중국어는 글자 단위)."""
    if measure(line) <= width_pt:
        return [line]
    tokens = list(line) if lang == "zh" else re.findall(r"\S+\s*", line)
    out, cur = [], ""
    for tok in tokens:
        cand = cur + tok
        if cur and measure(cand.rstrip()) > width_pt:
            out.append(cur.rstrip())
            cur = tok.lstrip()
        else:
            cur = cand
    if cur.strip():
        out.append(cur.rstrip())
    if len(out) == 2:   # 두 줄로 넘어가면 한 단어만 남지 않게 가운데 근처에서 나눈다
        best = None
        for i in range(1, len(tokens)):
            a, b = "".join(tokens[:i]).rstrip(), "".join(tokens[i:]).strip()
            wa, wb = measure(a), measure(b)
            if a and b and wa <= width_pt and wb <= width_pt and (best is None or max(wa, wb) < best[0]):
                best = (max(wa, wb), [a, b])
        if best:
            out = best[1]
    return out


# ───────────────────────────── 곡 데이터 ─────────────────────────────

@dataclass
class Slide:
    texts: dict                 # lang → 여러 줄 문자열("\n" 구분)
    repeat_of: int | None = None
    kind: str = "lyric"         # lyric | title


@dataclass
class Song:
    title: str
    original_title: str | None
    original_language: str
    divine_name_zh: str
    second_person_zh: str
    credits: dict
    slides: list[Slide]
    source: Path | None = None


def clean_text(value) -> str:
    if value is None:
        return ""
    lines = [ln.strip() for ln in str(value).replace("\r", "").split("\n")]
    return "\n".join(ln for ln in lines if ln)


def join_lines(text: str, max_lines: int) -> str:
    """줄이 max_lines보다 많으면 이웃한 줄끼리 이어 붙여 max_lines줄로 만든다(줄 길이가 고르게)."""
    lines = text.split("\n") if text else []
    if len(lines) <= max_lines:
        return text
    weight = lambda ls: sum(len(x) for x in ls) + len(ls) - 1

    def best(ls, k):
        if k == 1:
            return weight(ls), [ls]
        cands = []
        for i in range(1, len(ls) - k + 2):
            w, rest = best(ls[i:], k - 1)
            cands.append((max(weight(ls[:i]), w), [ls[:i]] + rest))
        return min(cands, key=lambda c: c[0])

    return "\n".join(" ".join(g) for g in best(lines, max_lines)[1])


def load_song(path: Path, settings: dict, layout: dict | None = None) -> Song:
    data = load_yaml(path)
    if not data.get("title"):
        raise InputError("title이 없습니다.")
    lang = str(data.get("original_language", "")).strip()
    if lang not in ("en", "ko"):
        raise InputError("original_language는 en 또는 ko 여야 합니다.")
    raw = data.get("slides") or []
    if not raw:
        raise InputError("slides가 비어 있습니다.")
    slides: list[Slide] = []
    for i, item in enumerate(raw, 1):
        item = item or {}
        rep = item.get("repeat_of")
        texts = {l: clean_text(item.get(l)) for l in LANGS}
        if layout and layout.get("join_lines", True):   # 줄이 많으면 두 줄로 길게 이어 붙임
            texts = {l: join_lines(t, int(layout["boxes"][l].get("max_lines", 2))) for l, t in texts.items()}
        if rep is not None:
            if not isinstance(rep, int) or not (1 <= rep < i):
                raise InputError(f"슬라이드 {i}: repeat_of는 앞선 슬라이드 번호여야 합니다 (현재 {rep!r}).")
            src = slides[rep - 1]
            root = src.repeat_of or rep
            for l in LANGS:
                if texts[l] and texts[l] != src.texts[l]:
                    raise InputError(
                        f"슬라이드 {i}: 후렴 반복인데 {LANG_LABEL[l]} 가사가 슬라이드 {rep}와 다릅니다. "
                        "반복 슬라이드는 비워 두거나 글자 하나까지 같게 쓰세요.")
                texts[l] = src.texts[l]
            rep = root
        slides.append(Slide(texts=texts, repeat_of=rep))
    return Song(
        title=str(data["title"]).strip(),
        original_title=(str(data["original_title"]).strip() if data.get("original_title") else None),
        original_language=lang,
        divine_name_zh=str(data.get("divine_name_zh") or settings.get("divine_name_zh", "神")),
        second_person_zh=str(data.get("second_person_zh") or settings.get("second_person_zh", "祢")),
        credits=data.get("credits") or {},
        slides=slides,
        source=path,
    )


def safe_filename(name: str) -> str:
    name = re.sub(r'[\\/:*?"<>|\n\r\t]', "_", name).strip().strip(".")
    return name or "untitled"


# ───────────────────────────── 입력 → YAML 뼈대 ─────────────────────────────

def detect_lang(line: str) -> str | None:
    if HANGUL.search(line):
        return "ko"
    if HAN.search(line):
        return "zh"
    if LATIN.search(line):
        return "en"
    return None


def parse_repeat(line: str) -> int | None:
    """'(후렴 x2)', '[반복]', '(x3)' 같은 표시면 횟수(없으면 0)를, 표시가 아니면 None."""
    s = line.strip()
    if not s or not re.search(r"후렴|반복|chorus|repeat|[x×]\s*\d", s, re.IGNORECASE):
        return None
    if not (s.startswith(("(", "[")) and s.endswith((")", "]"))) and not re.fullmatch(r"[x×]\s*\d+", s):
        return None
    m = re.search(r"[x×]\s*(\d+)|(\d+)\s*(번|회|times)", s, re.IGNORECASE)
    return int(m.group(1) or m.group(2)) if m else 0   # 0 = 횟수 없이 '반복'만 표시


def parse_raw_input(text: str) -> dict:
    """사용자 입력을 곡 YAML 구조로 바꾼다. 빈 줄 = 슬라이드, 문자로 언어 판별, 반복 표시는 펼친다."""
    lines = text.replace("\r", "").split("\n")
    title = ""
    body: list[str] = []
    for ln in lines:
        m = re.match(r"^\s*(제목|title)\s*[:：]\s*(.+)$", ln, re.IGNORECASE)
        if m and not title:
            title = m.group(2).strip()
        elif re.match(r"^\s*\[\s*가사\s*\]\s*$", ln) or re.match(r"^\s*\(빈 줄.*\)\s*$", ln):
            continue
        else:
            body.append(ln)
    paragraphs, cur = [], []
    for ln in body:
        if ln.strip():
            cur.append(ln.strip())
        elif cur:
            paragraphs.append(cur)
            cur = []
    if cur:
        paragraphs.append(cur)

    slides: list[dict] = []
    notes: list[str] = []
    last_lyric_idx = None
    for para in paragraphs:
        count = None
        texts = {l: [] for l in LANGS}
        for ln in para:
            r = parse_repeat(ln)
            if r is not None:
                count = r
                continue
            lang = detect_lang(ln)
            if lang:
                texts[lang].append(ln)
        has_text = any(texts.values())
        if not has_text:
            # 반복 표시만 있는 단락 → 바로 앞 가사 단락을 그 횟수만큼 다시 배치 ('[반복]'은 1번)
            if count is not None and last_lyric_idx is not None:
                times = count or 1
                for _ in range(times):
                    slides.append({"repeat_of": last_lyric_idx + 1})
                notes.append(f"반복 표시만 있는 단락 → 슬라이드 {last_lyric_idx + 1} 내용을 {times}장 다시 배치")
            continue
        slides.append({l: "\n".join(texts[l]) for l in LANGS} | {"repeat_of": None})
        last_lyric_idx = len(slides) - 1
        count = 2 if count == 0 else count   # 단락 안의 '(반복)' = 총 2번
        if count and count > 1:
            for _ in range(count - 1):
                slides.append({"repeat_of": last_lyric_idx + 1})
            notes.append(f"슬라이드 {last_lyric_idx + 1}: 반복 x{count} → {count - 1}장 추가")

    has_ko = any(s.get("ko") for s in slides)
    has_en = any(s.get("en") for s in slides)
    guess = "ko" if HANGUL.search(title) and has_ko else ("en" if has_en and not HANGUL.search(title) else "")
    return {
        "title": title,
        "original_title": None,
        "original_language": guess or "TODO(en|ko)",
        "divine_name_zh": None,
        "second_person_zh": None,
        "slides": slides,
        "_notes": notes,
    }


def dump_song_yaml(data: dict) -> str:
    out = ["# 곡 데이터 — 빈 칸(TODO)을 채운 뒤 make_slides.py로 렌더링", f"title: {yaml_str(data['title'])}"]
    out.append(f"original_title: {yaml_str(data.get('original_title'))}   # 영어 원곡일 때 원제")
    out.append(f"original_language: {yaml_str(data.get('original_language'))}   # en | ko")
    out.append(f"divine_name_zh: {yaml_str(data.get('divine_name_zh'))}   # 비우면 settings.yaml 값")
    out.append(f"second_person_zh: {yaml_str(data.get('second_person_zh'))}")
    out.append("credits:   # CCLI 표기용(선택)")
    for k in ("authors", "copyright", "ccli_song_number"):
        out.append(f"  {k}: {yaml_str((data.get('credits') or {}).get(k))}")
    out.append("slides:")
    for i, s in enumerate(data["slides"], 1):
        if s.get("repeat_of") and not any(s.get(l) for l in LANGS):
            out.append(f"  - repeat_of: {s['repeat_of']}   # 슬라이드 {i}: 후렴 반복")
            continue
        out.append(f"  - # 슬라이드 {i}")
        for l in LANGS:
            val = s.get(l) or "TODO"
            out.append(f"    {l}: |-")
            out.extend(f"      {ln}" for ln in val.split("\n"))
        out.append("    repeat_of: null")
    return "\n".join(out) + "\n"


def yaml_str(v) -> str:
    if v is None or v == "":
        return "null"
    return yaml.safe_dump(v, allow_unicode=True, default_style='"').strip()


# ───────────────────────────── 배치 계산 ─────────────────────────────

@dataclass
class Box:
    lang: str
    x: float
    y: float
    w: float
    h: float
    size: float
    lines: list[str]            # 상자 폭으로 감싼 뒤의 실제 줄
    text_h: float               # 글자가 차지하는 높이(in)

    @property
    def bottom(self):
        return self.y + self.h


@dataclass
class Placement:
    boxes: dict
    ok: bool
    shrunk: bool = False
    shifted_in: float = 0.0
    problem: str = ""


def text_height_in(n_lines: int, size: float, family: str, layout: dict, m: Measurer) -> float:
    em = float(layout.get("line_height_em") or m.line_factor(family))
    return n_lines * size * em * float(layout.get("line_spacing", 1.1)) / 72.0


def base_boxes(layout: dict) -> dict:
    H = layout["slide"]["height_in"]
    offset = (float(layout.get("block_center_ratio", DESIGN_CENTER_RATIO)) - DESIGN_CENTER_RATIO) * H
    out = {}
    for l in LANGS:
        b = dict(layout["boxes"][l])
        b["y"] = float(b["y"]) + offset
        out[l] = b
    return out


def fit_slide(texts: dict, layout: dict, m: Measurer, top_limit_in: float | None = None) -> Placement:
    """세 상자를 배치한다. 순서: 기준 좌표 → 넘치면 상자 늘림 → 금지 구역에 닿으면 위로 이동 → 그래도 안 되면 축소."""
    H = layout["slide"]["height_in"]
    limit = float(layout.get("no_text_below_ratio", 0.5)) * H
    top_limit = float(layout.get("top_margin_in", 0.2)) if top_limit_in is None else top_limit_in
    base = base_boxes(layout)
    gap_en = base["ko"]["y"] - (base["en"]["y"] + base["en"]["h"])
    gap_zh = base["zh"]["y"] - (base["ko"]["y"] + base["ko"]["h"])
    ko_center = base["ko"]["y"] + base["ko"]["h"] / 2

    last = None
    tried = set()
    for step in range(0, 400):
        scale = 1.0 - step * 0.0025
        sizes = {}
        for l in LANGS:
            b = base[l]
            sizes[l] = max(float(b["min_size"]), round(float(b["size"]) * scale * 2) / 2)
        key = tuple(sizes[l] for l in LANGS)
        if key in tried:
            if all(sizes[l] == float(base[l]["min_size"]) for l in LANGS):
                break
            continue
        tried.add(key)

        boxes, too_many = {}, []
        for l in LANGS:
            b = base[l]
            family, bold = b["font"], bool(b.get("bold"))
            width_pt = float(b["w"]) * 72 * 0.98
            wrapped: list[str] = []
            for ln in (texts.get(l) or "").split("\n"):
                if ln:
                    wrapped += wrap_line(ln, l, width_pt, lambda s: m.width_pt(s, family, bold, sizes[l]))
            if len(wrapped) > int(b.get("max_lines", 2)):
                too_many.append(l)
            th = text_height_in(len(wrapped), sizes[l], family, layout, m) * 1.02 if wrapped else 0.0
            boxes[l] = Box(l, float(b["x"]), 0.0, float(b["w"]), max(float(b["h"]), th), sizes[l], wrapped, th)

        # 한글 상자 중심 고정, 영어는 위로, 중국어는 아래로 붙인다
        ko = boxes["ko"]
        ko.y = ko_center - ko.h / 2
        boxes["en"].y = ko.y - gap_en - boxes["en"].h
        boxes["zh"].y = ko.bottom + gap_zh
        shift = max(0.0, boxes["zh"].bottom - limit)            # 금지 구역에 닿으면 위로
        if boxes["en"].y - shift < top_limit:                      # 위로 넘치면 아래 여유만큼 내림
            shift = max(boxes["en"].y - top_limit, boxes["zh"].bottom - limit)
        for b in boxes.values():
            b.y -= shift
        top = boxes["en"].y
        fits = not too_many and top >= top_limit - 1e-9
        placement = Placement({l: boxes[l] for l in LANGS}, fits, shrunk=step > 0, shifted_in=shift)
        if fits:
            return placement
        problems = []
        if too_many:
            problems.append(", ".join(LANG_LABEL[l] for l in too_many) + " 줄 수 초과")
        if top < top_limit - 1e-9:
            problems.append("세 줄이 안전 구역에 다 들어가지 않음")
        placement.problem = " / ".join(problems)
        last = placement
    last.ok = False
    # 들어가지 않는 경우에도 화면 위로는 넘기지 않는다(대신 아래 금지 구역에 걸쳐 보이므로 미리보기에서 바로 드러남)
    drop = max(0.0, top_limit - last.boxes["en"].y)
    for b in last.boxes.values():
        b.y += drop
    last.shifted_in -= drop
    return last


# ───────────────────────────── PPTX 작성 ─────────────────────────────

def style_run(run, font: str, size: float, bold: bool, lang: str, color: str):
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", lang)
    rPr.set("altLang", "en-US")
    rPr.set("sz", str(int(round(size * 100))))
    rPr.set("b", "1" if bold else "0")
    rPr.set("dirty", "0")
    for tag in ("a:solidFill", "a:latin", "a:ea", "a:cs"):
        for el in rPr.findall(qn(tag)):
            rPr.remove(el)
    fill = etree.SubElement(rPr, qn("a:solidFill"))
    etree.SubElement(fill, qn("a:srgbClr")).set("val", color)
    for tag in ("a:latin", "a:ea", "a:cs"):
        etree.SubElement(rPr, qn(tag)).set("typeface", font)


def add_text(slide, name, x, y, w, h, text, font, size, bold, lang, color, anchor="top", align=PP_ALIGN.CENTER,
             line_spacing=1.1):
    tb = slide.shapes.add_textbox(Emu(round(x * EMU_PER_IN)), Emu(round(y * EMU_PER_IN)),
                                  Emu(round(w * EMU_PER_IN)), Emu(round(h * EMU_PER_IN)))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = ANCHORS[anchor]
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        style_run(p.add_run(), font, size, bold, lang, color)
        p.runs[0].text = line
    return tb


@dataclass
class RenderPlan:
    kind: str
    texts: dict
    placement: Placement
    repeat_of: int | None
    extras: list = field(default_factory=list)   # [{"kind", "x", "y", "w", "h", ...}] 상단 부가 요소


def text_rects(pl: Placement, m: Measurer, layout: dict) -> list[tuple]:
    """상자 안에서 글자가 실제로 차지하는 영역(가운데 정렬·세로 정렬 반영)."""
    rects = []
    for l in LANGS:
        b = pl.boxes[l]
        if not b.lines:
            continue
        cfg = layout["boxes"][l]
        wmax = max(m.width_pt(t, cfg["font"], bool(cfg.get("bold")), b.size) for t in b.lines) / 72
        anchor = cfg.get("anchor", "top")
        top = b.y if anchor == "top" else (b.bottom - b.text_h if anchor == "bottom" else b.y + (b.h - b.text_h) / 2)
        cx = b.x + b.w / 2
        rects.append((cx - wmax / 2, top, cx + wmax / 2, top + b.text_h))
    return rects


def overlaps(a, b) -> bool:
    return a[0] < b[2] and b[0] < a[2] and a[1] < b[3] and b[1] < a[3]


def extras_for(kind: str, idx: int, total: int, song: Song, layout: dict, settings: dict, m: Measurer) -> list[dict]:
    ex = layout.get("extras", {})
    W = layout["slide"]["width_in"]
    top, h = float(ex.get("band_top_in", 0.08)), float(ex.get("band_height_in", 0.42))
    out, left = [], 0.25
    logo = settings.get("logo") or {}
    if logo.get("enabled") and logo.get("path"):
        path = Path(logo["path"]) if Path(logo["path"]).is_absolute() else ROOT / logo["path"]
        if path.exists():
            try:
                from PIL import Image
                with Image.open(path) as im:
                    w = h * im.width / im.height
            except Exception:
                w = h
            out.append({"kind": "logo", "path": path, "x": left, "y": top, "w": w, "h": h})
            left += w + 0.15
    if (settings.get("slide_number") or {}).get("enabled") and kind == "lyric":
        size = float(ex.get("slide_number_font_size", 12))
        out.append({"kind": "number", "x": left, "y": top, "w": size * 2.5 / 72, "h": h})
    if (settings.get("ccli") or {}).get("enabled") and idx == total - 1:
        size, cw = float(ex.get("ccli_font_size", 10)), float(ex.get("ccli_width_in", 6.0))
        text = ccli_text(song, settings)
        w = min(cw, m.width_pt(text, "Noto Sans KR", False, size) / 72 + 0.05)
        out.append({"kind": "ccli", "text": text, "x": W - 0.25 - cw, "y": top, "w": cw, "h": h,
                    "ink": (W - 0.25 - w, top, W - 0.25, top + h)})
    return out


def plan_song(song: Song, layout: dict, settings: dict, m: Measurer) -> list[RenderPlan]:
    items: list[tuple[str, dict, int | None]] = []
    if (settings.get("title_slide") or {}).get("enabled"):
        items.append(("title", {"ko": song.title,
                                "en": song.original_title or "",
                                "zh": str(song.credits.get("title_zh") or "")}, None))
    for s in song.slides:
        items.append(("lyric", s.texts, s.repeat_of))
    plans = []
    for idx, (kind, texts, rep) in enumerate(items):
        extras = extras_for(kind, idx, len(items), song, layout, settings, m)
        pl = fit_slide(texts, layout, m)
        # 부가 요소와 글자가 겹칠 때만 가사를 띠 아래로 내린다
        ink = [e.get("ink", (e["x"], e["y"], e["x"] + e["w"], e["y"] + e["h"])) for e in extras]
        if ink and any(overlaps(a, b) for a in ink for b in text_rects(pl, m, layout)):
            pl = fit_slide(texts, layout, m, max(e["y"] + e["h"] for e in extras) + 0.05)
        plans.append(RenderPlan(kind, texts, pl, rep, extras))
    return plans


def ccli_text(song: Song, settings: dict) -> str:
    c = song.credits
    parts = [song.original_title or song.title]
    if c.get("authors"):
        parts.append(str(c["authors"]))
    if c.get("copyright"):
        parts.append(f"© {c['copyright']}")
    if c.get("ccli_song_number"):
        parts.append(f"CCLI 곡번호 {c['ccli_song_number']}")
    lic = (settings.get("ccli") or {}).get("license_number")
    if lic:
        parts.append(f"CCLI 라이선스 {lic}")
    return " / ".join(parts)


def build_pptx(entries: list[tuple[Song, list[RenderPlan]]], layout: dict, settings: dict, out_path: Path,
               separators: bool = True):
    """곡들을 한 파일로 만든다. 곡 사이에는 빈 검정 슬라이드를 넣는다(separators)."""
    W, H = layout["slide"]["width_in"], layout["slide"]["height_in"]
    color = str(layout.get("text_color", "FFFFFF"))
    bg = str(layout["slide"].get("background", "000000"))
    spacing = float(layout.get("line_spacing", 1.1))
    ex = layout.get("extras", {})
    base = base_boxes(layout)
    prs = Presentation()
    prs.slide_width = Emu(round(W * EMU_PER_IN))
    prs.slide_height = Emu(round(H * EMU_PER_IN))
    blank = prs.slide_layouts[6]

    def new_slide():
        sl = prs.slides.add_slide(blank)
        sl.background.fill.solid()
        sl.background.fill.fore_color.rgb = RGBColor.from_string(bg)
        return sl

    for song_idx, (song, plans) in enumerate(entries):
        if song_idx and separators:
            new_slide()
        build_song_slides(new_slide, song, plans, layout, settings, base, color, spacing, ex)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_path))


def build_song_slides(new_slide, song, plans, layout, settings, base, color, spacing, ex):
    lyric_total = sum(1 for p in plans if p.kind == "lyric")
    lyric_no = 0
    for plan in plans:
        slide = new_slide()
        for l in LANGS:
            text = plan.texts.get(l) or ""
            if not text:
                continue
            b, cfg = plan.placement.boxes[l], base[l]
            name = SHAPE_NAME[l] if plan.kind == "lyric" else f"TITLE_{l.upper()}"
            text = "\n".join(b.lines) or text   # 계산한 줄바꿈을 그대로 넣어 PowerPoint가 다르게 감싸지 않게 한다
            add_text(slide, name, b.x, b.y, b.w, b.h, text, cfg["font"], b.size, bool(cfg.get("bold")),
                     cfg["lang"], color, cfg.get("anchor", "top"), line_spacing=spacing)
        if plan.kind == "lyric":
            lyric_no += 1
        for e in plan.extras:
            if e["kind"] == "logo":
                pic = slide.shapes.add_picture(str(e["path"]), Emu(round(e["x"] * EMU_PER_IN)),
                                               Emu(round(e["y"] * EMU_PER_IN)), height=Emu(round(e["h"] * EMU_PER_IN)))
                pic.name = "EXTRA_LOGO"
            elif e["kind"] == "number":
                add_text(slide, "EXTRA_NUMBER", e["x"], e["y"], e["w"], e["h"], f"{lyric_no}",
                         "Noto Sans KR", float(ex.get("slide_number_font_size", 12)), False, "ko-KR",
                         str(ex.get("slide_number_color", "808080")), "top", PP_ALIGN.LEFT, 1.0)
            elif e["kind"] == "ccli":
                add_text(slide, "EXTRA_CCLI", e["x"], e["y"], e["w"], e["h"], e["text"],
                         "Noto Sans KR", float(ex.get("ccli_font_size", 10)), False, "ko-KR",
                         str(ex.get("ccli_color", "A6A6A6")), "top", PP_ALIGN.RIGHT, 1.0)
        if (settings.get("notes") or {}).get("enabled", True) and plan.kind == "lyric":
            note = f"슬라이드 {lyric_no} / 총 {lyric_total}"
            if plan.repeat_of:
                note += " (후렴 반복)"
            slide.notes_slide.notes_text_frame.text = note


# ───────────────────────────── 원고 ─────────────────────────────

def build_manuscript(song: Song, layout: dict) -> str:
    title = song.title
    if song.original_language == "en" and song.original_title and song.original_title != song.title:
        title = f"{song.title} ({song.original_title})"
    out = [f"제목: {title}",
           f"원곡 언어: {'영어' if song.original_language == 'en' else '한글'}",
           f"슬라이드 수: {len(song.slides)}", ""]
    for i, s in enumerate(song.slides, 1):
        out.append(f"슬라이드 {i}" + (" (후렴 반복)" if s.repeat_of else ""))
        for l in LANGS:
            out.append(f"{LANG_LABEL[l]}: " + " / ".join(s.texts[l].split("\n")))
        out.append("")
    b = layout["boxes"]
    pct = round(float(layout.get("block_center_ratio", 0.3)) * 100)
    free = round((1 - float(layout.get("no_text_below_ratio", 0.5))) * 100)
    out += ["디자인 적용 요약",
            f"1) 배경: 전체 검정(#{layout['slide'].get('background', '000000')}), 16:9",
            f"2) 폰트·위치: 영어 {b['en']['size']}pt / 한글 {b['ko']['size']}pt Bold / 중국어 {b['zh']['size']}pt "
            f"(Noto Sans KR·SC), 텍스트 블록을 화면 상단 {pct}% 지점에 배치해 하단 {free}%를 비움",
            "3) 분할: 사용자가 나눈 단락 = 슬라이드 1장, 후렴은 반복 배치"]
    return "\n".join(out) + "\n"


# ───────────────────────────── 검수 ─────────────────────────────

@dataclass
class Report:
    failures: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    info: list[str] = field(default_factory=list)
    pptx: Path | None = None
    manuscript: Path | None = None
    previews: list[Path] = field(default_factory=list)

    @property
    def ok(self):
        return not self.failures


def check_content(song: Song, layout: dict, m: Measurer, rep: Report, prefix: str = ""):
    """번역·표기 규칙 중 스크립트로 확인할 수 있는 것."""
    other = "上帝" if song.divine_name_zh == "神" else "神"
    first_text = {}
    for i, s in enumerate(song.slides, 1):
        for l in LANGS:
            t = s.texts[l]
            if not t or t.upper().startswith("TODO"):
                rep.failures.append(f"{prefix}슬라이드 {i}: {LANG_LABEL[l]} 줄이 비어 있음")
                continue
            if l == "en" and (HANGUL.search(t) or HAN.search(t)):
                rep.failures.append(f"{prefix}슬라이드 {i}: 영어 줄에 한글/한자가 섞임")
            if l == "ko" and not HANGUL.search(t):
                rep.failures.append(f"{prefix}슬라이드 {i}: 한글 줄에 한글이 없음")
            if l == "zh":
                if not HAN.search(t) or HANGUL.search(t):
                    rep.failures.append(f"{prefix}슬라이드 {i}: 중국어 줄이 중국어가 아님")
                trad = sorted({ch for ch in t if ch in TRADITIONAL})
                if trad:
                    rep.failures.append(f"{prefix}슬라이드 {i}: 번체자 의심 {''.join(trad)} — 간체로 바꾸세요")
                if other in t:
                    rep.failures.append(f"{prefix}슬라이드 {i}: 신명 표기 불일치 — '{song.divine_name_zh}'로 통일해야 하는데 '{other}' 사용")
                pron_other = "你" if song.second_person_zh == "祢" else "祢"
                if pron_other in t:
                    rep.warnings.append(f"{prefix}슬라이드 {i}: 2인칭이 '{pron_other}' — 하나님을 가리키면 '{song.second_person_zh}'로")
            family = layout["boxes"][l]["font"]
            miss = m.missing_glyphs(family, t)
            if miss:
                rep.failures.append(f"{prefix}슬라이드 {i}: {family}에 없는 글자(두부 □ 위험) {''.join(miss)}")
            rec = int(layout["boxes"][l].get("chars_per_line", 99))
            for ln in t.split("\n"):
                n = len(ln.strip()) if l == "en" else len(re.sub(r"\s", "", ln))
                if n > rec:
                    rep.warnings.append(f"{prefix}슬라이드 {i}: {LANG_LABEL[l]} 한 줄 {n}자 (권장 {rec}자) — \"{ln}\"")
        if s.repeat_of:
            orig = first_text.get(s.repeat_of) or song.slides[s.repeat_of - 1].texts
            if any(orig[l] != s.texts[l] for l in LANGS):
                rep.failures.append(f"{prefix}슬라이드 {i}: 후렴 반복 내용이 슬라이드 {s.repeat_of}와 다름")
        else:
            first_text[i] = s.texts


def check_plans(plans: list[RenderPlan], layout: dict, rep: Report, prefix: str = ""):
    n = 0
    for p in plans:
        if p.kind == "lyric":
            n += 1
        label = prefix + (f"슬라이드 {n}" if p.kind == "lyric" else "제목 슬라이드")
        if not p.placement.ok:
            rep.failures.append(f"{label}: 최소 글자 크기에서도 넘침 ({p.placement.problem}) — 단락을 나눌지 결정 필요")
            continue
        changes = []
        if p.placement.shifted_in > 0.001:
            changes.append(f"블록 {p.placement.shifted_in:.2f}in 위로")
        elif p.placement.shifted_in < -0.001:
            changes.append(f"블록 {-p.placement.shifted_in:.2f}in 아래로")
        if p.placement.shrunk:
            sizes = "/".join(f"{p.placement.boxes[l].size:g}" for l in LANGS)
            changes.append(f"글자 크기 조정 영·한·중 {sizes}pt")
        if changes:
            rep.info.append(f"{label}: " + ", ".join(changes))


def verify_pptx(path: Path, songs: list[Song], layout: dict, settings: dict, m: Measurer,
                separators: bool = True) -> list[str]:
    """만들어진 .pptx를 다시 읽어 §8.1 항목을 검사한다. 실패 메시지 목록을 돌려준다."""
    fails: list[str] = []
    prs = Presentation(str(path))
    H_emu = prs.slide_height
    limit_emu = float(layout.get("no_text_below_ratio", 0.5)) * H_emu
    title_on = 1 if (settings.get("title_slide") or {}).get("enabled") else 0
    expected = sum(len(sg.slides) + title_on for sg in songs) + (len(songs) - 1 if separators else 0)
    multi = len(songs) > 1
    song_idx = 0
    if len(prs.slides) != expected:
        fails.append(f"슬라이드 수 {len(prs.slides)}장 ≠ 기대 {expected}장")
    if abs(prs.slide_width / prs.slide_height - 16 / 9) > 0.01:
        fails.append("화면 비율이 16:9가 아님")
    base = base_boxes(layout)
    lyric_no = 0
    for si, slide in enumerate(prs.slides, 1):
        names = {sh.name: sh for sh in slide.shapes}
        if not names and separators and multi:          # 곡 사이 빈 슬라이드
            song_idx += 1
            lyric_no = 0
            label = f"{si}번째 장(곡 구분)"
        else:
            is_lyric = not any(k.startswith("TITLE_") for k in names)
            if is_lyric:
                lyric_no += 1
            label = f"슬라이드 {lyric_no}" if is_lyric else "제목 슬라이드"
            if multi:
                label = f"[{songs[min(song_idx, len(songs) - 1)].title}] {label}"
        # 배경
        if slide.follow_master_background or slide.background.fill.type != MSO_FILL.SOLID or \
                str(slide.background.fill.fore_color.rgb) != str(layout["slide"].get("background", "000000")).upper():
            fails.append(f"{label}: 배경이 #000000이 아님")
        if not names:
            continue
        # 세 줄
        if is_lyric:
            for l in LANGS:
                sh = names.get(SHAPE_NAME[l])
                if sh is None or not sh.text_frame.text.strip():
                    fails.append(f"{label}: {LANG_LABEL[l]} 줄 없음")
        for sh in slide.shapes:
            # 금지 구역
            if sh.top + sh.height > limit_emu + TOL_IN * EMU_PER_IN:
                fails.append(f"{label}: '{sh.name}' 상자가 화면 {layout.get('no_text_below_ratio', 0.5):.0%} 아래로 내려감")
            if sh.top < 0:
                fails.append(f"{label}: '{sh.name}' 상자가 화면 위로 벗어남")
            if not sh.has_text_frame:
                continue
            lang_key = next((l for l in LANGS if sh.name.endswith(l.upper())), None)
            if lang_key is None:
                continue
            cfg = base[lang_key]
            runs = [r for p in sh.text_frame.paragraphs for r in p.runs]
            for r in runs:
                rPr = r._r.find(qn("a:rPr"))
                size = int(rPr.get("sz")) / 100
                if size < float(cfg["min_size"]) - 1e-6:
                    fails.append(f"{label}: {LANG_LABEL[lang_key]} {size:g}pt < 하한 {cfg['min_size']}pt")
                faces = {t: (rPr.find(qn(f"a:{t}")).get("typeface") if rPr.find(qn(f"a:{t}")) is not None else None)
                         for t in ("latin", "ea")}
                if faces["latin"] != cfg["font"] or faces["ea"] != cfg["font"]:
                    fails.append(f"{label}: {LANG_LABEL[lang_key]} 글꼴 {faces} ≠ {cfg['font']}")
                if rPr.get("lang") != cfg["lang"]:
                    fails.append(f"{label}: {LANG_LABEL[lang_key]} 언어 {rPr.get('lang')} ≠ {cfg['lang']}")
                if lang_key == "zh" and (faces["ea"] != "Noto Sans SC" or rPr.get("lang") != "zh-CN"):
                    fails.append(f"{label}: 중국어는 Noto Sans SC + zh-CN 이어야 함")
            # 넘침: 상자 폭으로 다시 감싸 높이를 잰다
            if runs:
                size = int(runs[0]._r.find(qn("a:rPr")).get("sz")) / 100
                bold = bool(cfg.get("bold"))
                w_pt = sh.width / EMU_PER_IN * 72 * 0.98
                lines = []
                for p in sh.text_frame.paragraphs:
                    t = "".join(r.text for r in p.runs)
                    lines += wrap_line(t, lang_key, w_pt, lambda s: m.width_pt(s, cfg["font"], bold, size))
                need = text_height_in(len(lines), size, cfg["font"], layout, m)
                if need > sh.height / EMU_PER_IN + TOL_IN:
                    fails.append(f"{label}: {LANG_LABEL[lang_key]} 글자가 상자를 넘침 ({need:.2f}in > {sh.height / EMU_PER_IN:.2f}in)")
                if len(lines) > int(cfg.get("max_lines", 2)):
                    fails.append(f"{label}: {LANG_LABEL[lang_key]} {len(lines)}줄 (최대 {cfg['max_lines']}줄)")
    return fails


# ───────────────────────────── 미리보기 ─────────────────────────────

def find_soffice() -> str | None:
    for name in ("soffice", "libreoffice"):
        p = shutil.which(name)
        if p:
            return p
    for p in ("/Applications/LibreOffice.app/Contents/MacOS/soffice",
              "C:/Program Files/LibreOffice/program/soffice.exe"):
        if Path(p).exists():
            return p
    return None


def pptx_to_pdf(pptx: Path, workdir: Path) -> Path:
    soffice = find_soffice()
    if not soffice:
        raise RuntimeError("LibreOffice(soffice)를 찾을 수 없음")
    profile = workdir / "lo-profile"
    cmd = [soffice, f"-env:UserInstallation={profile.as_uri()}", "--headless", "--convert-to", "pdf",
           "--outdir", str(workdir), str(pptx)]
    subprocess.run(cmd, check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=240)
    pdf = workdir / (pptx.stem + ".pdf")
    if not pdf.exists():
        raise RuntimeError("PDF 변환 실패")
    return pdf


def render_previews(pptx: Path, out_dir: Path, stem: str, layout: dict, settings: dict, rep: Report):
    try:
        import pymupdf as fitz
        from PIL import Image, ImageDraw, ImageFont
    except ImportError as e:
        rep.warnings.append(f"미리보기 생략: {e.name} 미설치 (pip install -r requirements.txt)")
        return
    width_px = int((settings.get("preview") or {}).get("width_px", 1600))
    ratio = float(layout.get("no_text_below_ratio", 0.5))
    out_dir.mkdir(parents=True, exist_ok=True)
    for old in out_dir.glob(f"{glob.escape(stem)}_[0-9][0-9].png"):
        old.unlink()
    with tempfile.TemporaryDirectory() as td:
        try:
            pdf = pptx_to_pdf(pptx, Path(td))
        except Exception as e:
            rep.warnings.append(f"미리보기 생략: {e}")
            return
        doc = fitz.open(str(pdf))
        foreign = set()
        label_font = None
        kr = find_font_file("Noto Sans KR", True)
        if kr:
            try:
                label_font = ImageFont.truetype(str(kr), max(18, width_px // 60))
                if label_font.get_variation_axes():
                    label_font.set_variation_by_axes([700])
            except Exception:
                label_font = None
        lowest = 0.0
        for i, page in enumerate(doc, 1):
            for f in page.get_fonts():
                name = f[3].split("+")[-1]
                if not re.search(r"NotoSans(KR|SC)|NotoSans-?(KR|SC)|Noto ?Sans ?(KR|SC)", name.replace(" ", "")):
                    foreign.add(name)
            zoom = width_px / page.rect.width
            pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
            img = img.crop((0, 0, img.width, min(img.height, int(page.rect.height * zoom))))  # 반올림으로 생긴 가장자리 줄 제거
            # 자동 확인: 렌더링된 줄 수와 언어 사이 겹침
            rendered = []
            for blk in page.get_text("dict")["blocks"]:
                for ln in blk.get("lines", []):
                    t = "".join(sp["text"] for sp in ln["spans"]).strip()
                    lang = detect_lang(t)
                    if lang:
                        # 줄 상자는 글꼴 줄 높이(1.45em)라 이웃 줄과 겹쳐 보이므로, 기준선에서 실제 글자 높이만 잡는다
                        size = max(sp["size"] for sp in ln["spans"])
                        base = max(sp["origin"][1] for sp in ln["spans"])
                        x0, _, x1, _ = ln["bbox"]
                        rendered.append((lang, fitz.Rect(x0, base - 0.85 * size, x1, base + 0.15 * size), t))
            for l in LANGS:
                n = sum(1 for r in rendered if r[0] == l)
                mx = int(layout["boxes"][l].get("max_lines", 2))
                if n > mx:
                    rep.failures.append(f"미리보기 {i}쪽: {LANG_LABEL[l]} {n}줄로 줄바꿈됨 (최대 {mx}줄)")
            for a in range(len(rendered)):
                for b in range(a + 1, len(rendered)):
                    ra, rb = rendered[a], rendered[b]
                    if ra[0] != rb[0] and (ra[1] & rb[1]).height > 1.0 and (ra[1] & rb[1]).width > 1.0:
                        rep.failures.append(f"미리보기 {i}쪽: {LANG_LABEL[ra[0]]}·{LANG_LABEL[rb[0]]} 글자가 겹침")
            # 자동 확인: 금지 구역에 밝은 픽셀(글자)이 있는가
            gray = img.convert("L")
            cut = int(img.height * ratio)
            if gray.crop((0, cut, img.width, img.height)).getextrema()[1] > 40:
                rep.failures.append(f"미리보기 {i}쪽: 화면 하단 {1 - ratio:.0%} 구역에 글자가 그려짐")
            bbox = gray.point(lambda v: 255 if v > 40 else 0).getbbox()
            if bbox:
                lowest = max(lowest, bbox[3] / img.height)
            # 검수용 표시: 하단 반투명 빨간 박스
            over = Image.new("RGBA", img.size, (0, 0, 0, 0))
            d = ImageDraw.Draw(over)
            d.rectangle((0, cut, img.width, img.height), fill=(255, 0, 0, 85))
            d.line((0, cut, img.width, cut), fill=(255, 60, 60, 255), width=max(2, width_px // 400))
            label = f"싱어 가림 구역 (화면 하단 {1 - ratio:.0%})"
            d.text((img.width // 2, cut + (img.height - cut) // 2), label, fill=(255, 255, 255, 230),
                   font=label_font, anchor="mm")
            d.text((width_px // 80, img.height - width_px // 80), f"{stem} — {i}/{len(doc)}",
                   fill=(255, 255, 255, 180), font=label_font, anchor="ls")
            final = Image.alpha_composite(img.convert("RGBA"), over).convert("RGB")
            path = out_dir / f"{stem}_{i:02d}.png"
            final.save(path)
            rep.previews.append(path)
        if foreign:
            rep.warnings.append("미리보기에서 Noto Sans KR/SC 대신 다른 폰트 사용: " + ", ".join(sorted(foreign))
                                + " — 이 PC에 폰트 설치 필요")
        rep.info.append(f"미리보기: 가장 낮은 글자 = 화면 높이의 {lowest:.0%} 지점 (한계 {ratio:.0%})")


# ───────────────────────────── 실행 ─────────────────────────────

def run(song_paths, out_dir: Path | None = None, preview: bool | None = None,
        layout_path: Path | None = None, settings_path: Path | None = None,
        name: str | None = None, separators: bool = True) -> Report:
    """곡 하나 또는 여러 곡(예배 순서대로)을 한 .pptx로 만든다."""
    layout, settings = load_config(layout_path, settings_path)
    rep = Report()
    if isinstance(song_paths, (str, Path)):
        song_paths = [song_paths]
    songs = [load_song(Path(sp), settings, layout) for sp in song_paths]
    m = Measurer()
    out_dir = Path(out_dir) if out_dir else ROOT / settings.get("output_dir", "output")
    stem = safe_filename(name or songs[0].title)
    multi = len(songs) > 1

    entries = []
    for sg in songs:
        prefix = f"[{sg.title}] " if multi else ""
        check_content(sg, layout, m, rep, prefix)
        plans = plan_song(sg, layout, settings, m)
        check_plans(plans, layout, rep, prefix)
        entries.append((sg, plans))
    if m.missing:
        rep.warnings.append("측정용 폰트 파일 없음(근사값 사용): " + ", ".join(sorted(m.missing))
                            + " — python make_slides.py --download-fonts")

    rep.pptx = out_dir / f"{stem}.pptx"
    build_pptx(entries, layout, settings, rep.pptx, separators)
    rep.manuscript = out_dir / f"{stem}_원고.txt"
    rep.manuscript.write_text(("\n" + "─" * 40 + "\n\n").join(build_manuscript(sg, layout) for sg in songs),
                              encoding="utf-8")
    rep.failures += verify_pptx(rep.pptx, songs, layout, settings, m, separators)

    if preview is None:
        preview = (settings.get("preview") or {}).get("enabled", True)
    if preview:
        render_previews(rep.pptx, out_dir / "preview", stem, layout, settings, rep)
    return rep


# ───────────────────────────── 기존 PPT 가져오기 ─────────────────────────────

def shape_lang(text: str) -> str | None:
    counts = {"ko": len(HANGUL.findall(text)), "zh": len(HAN.findall(text)), "en": len(LATIN.findall(text)) / 4}
    best = max(counts, key=counts.get)
    return best if counts[best] > 0 else None


def import_pptx(path: Path, dest_dir: Path, prefix: str | None = None) -> list[Path]:
    """기존 예배 PPT를 곡별 YAML로 나눈다. 빈 슬라이드 = 곡 구분, 글상자는 문자로 언어 판별."""
    prs = Presentation(str(path))
    songs: list[list[dict]] = [[]]
    for slide in prs.slides:
        texts = {l: [] for l in LANGS}
        for sh in sorted((x for x in slide.shapes if x.has_text_frame), key=lambda x: x.top or 0):
            if (sh.height or 0) < 0.3 * EMU_PER_IN:      # 슬라이드 번호 같은 작은 글상자 제외
                continue
            raw = sh.text_frame.text.replace("\v", "\n")
            lines = [re.sub(r"\s+", " ", ln).strip() for ln in raw.split("\n")]
            lines = [ln for ln in lines if ln]
            lang = shape_lang(" ".join(lines))
            if lang:
                texts[lang] += lines
        if not any(texts.values()):
            if songs[-1]:
                songs.append([])
            continue
        songs[-1].append({l: "\n".join(v) for l, v in texts.items()})
    songs = [sg for sg in songs if sg]
    dest_dir.mkdir(parents=True, exist_ok=True)
    prefix = prefix or path.stem
    out = []
    for n, slides in enumerate(songs, 1):
        first = next((s["ko"] for s in slides if s["ko"]), slides[0]["en"] or "곡").split("\n")[0]
        title = f"{prefix} {n:02d} {first[:20]}".strip()
        seen: dict[tuple, int] = {}
        items = []
        for i, s in enumerate(slides, 1):
            key = tuple(s[l] for l in LANGS)
            if key in seen:
                items.append({"repeat_of": seen[key]})
            else:
                seen[key] = i
                items.append(s | {"repeat_of": None})
        zh_all = " ".join(s.get("zh", "") for s in slides)
        data = {"title": title, "original_title": None, "original_language": "ko",
                "divine_name_zh": "上帝" if "上帝" in zh_all and "神" not in zh_all else None,
                "second_person_zh": "你" if "你" in zh_all and "祢" not in zh_all else None,
                "slides": items}
        target = dest_dir / f"{safe_filename(title)}.yaml"
        target.write_text("# 기존 PPT에서 가져옴 — 원곡 언어·제목·원제는 확인 필요\n" + dump_song_yaml(data),
                          encoding="utf-8")
        out.append(target)
    return out


def download_fonts():
    dest = ROOT / "fonts"
    dest.mkdir(exist_ok=True)
    for name, url in FONT_DOWNLOADS.items():
        target = dest / name
        if target.exists():
            print(f"있음: {target}")
            continue
        print(f"내려받는 중: {name}")
        urllib.request.urlretrieve(url, target)
    print("완료. 미리보기용 LibreOffice가 이 폰트를 쓰려면 시스템(또는 ~/.fonts)에도 설치하세요.")


def main(argv=None):
    ap = argparse.ArgumentParser(description="3개 국어 예배 자막 PPT 만들기")
    ap.add_argument("songs", nargs="*", help="songs/{제목}.yaml (여러 개면 예배 순서대로 한 파일에)")
    ap.add_argument("--name", help="여러 곡을 묶을 때 출력 파일 이름 (예: 2026-04-12 주일예배)")
    ap.add_argument("--no-separator", action="store_true", help="곡 사이 빈 슬라이드 넣지 않기")
    ap.add_argument("--import-pptx", metavar="기존.pptx", help="기존 PPT를 곡별 YAML로 나누기 (빈 슬라이드 = 곡 구분)")
    ap.add_argument("--no-preview", action="store_true", help="미리보기 PNG 생략")
    ap.add_argument("--out", help="출력 폴더 (기본: settings.yaml의 output_dir)")
    ap.add_argument("--layout", help="layout.yaml 경로")
    ap.add_argument("--settings", help="settings.yaml 경로")
    ap.add_argument("--init", metavar="입력.txt", help="사용자 입력을 songs/{제목}.yaml 뼈대로 변환")
    ap.add_argument("--download-fonts", action="store_true", help="Noto Sans KR/SC 내려받기")
    args = ap.parse_args(argv)

    if args.download_fonts:
        download_fonts()
        return 0
    if args.init:
        data = parse_raw_input(Path(args.init).read_text(encoding="utf-8"))
        if not data["title"]:
            print("입력에서 '제목:' 줄을 찾지 못했습니다.", file=sys.stderr)
            return 2
        path = ROOT / "songs" / f"{safe_filename(data['title'])}.yaml"
        path.parent.mkdir(exist_ok=True)
        if path.exists():
            print(f"이미 있음: {path} (덮어쓰지 않음)", file=sys.stderr)
            return 2
        path.write_text(dump_song_yaml(data), encoding="utf-8")
        print(f"뼈대 생성: {path}  (슬라이드 {len(data['slides'])}장)")
        for n in data["_notes"]:
            print(f"  - {n}")
        todo = sum(1 for s in data["slides"] for l in LANGS if not s.get("repeat_of") and not s.get(l))
        if todo:
            print(f"  - 채워야 할 빈 칸(TODO): {todo}개")
        return 0
    if args.import_pptx:
        src = Path(args.import_pptx)
        dest = Path(args.out) if args.out else ROOT / "songs" / safe_filename(args.name or src.stem)
        files = import_pptx(src, dest, args.name)
        print(f"{len(files)}곡을 YAML로 나눔: {dest}")
        for f in files:
            print(f"  - {f.name}")
        return 0
    if not args.songs:
        ap.print_help()
        return 2
    try:
        rep = run([Path(x) for x in args.songs], args.out, False if args.no_preview else None,
                  Path(args.layout) if args.layout else None, Path(args.settings) if args.settings else None,
                  name=args.name, separators=not args.no_separator)
    except InputError as e:
        print(f"입력 오류: {e}", file=sys.stderr)
        return 2
    print(f"PPT : {rep.pptx}")
    print(f"원고: {rep.manuscript}")
    if rep.previews:
        print(f"미리보기: {rep.previews[0].parent} ({len(rep.previews)}장)")
    for msg in rep.info:
        print(f"  · {msg}")
    for msg in rep.warnings:
        print(f"  ! 경고: {msg}")
    for msg in rep.failures:
        print(f"  ✗ 실패: {msg}")
    print("검수 결과: " + ("통과 ✓" if rep.ok else f"실패 {len(rep.failures)}건 ✗"))
    return 0 if rep.ok else 1


if __name__ == "__main__":
    sys.exit(main())
