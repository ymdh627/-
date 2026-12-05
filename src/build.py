"""설교 PPT 빌드.

    python3 -m src.build                              # sermon.config.yaml + analysis/deck.yaml
    python3 -m src.build --deck samples/john3_16/deck.yaml
    python3 -m src.build --no-static --no-preview     # 빠르게 PPTX만

결과: output/{날짜}_{제목}.pptx, .pdf, _애니메이션없음.pptx, preview/*.png, report.md
"""
from __future__ import annotations

import argparse
import json
import re
import sys
from datetime import date
from pathlib import Path

import yaml
from pptx import Presentation
from pptx.util import Emu

from . import preview, qa
from .bible import VerseStore
from .images import make_background
from .layouts import LAYOUTS
from .layouts.base import Ctx
from .pptx_utils import set_background_color
from .theme import get_theme

ROOT = Path(__file__).resolve().parent.parent
WEEKDAYS = "월화수목금토일"


def load_yaml(p: Path) -> dict:
    return yaml.safe_load(p.read_text(encoding="utf-8")) or {}


def date_label(s: str) -> str:
    try:
        d = date.fromisoformat(str(s))
        return f"{d.year}. {d.month}. {d.day}. ({WEEKDAYS[d.weekday()]})"
    except ValueError:
        return str(s)


def safe_name(s: str) -> str:
    return re.sub(r'[\\/:*?"<>|\s]+', "_", s).strip("_")


def _manuscript_paras(deck_dir: Path, deck: dict) -> dict[int, str]:
    """analysis/manuscript.txt ([번호] 문단) → {번호: 문단}"""
    p = (deck_dir / deck["manuscript"]) if deck.get("manuscript") else ROOT / "analysis" / "manuscript.txt"
    if not p.exists():
        return {}
    out = {}
    for m in re.finditer(r"^\[(\d+)\] (.*)$", p.read_text(encoding="utf-8"), flags=re.M):
        out[int(m.group(1))] = m.group(2).strip()
    return out


def build_one(deck: dict, cfg: dict, deck_dir: Path, out: Path, static: bool) -> tuple[Path, Ctx]:
    theme = get_theme(cfg.get("theme", "navy-classic"))
    prs = Presentation()
    if cfg.get("aspect", "16:9") == "16:9":
        prs.slide_width, prs.slide_height = Emu(12192000), Emu(6858000)
    else:  # 4:3
        prs.slide_width, prs.slide_height = Emu(9144000), Emu(6858000)
    # 마스터 배경도 남색으로 (그림 배경이 없는 프로그램 대비)
    set_background_color(prs.slide_master, theme.palette.bg)

    bg = make_background(theme, ROOT / "assets" / "processed" / f"bg_{theme.name}.jpg")
    verses_path = (deck_dir / deck["verses"]) if deck.get("verses") else ROOT / "analysis" / "verses.json"
    store = VerseStore(verses_path, ROOT / "input" / "bible")
    ctx = Ctx(prs=prs, theme=theme, cfg=cfg, root=ROOT, bg_path=bg, store=store, static=static)

    paras = _manuscript_paras(deck_dir, deck)
    for i, spec in enumerate(deck["slides"], 1):
        if spec.get("paras") and paras:
            # 발표자 노트 = 해당 원고 문단 (+ 덧붙인 메모)
            nums = spec["paras"] if isinstance(spec["paras"], list) else [spec["paras"]]
            body = "\n\n".join(f"[{n}] {paras.get(int(n), '')}" for n in nums)
            spec = dict(spec, notes=body + (("\n\n— " + spec["notes"]) if spec.get("notes") else ""))
        layout = spec.get("layout")
        fn = LAYOUTS.get(layout)
        if not fn:
            raise SystemExit(f"slides[{i}]: 알 수 없는 레이아웃 '{layout}'")
        fn(ctx, spec)
    store.save()
    out.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out))
    return out, ctx


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="설교 PPT 빌드")
    ap.add_argument("--deck", default=str(ROOT / "analysis" / "deck.yaml"))
    ap.add_argument("--config", default=None, help="기본: deck.yaml의 config 항목, 없으면 sermon.config.yaml")
    ap.add_argument("--out", default=str(ROOT / "output"))
    ap.add_argument("--no-static", action="store_true", help="애니메이션 없는 버전을 만들지 않음")
    ap.add_argument("--no-preview", action="store_true", help="PDF·PNG 미리보기를 만들지 않음")
    ap.add_argument("--name", default=None, help="출력 파일 이름(확장자 제외)")
    args = ap.parse_args(argv)

    deck_path = Path(args.deck).resolve()
    deck = load_yaml(deck_path)
    cfg_path = Path(args.config) if args.config else (
        (deck_path.parent / deck["config"]) if deck.get("config") else ROOT / "sermon.config.yaml")
    cfg = load_yaml(cfg_path)
    cfg.setdefault("translation_main", "개역개정")
    cfg.setdefault("date_label", date_label(cfg.get("date", "")))

    out_dir = Path(args.out)
    base = args.name or safe_name(f"{cfg.get('date', '')}_{cfg.get('title', 'sermon')}")
    pptx_path, ctx = build_one(deck, cfg, deck_path.parent, out_dir / f"{base}.pptx", static=False)
    print(f"PPTX  {pptx_path}  ({len(ctx.records)}장)")
    issues = qa.check(pptx_path, ctx.records)

    static_issues = []
    if not args.no_static:
        sp, sctx = build_one(deck, cfg, deck_path.parent, out_dir / f"{base}_애니메이션없음.pptx", static=True)
        print(f"PPTX  {sp}  ({len(sctx.records)}장, 애니메이션 없음)")
        static_issues = [i for i in qa.check(sp, sctx.records, static=True) if "연속됨" not in i]

    labels = [f"{r.layout} {r.summary[:28]}" for r in ctx.records]
    if not args.no_preview:
        pdf = preview.to_pdf(pptx_path, out_dir)
        pngs = preview.to_pngs(pdf, out_dir / "preview")
        sims = preview.projector_sims(pngs, out_dir / "preview" / "projector")
        preview.contact_sheet(pngs, out_dir / "preview" / "contact.png", labels)
        preview.contact_sheet(sims, out_dir / "preview" / "contact_projector.png", labels)
        print(f"PDF   {pdf}\nPNG   {out_dir / 'preview'} ({len(pngs)}장, 프로젝터 시뮬레이션 포함)")

    write_report(out_dir / "report.md", ctx, issues, static_issues, cfg)
    print(f"보고서 {out_dir / 'report.md'}  (확인 필요 {len(issues)}건)")
    for i in issues:
        print("  -", i)
    return 0


def write_report(path: Path, ctx: Ctx, issues, static_issues, cfg):
    lines = [f"# 빌드 보고서 — {cfg.get('title', '')}", "",
             f"- 본문: {cfg.get('passage', '')} / 번역: {cfg.get('translation_main')} (+ {cfg.get('translation_sub', '-')})",
             f"- 슬라이드: {len(ctx.records)}장", "", "## 슬라이드 목록", "",
             "| # | 레이아웃 | 내용 |", "|---|---|---|"]
    for r in ctx.records:
        lines.append(f"| {r.no} | {r.layout} | {r.summary} |")
    lines += ["", "## 확인 필요", ""]
    lines += [f"- {i}" for i in issues] or ["- 없음"]
    if static_issues:
        lines += ["", "### 애니메이션 없는 버전", ""] + [f"- {i}" for i in static_issues]
    lines += ["", "## 사용한 구절 본문 출처", ""]
    seen = {}
    for k, v in ctx.store.data.items():
        seen.setdefault((v.get("translation"), v.get("source")), []).append(v.get("label", k))
    for (tr, src), labels in seen.items():
        lines.append(f"- {tr} ← {src}: {', '.join(labels)}")
    lines += ["", "## 이미지", ""]
    for c in ctx.credits:
        lines.append(f"- {c.get('used_on')}: {c.get('title') or c.get('file')} — {c.get('author', '')} "
                     f"({c.get('license', '')}) {c.get('source_url', '')}")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


if __name__ == "__main__":
    sys.exit(main())
