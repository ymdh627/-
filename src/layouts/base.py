"""레이아웃 공통 바탕: 빌드 상태(Ctx), 격자, 글자 배치 도우미."""
from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

from pptx import Presentation

from .. import animation as anim
from ..pptx_utils import (Para, Style, add_line, add_textbox, pt2emu, set_background_image, set_notes)
from ..textfit import Fit, Token, fit_tokens, text_width_pt, tokenize
from ..theme import Theme

W, H = 960.0, 540.0          # 슬라이드 크기 (pt)
# 줄바꿈 계산 여유: 프로그램마다(PowerPoint·Keynote·LibreOffice) 글자 폭이 조금씩 달라
# 계산보다 일찍 줄이 넘어가지 않도록 폭의 95%만 쓴다.
SAFE = 0.95
ML = 84.0                    # 왼쪽 여백
MR = 84.0
MT = 62.0
MB = 48.0
THIRD = W / 3                # 왼쪽 1/3 지점


@dataclass
class SlideRecord:
    no: int
    layout: str
    summary: str
    group: str | None = None       # 같은 본문의 이어지는 페이지 등 (연속 레이아웃 검사에서 제외)
    warnings: list[str] = field(default_factory=list)
    verses: list[str] = field(default_factory=list)
    images: list[str] = field(default_factory=list)


@dataclass
class Ctx:
    prs: Presentation
    theme: Theme
    cfg: dict
    root: Path
    bg_path: Path
    store: object = None
    static: bool = False            # True = 애니메이션 없는 버전
    records: list[SlideRecord] = field(default_factory=list)
    credits: list[dict] = field(default_factory=list)

    @property
    def p(self):
        return self.theme.palette

    @property
    def f(self):
        return self.theme.fonts

    @property
    def s(self):
        return self.theme.sizes

    def new_slide(self, layout: str, summary: str, notes: str = "", group: str | None = None):
        blank = self.prs.slide_layouts[6]
        slide = self.prs.slides.add_slide(blank)
        set_background_image(slide, self.bg_path)
        set_notes(slide, notes)
        anim.set_fade_transition(slide, self.theme.transition_ms)
        rec = SlideRecord(len(self.prs.slides), layout, summary, group)
        self.records.append(rec)
        return slide, rec

    # 자주 쓰는 서식
    def st(self, kind: str, **kw) -> Style:
        p, f, s = self.p, self.f, self.s
        base = {
            "scripture": Style(f.scripture, s.scripture, p.text),
            "keyword": Style(f.keyword, s.keyword, p.text, tracking=-2),
            "heading": Style(f.heading, s.heading, p.text, bold=True),
            "body": Style(f.body, s.body, p.text),
            "english": Style(f.english, s.english, p.sub, italic=True, lang="en-US"),
            "greek": Style(f.greek, s.greek, p.text, lang="el-GR"),
            "hebrew": Style(f.hebrew, s.hebrew, p.text, lang="he-IL"),
            "caption": Style(f.caption, s.caption, p.sub),
            "credit": Style(f.caption, s.credit, p.sub),
        }[kind]
        return base.but(**kw) if kw else base

    def apply_steps(self, slide, steps: list[anim.Step]) -> None:
        if not self.static:
            anim.set_click_sequence(slide, steps, self.theme.fade_ms, self.theme.dim_opacity)


# ─── 글자 배치 ────────────────────────────────────────────────────────────────

def measure_for(styles: dict[str, Style], base_size_key: str = "body"):
    """fit_tokens에 넘길 measure_at(size) 함수를 만든다. styles의 크기는 base 크기 대비 비율로 조정된다."""
    base = styles[base_size_key].size

    def at(size: float):
        k = size / base

        def m(text: str, style: str) -> float:
            st = styles[style]
            sz = st.size * k * (0.62 if st.superscript else 1.0)
            return text_width_pt(text, st.family, sz, st.bold, st.italic, st.tracking * k)

        return m

    return at


def tokens_to_runs(lines: list[list[Token]], styles: dict[str, Style], k: float = 1.0) -> list[tuple[str, Style]]:
    """줄 목록 → (글자, 서식) 실행 목록. 줄 사이에는 '\n'(수동 줄바꿈)을 넣는다."""
    runs: list[tuple[str, Style]] = []

    def push(text, style_key):
        st = styles[style_key]
        st = st.but(size=round(st.size * k, 1), tracking=st.tracking * k)
        if runs and runs[-1][1] == st:
            runs[-1] = (runs[-1][0] + text, st)
        else:
            runs.append((text, st))

    for li, line in enumerate(lines):
        for ti, t in enumerate(line):
            sep = " " if (ti > 0 and t.space_before) else ""
            if sep:
                # 공백은 앞 글자의 서식을 따른다(위첨자 공백이 줄 높이를 흔들지 않게)
                prev_key = line[ti - 1].style
                push(sep, prev_key if not styles[prev_key].superscript else t.style)
            push(t.text, t.style)
        if li < len(lines) - 1:
            last_key = line[-1].style if line else "body"
            push("\n", last_key if not styles[last_key].superscript else "body")
    return runs


def place_text(slide, x, y, w, h, text: str | list[Token], styles: dict[str, Style], sizes, line_ratio=1.5,
               align="l", anchor="t", max_lines=None, balanced=True, name=None, base="body"):
    """글자를 재서 상자에 맞추고 텍스트 상자를 만든다. (shape, Fit) 반환."""
    tokens = tokenize(text, base) if isinstance(text, str) else text
    measure_at = measure_for(styles, base)
    fit = fit_tokens(tokens, w * SAFE, h, sizes, measure_at, line_ratio, max_lines, balanced)
    k = fit.size / styles[base].size
    runs = tokens_to_runs(fit.lines, styles, k)
    shape = add_textbox(slide, pt2emu(x), pt2emu(y), pt2emu(w), pt2emu(h),
                        [Para(runs, align=align, line_pt=fit.line_pt)], anchor=anchor, name=name)
    return shape, fit


def fit_or_warn(rec: SlideRecord, fit: Fit, h: float, what: str) -> None:
    if fit.height_pt > h + 0.5:
        rec.warnings.append(f"{what}: 글자가 상자를 넘침 ({fit.height_pt:.0f}pt > {h:.0f}pt, {fit.size}pt)")


def caption(slide, ctx: Ctx, x, y, w, text: str, align="l", size=None, color=None, name="caption"):
    st = ctx.st("caption")
    if size:
        st = st.but(size=size)
    if color:
        st = st.but(color=color)
    h = st.size * 1.4
    return add_textbox(slide, pt2emu(x), pt2emu(y), pt2emu(w), pt2emu(h), [Para([(text, st)], align=align)], name=name)


def ref_label(slide, ctx: Ctx, text: str, right=W - MR, y=H - MB - 22, w=420, name="ref"):
    """장절 표기: 오른쪽 아래 작게."""
    return caption(slide, ctx, right - w, y, w, text, align="r", name=name)


def progress(slide, ctx: Ctx, i: int, n: int):
    if n <= 1:
        return None
    return caption(slide, ctx, W - MR - 120, H - 34, 120, f"{i} / {n}", align="r", size=16, name="progress")


def gold_rule(slide, ctx: Ctx, x, y, length=48.0, vertical=False, name="gold-rule"):
    x2, y2 = (x, y + length) if vertical else (x + length, y)
    return add_line(slide, pt2emu(x), pt2emu(y), pt2emu(x2), pt2emu(y2), ctx.p.gold, ctx.theme.gold_line_pt, name=name)


def blend(c1: str, c2: str, t: float) -> str:
    """c1 → c2 사이 색 (t=0이면 c1)."""
    a = [int(c1.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    b = [int(c2.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)]
    return "#" + "".join(f"{round(x + (y - x) * t):02X}" for x, y in zip(a, b))
