"""T2 성경 본문 / T3 관련 구절 묶음 (§4)."""
from __future__ import annotations

from pptx.util import Pt

from .. import animation as anim
from ..bible import BOOK_NAME, Ref, parse_ref
from ..pptx_utils import pt2emu, style_run
from ..textfit import Token, fit_tokens, tokenize, wrap_balanced
from ..verses import Page, Passage, Piece, group_related, split_passage
from .base import (H, MB, ML, MR, MT, SAFE, W, Ctx, blend, caption, fit_or_warn, gold_rule, measure_for, place_text,
                   progress, ref_label)

# T2 본문 상자
T2_X = ML + 12
T2_W = W - T2_X - 64
T2_LINE = 1.6
T2_MAX_LINES = 5          # §4.2 "4줄 내외"
T2_MIN_FIT = 36           # 이 크기에서 5줄 안에 들어가는 묶음만 한 장에 둔다


def _verse_tokens(pieces, highlights: list[str] | None = None) -> list[Token]:
    toks: list[Token] = []
    hl = highlights or []
    for p in pieces:
        if p.show_number:
            toks.append(Token(str(p.verse), "vno", space_before=bool(toks), glue_next=True))
        for i, w in enumerate(p.text.split()):
            sb = (i > 0) or (not p.show_number and bool(toks))
            h = next((h for h in hl if h and h in w), None)
            if not h:
                toks.append(Token(w, "body", space_before=sb))
                continue
            # 낱말 안의 키워드만 금색으로: '세상을' → [세상][을] (붙여서 한 덩어리)
            a = w.index(h)
            parts = [(w[:a], "body"), (h, "hl"), (w[a + len(h):], "body")]
            parts = [x for x in parts if x[0]]
            for j, (txt, st) in enumerate(parts):
                toks.append(Token(txt, st, space_before=sb if j == 0 else False, glue_next=j < len(parts) - 1))
    return toks


def _t2_styles(ctx: Ctx) -> dict:
    return {
        "body": ctx.st("scripture"),
        "vno": ctx.st("scripture", color=ctx.p.sub, superscript=True),
        "hl": ctx.st("scripture", color=ctx.p.gold),
    }


def scripture(ctx: Ctx, spec: dict) -> None:
    """T2. 설교 본문을 절 경계에서 나누어 1장 이상 만든다. highlight: 금색으로 칠할 낱말 목록."""
    ref = parse_ref(spec["ref"])
    verses, missing = ctx.store.resolve(ref, ctx.cfg["translation_main"], ctx.cfg.get("translation_sub"))
    if missing:
        _missing_slide(ctx, ref, missing, spec)
        return
    highlights = spec.get("highlight")
    styles = _t2_styles(ctx)
    measure = measure_for(styles)(T2_MIN_FIT)

    def fits(pieces) -> bool:
        lines = wrap_balanced(_verse_tokens(pieces), T2_W * SAFE, measure)
        return len(lines) <= T2_MAX_LINES

    if highlights:
        pages = [Page([Piece(v.verse, v.text) for v in verses], 1, 1)]
    else:
        pages = split_passage(verses, spec.get("max_chars", 120), fits=fits)
    group = f"T2:{ref.key}"
    for pg in pages:
        vs = pg.verses
        label = Ref(ref.book, ref.chapter, tuple(vs)).label()
        slide, rec = ctx.new_slide("T2", f"{label} 본문" + (" (키워드 강조)" if highlights else ""),
                                   spec.get("notes", ""), group=None if highlights else group)
        rec.verses = [f"{BOOK_NAME[ref.book]} {ref.chapter}:{v}" for v in vs]
        _draw_scripture_page(ctx, slide, rec, pg, label, highlights)
        if not highlights:
            progress(slide, ctx, pg.index, pg.total)


def _draw_scripture_page(ctx: Ctx, slide, rec, pg: Page, label: str, highlights=None):
    styles = _t2_styles(ctx)
    toks = _verse_tokens(pg.pieces, highlights)
    if pg.continues:
        toks.append(Token("(계속)", "vno", space_before=True))
    box_h = H - MT - MB - 110
    sizes = [ctx.s.scripture, 38, 36, ctx.s.scripture_min]
    shape, fit = place_text(slide, T2_X, 0, T2_W, box_h, toks, styles, sizes, line_ratio=T2_LINE,
                            max_lines=T2_MAX_LINES, name="scripture")
    fit_or_warn(rec, fit, box_h, "본문")
    block_h = fit.height_pt
    top = max(MT + 40, (H - block_h) / 2 - 18)
    shape.top, shape.height = pt2emu(top), pt2emu(block_h + 4)
    if not highlights:
        gold_rule(slide, ctx, T2_X, top - 30, 40)   # 이 슬라이드의 금색은 이 선 하나
    ref_label(slide, ctx, label, right=T2_X + T2_W, y=top + block_h + 14)


def _missing_slide(ctx: Ctx, ref: Ref, missing: list[str], spec: dict):
    slide, rec = ctx.new_slide("T2", f"{ref.label()} (본문 필요)", spec.get("notes", ""))
    rec.warnings.append("본문 텍스트가 없어 자리표시 슬라이드를 넣음: " + ", ".join(missing))
    caption(slide, ctx, ML, H / 2 - 40, W - ML - MR,
            f"[본문 필요] {ref.label()} — {ctx.cfg['translation_main']} 본문을 원고나 input/bible/ 에 넣어 주세요",
            size=24, color=ctx.p.gold, name="missing")


# ─── T3 관련 구절 묶음 ─────────────────────────────────────────────────────────

T3_X = ML + 12
T3_W = W - T3_X - 50
T3_SIZE = {1: 38, 2: 30, 3: 28}
T3_GAP = 26.0
T3_LINE = 1.5
T3_AVAIL = H - 2 * 52
REF_H = 17 * 1.3 + 8


def _t3_height(ctx: Ctx, grp: list[Passage]) -> float:
    size = T3_SIZE[min(len(grp), 3)]
    styles = {"body": ctx.st("scripture", size=size)}
    total = 0.0
    for p in grp:
        fit = fit_tokens(tokenize(p.text), T3_W * SAFE, 9999, [size], measure_for(styles), T3_LINE)
        total += fit.height_pt + REF_H
    return total + T3_GAP * (len(grp) - 1)


def related(ctx: Ctx, spec: dict) -> None:
    """T3. 원고에서 이어서 언급된 관련 구절을 §4.3 기준으로 묶고, 클릭마다 하나씩 나타나게 한다."""
    passages: list[Passage] = []
    for r in spec["refs"]:
        ref = parse_ref(r)
        vs, missing = ctx.store.resolve(ref, ctx.cfg["translation_main"], ctx.cfg.get("translation_sub"))
        if missing:
            passages.append(Passage(ref.label(), f"[본문 필요: {', '.join(missing)}]"))
        else:
            passages.append(Passage(ref.label(), " ".join(v.text for v in vs), vs))
    groups = group_related(passages, fits=lambda g: _t3_height(ctx, g) <= T3_AVAIL)
    series = "T3:" + "|".join(spec["refs"])  # 한 묶음 지시에서 나온 슬라이드들(연속 레이아웃 검사 제외)
    first_on_click = spec.get("first_on_click", ctx.cfg.get("first_verse_on_click", False))
    for gi, grp in enumerate(groups):
        if ctx.static:
            for k in range(1, len(grp) + 1):
                _related_slide(ctx, spec, grp, gi, len(groups), k, False, series)
        else:
            _related_slide(ctx, spec, grp, gi, len(groups), len(grp), first_on_click, series)


def _related_slide(ctx: Ctx, spec, grp: list[Passage], gi: int, ng: int, shown: int, first_on_click: bool,
                   series: str):
    labels = " · ".join(p.label for p in grp)
    slide, rec = ctx.new_slide("T3", f"관련 구절: {labels}", spec.get("notes", ""), group=series)
    rec.verses = [p.label for p in grp]
    size = T3_SIZE[min(len(grp), 3)]
    full_h = _t3_height(ctx, grp)
    if full_h > T3_AVAIL:
        rec.warnings.append(f"관련 구절 묶음이 화면을 넘침 ({full_h:.0f}pt)")
    # 위치는 '모두 보였을 때' 기준으로 잡아 정적 버전에서도 구절이 제자리에 있게 한다
    y = max(60.0, (H - full_h) / 2 + 6)
    gold_rule(slide, ctx, T3_X, y - 28, 40)
    dim_text, dim_sub = blend(ctx.p.text, ctx.p.bg, 0.55), blend(ctx.p.sub, ctx.p.bg, 0.5)
    shapes = []
    for i, p in enumerate(grp[:shown]):
        dim = ctx.static and i < shown - 1
        styles = {"body": ctx.st("scripture", size=size, color=dim_text if dim else ctx.p.text)}
        sh, fit = place_text(slide, T3_X, y, T3_W, 400, p.text, styles, [size], T3_LINE, name=f"verse-{i + 1}")
        # 장절은 같은 상자의 둘째 문단으로 (함께 나타나고 함께 흐려진다)
        para = sh.text_frame.add_paragraph()
        para.space_before = Pt(6)
        r = para.add_run()
        r.text = p.label
        style_run(r, ctx.st("caption", color=dim_sub if dim else ctx.p.sub))
        h = fit.height_pt + REF_H
        sh.height = pt2emu(h)
        shapes.append(sh)
        y += h + T3_GAP
    if ng > 1:
        progress(slide, ctx, gi + 1, ng)
    if not ctx.static:
        ctx.apply_steps(slide, anim.cumulative_steps([s.shape_id for s in shapes], first_on_click, True))
