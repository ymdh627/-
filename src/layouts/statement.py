"""T5 대지 구분 / T12 빅 아이디어 / T13 질문 / T14 기도제목 / 출처 슬라이드."""
from __future__ import annotations

from .. import animation as anim
from ..pptx_utils import Para, add_textbox, pt2emu
from ..textfit import text_width_pt
from .base import H, MB, ML, MR, MT, THIRD, W, Ctx, blend, caption, fit_or_warn, gold_rule, place_text

def section(ctx: Ctx, spec: dict) -> None:
    """T5. 대지 구분: 큰 번호(금색) + 대지 제목."""
    n = int(spec["number"])
    slide, rec = ctx.new_slide("T5", f"대지 {n}: {spec['title']}", spec.get("notes", ""))
    num_text = str(n)
    nst = ctx.st("heading", family="Noto Serif KR", size=200, color=ctx.p.gold, bold=False, lang="en-US")
    nw = text_width_pt(num_text, nst.family, nst.size)
    x = ML + 6
    # 숫자 글꼴은 위아래 여백이 커서 상자를 넉넉히 잡고 가운데 맞춘다
    add_textbox(slide, pt2emu(x), pt2emu(H / 2 - 150), pt2emu(nw + 30), pt2emu(260),
                [Para([(num_text, nst)], line_pt=230)], anchor="m", name="section-no")
    tx = max(x + nw + 70, THIRD + 10)
    tw = W - MR - tx
    label = spec.get("label") or ["", "첫째", "둘째", "셋째", "넷째", "다섯째", "여섯째"][min(n, 6)] + " 말씀"
    styles = {"body": ctx.st("heading", size=54)}
    sh, fit = place_text(slide, tx, 0, tw, 240, spec["title"], styles, [56, 52, 48], 1.3, max_lines=3,
                         name="section-title")
    fit_or_warn(rec, fit, 240, "대지 제목")
    top = (H - fit.height_pt) / 2 + 14
    sh.top, sh.height = pt2emu(top), pt2emu(fit.height_pt + 4)
    caption(slide, ctx, tx + 2, top - 46, tw, label, size=24, name="section-label")
    if spec.get("ref"):
        caption(slide, ctx, tx + 2, top + fit.height_pt + 18, tw, spec["ref"], name="ref")


def big_idea(ctx: Ctx, spec: dict) -> None:
    """T12. 설교 한 문장. 가장 큰 글씨, 여백 최대."""
    slide, rec = ctx.new_slide("T12", f"빅 아이디어: {spec['text']}", spec.get("notes", ""))
    styles = {"body": ctx.st("heading", size=64), "hl": ctx.st("heading", size=64, color=ctx.p.gold)}
    from ..textfit import Token
    hl = spec.get("highlight", [])
    toks = [Token(w, "hl" if any(h in w for h in hl) else "body", i > 0) for i, w in enumerate(spec["text"].split())]
    w = W * 0.66
    sh, fit = place_text(slide, ML + 10, 0, w, 300, toks, styles, [68, 64, 60, 56, 52], 1.36, max_lines=3,
                         name="big-idea")
    fit_or_warn(rec, fit, 300, "빅 아이디어")
    top = (H - fit.height_pt) / 2 - 8
    sh.top, sh.height = pt2emu(top), pt2emu(fit.height_pt + 4)
    if not hl:
        gold_rule(slide, ctx, ML + 12, top - 34, 56)


def question(ctx: Ctx, spec: dict) -> None:
    """T13. 빈 화면에 질문 하나. 여러 개면 클릭마다 하나씩(앞 질문은 흐리게)."""
    qs = spec["questions"] if "questions" in spec else [spec["text"]]
    if ctx.static and len(qs) > 1:
        for k in range(1, len(qs) + 1):
            _question_slide(ctx, spec, qs, k)
    else:
        _question_slide(ctx, spec, qs, len(qs))


def _question_slide(ctx: Ctx, spec, qs: list[str], shown: int):
    slide, rec = ctx.new_slide("T13", "질문: " + " / ".join(qs), spec.get("notes", ""),
                               group="T13s" if ctx.static and len(qs) > 1 else None)
    n = len(qs)
    size = 44 if n == 1 else (38 if n == 2 else 34)
    x, w = THIRD - 40, W - (THIRD - 40) - MR - 30
    gap = 34.0
    shapes, hs = [], []
    dimc = blend(ctx.p.text, ctx.p.bg, 0.55)
    for i, q in enumerate(qs[:shown]):
        dim = ctx.static and i < shown - 1
        styles = {"body": ctx.st("scripture", size=size, color=dimc if dim else ctx.p.text)}
        sh, fit = place_text(slide, x, 0, w, 200, q, styles, [size, size - 2, size - 4], 1.45, max_lines=3,
                             name=f"q-{i + 1}")
        fit_or_warn(rec, fit, 200, "질문")
        shapes.append(sh)
        hs.append(fit.height_pt)
    total = sum(hs) + gap * (len(hs) - 1)
    y = (H - total) / 2 - 6
    for sh, h in zip(shapes, hs):
        sh.top, sh.height = pt2emu(y), pt2emu(h + 4)
        y += h + gap
    if n > 1 and not ctx.static:
        ctx.apply_steps(slide, anim.cumulative_steps([s.shape_id for s in shapes], first_on_click=False))


def prayer(ctx: Ctx, spec: dict) -> None:
    """T14. 기도제목: 원고·첨부에 있으면 문구 그대로(spec.verbatim=true), 번호는 금색, 클릭마다 하나씩."""
    items = spec["items"]
    title = spec.get("title", "함께 기도합니다")
    if ctx.static:
        for k in range(0, len(items) + 1):
            _prayer_slide(ctx, spec, title, items, k)
    else:
        _prayer_slide(ctx, spec, title, items, len(items))


def _prayer_slide(ctx: Ctx, spec, title, items, shown):
    slide, rec = ctx.new_slide("T14", f"기도제목 {len(items)}가지", spec.get("notes", ""),
                               group="T14s" if ctx.static else None)
    if not spec.get("verbatim"):
        for it in items:
            if len(it) > 32:
                rec.warnings.append(f"기도제목이 깁니다({len(it)}자): {it}")
    x = ML + 10
    tst = ctx.st("heading", size=48)
    add_textbox(slide, pt2emu(x), pt2emu(MT + 28), pt2emu(600), pt2emu(70), [Para([(title, tst)])],
                name="prayer-title")
    num_st = ctx.st("scripture", size=30, color=ctx.p.gold, lang="en-US")
    item_x = x + 58
    item_w = W - MR - item_x - 20
    n = len(items)
    row = 66 if n <= 4 else 58
    size = 30 if n <= 4 else 28
    top0 = MT + 28 + 70 + max(30, (H - MB - (MT + 98) - row * n) / 2 - 10)
    shapes = []
    for i, it in enumerate(items):
        if i >= shown:
            break
        y = top0 + i * row
        styles = {"body": ctx.st("body", size=size)}
        sh, fit = place_text(slide, item_x, y, item_w, row, it, styles, [size, size - 2, 26, 24], 1.35,
                             max_lines=1 if not spec.get("verbatim") else 2, balanced=False, name=f"prayer-{i + 1}")
        if len(fit.lines) > 1 and not spec.get("verbatim"):
            rec.warnings.append(f"기도제목 {i + 1}이 한 줄을 넘음")
        # 번호와 항목을 한 덩어리로 등장시키기 위해 번호를 같은 상자에 넣지 않고 그룹으로 묶는다
        num = add_textbox(slide, pt2emu(x), pt2emu(y), pt2emu(50), pt2emu(row),
                          [Para([(str(i + 1), num_st.but(size=fit.size))], line_pt=fit.line_pt)],
                          name=f"prayer-no-{i + 1}")
        grp = slide.shapes.add_group_shape([num, sh])
        grp.name = f"prayer-item-{i + 1}"
        shapes.append(grp)
    if not ctx.static:
        steps = [anim.Step(appear=[g.shape_id]) for g in shapes]
        ctx.apply_steps(slide, steps)


def credits(ctx: Ctx, spec: dict) -> None:
    """출처·크레딧: 이미지, 성경 번역 저작권 표기. hidden: true면 쇼에서 숨김."""
    slide, rec = ctx.new_slide("CR", "출처", spec.get("notes", ""))
    if spec.get("hidden", ctx.cfg.get("hide_credits", False)):
        slide._element.set("show", "0")
    add_textbox(slide, pt2emu(ML), pt2emu(MT), pt2emu(400), pt2emu(50),
                [Para([("출처", ctx.st("heading", size=32))])], name="credits-title")
    lines = []
    seen = set()
    from ..images import credit_line
    for c in ctx.credits:
        key = c.get("file")
        if key in seen:
            continue
        seen.add(key)
        url = c.get("source_url") or ""
        lines.append(f"{c.get('used_on', '')} — {credit_line(c)}" + (f"\n{url}" if url else ""))
    for t in spec.get("bible_notices", []):
        lines.append(t)
    paras = [Para([(ln, ctx.st("caption", size=16))], after_pt=10, line_pt=21) for ln in lines]
    add_textbox(slide, pt2emu(ML), pt2emu(MT + 70), pt2emu(W - ML - MR), pt2emu(H - MT - 70 - MB), paras,
                name="credits-list")


def quote(ctx: Ctx, spec: dict) -> None:
    """인용·한 문장 (사진 없는 T6 변형): 본문 세리프, 금색 선, 출처."""
    slide, rec = ctx.new_slide("Q", f"인용: {spec['text'][:30]}", spec.get("notes", ""))
    w = W * 0.70
    styles = {"body": ctx.st("scripture", size=40)}
    sh, fit = place_text(slide, ML + 10, 0, w, 320, spec["text"], styles, [44, 40, 38, 36, 34], 1.55, max_lines=5,
                         name="quote")
    fit_or_warn(rec, fit, 320, "인용문")
    extra = 40 if spec.get("source") else 0
    top = (H - fit.height_pt - extra) / 2
    sh.top, sh.height = pt2emu(top), pt2emu(fit.height_pt + 4)
    gold_rule(slide, ctx, ML + 12, top - 30, 40)
    if spec.get("source"):
        caption(slide, ctx, ML + 12, top + fit.height_pt + 18, w, spec["source"], size=18, name="source")
