"""T4 키워드 대형 (§5.2): 한글(크게) + NASB + 원어·음역 + 뜻 한 줄."""
from __future__ import annotations

from ..keywords import Keyword, verify
from ..pptx_utils import Para, add_textbox, pt2emu
from ..textfit import text_width_pt
from .base import H, MB, ML, MR, MT, W, Ctx, caption, fit_or_warn, gold_rule, place_text, ref_label


SIDE_MIN_INFO_W = 330.0   # 옆 배치일 때 정보 칸 최소 폭 (pt)


def keyword(ctx: Ctx, spec: dict) -> None:
    kw = Keyword(**{k: v for k, v in spec.items() if k in Keyword.__dataclass_fields__})
    if kw.lang not in ("", "none") and ctx.cfg.get("show_original", True):
        kw = verify(kw, spec.get("verify_ref") or kw.ref)
    notes = spec.get("notes", "")
    if kw.note:
        notes = (notes + "\n\n" if notes else "") + f"[원어 메모] {kw.note}"
    slide, rec = ctx.new_slide("T4", f"키워드: {kw.word}", notes)
    for prob in kw.problems:
        rec.warnings.append(f"원어 검증: {prob}")

    kst = ctx.st("keyword")
    kw_w = text_width_pt(kw.word, kst.family, 150, tracking_pt=kst.tracking)
    info_w = W - MR - (ML + 10 + kw_w + 52 + 34)
    mode = spec.get("place") or ("side" if info_w >= SIDE_MIN_INFO_W else "below")
    # 키워드가 이어질 때는 배치를 번갈아 써서 같은 화면이 연속되지 않게 한다
    prev = ctx.records[-2] if len(ctx.records) > 1 else None
    if not spec.get("place") and prev and prev.layout == f"T4·{mode}":
        mode = "below" if mode == "side" else "side"
    rec.layout = f"T4·{mode}"
    if mode == "side":
        _side(ctx, slide, rec, kw, spec)
    else:
        _below(ctx, slide, rec, kw, spec)
    if kw.ref:
        ref_label(slide, ctx, kw.ref)


def _info_paras(ctx: Ctx, kw: Keyword, align="l") -> list[Para]:
    """NASB / 원어·음역 / 뜻 — 세 줄."""
    paras = []
    if kw.english:
        paras.append(Para([(kw.english, ctx.st("english", size=26, family="Cormorant Garamond SemiBold"))],
                          align=align, after_pt=10))
    if kw.lemma and ctx.cfg.get("show_original", True):
        if kw.lang == "hebrew":
            runs = [(kw.lemma, ctx.st("hebrew"))]
            if kw.translit:
                runs = [(kw.translit + "  ·  ", ctx.st("greek", color=ctx.p.sub, italic=True, family="Gentium Plus",
                                                       size=24, lang="en-US"))] + runs
            paras.append(Para(runs, align=align, after_pt=18))
        else:
            runs = [(kw.lemma, ctx.st("greek", size=28))]
            if kw.translit:
                runs.append(("   " + kw.translit, ctx.st("greek", size=24, color=ctx.p.sub, italic=True,
                                                         lang="en-US")))
            paras.append(Para(runs, align=align, after_pt=18))
    if kw.meaning:
        paras.append(Para([(kw.meaning, ctx.st("body", size=30))], align=align))
    return paras


def _info_height(ctx: Ctx, kw: Keyword) -> float:
    h = 0.0
    if kw.english:
        h += 26 * 1.25 + 10
    if kw.lemma:
        h += 30 * 1.35 + 18
    if kw.meaning:
        h += 30 * 1.35
    return h


def _side(ctx: Ctx, slide, rec, kw: Keyword, spec):
    """짧은 낱말: 키워드 왼쪽, 금색 세로선, 정보는 오른쪽."""
    styles = {"body": ctx.st("keyword")}
    x = ML + 10
    sh, fit = place_text(slide, x, 0, W * 0.5, 260, kw.word, styles, [150, 140, 128, 120], 1.12,
                         max_lines=1, balanced=False, name="keyword")
    kst = styles["body"]
    kw_w = text_width_pt(kw.word, kst.family, fit.size, tracking_pt=kst.tracking * fit.size / kst.size)
    kh = fit.size * 1.12
    top = (H - kh) / 2 - 16
    sh.top, sh.height, sh.width = pt2emu(top), pt2emu(kh), pt2emu(kw_w + 20)
    line_x = x + kw_w + 52
    info_h = _info_height(ctx, kw)
    mid = top + kh * 0.55
    gold_rule(slide, ctx, line_x, mid - info_h / 2 - 6, info_h + 12, vertical=True)
    ix = line_x + 34
    iw = W - MR - ix
    paras = _info_paras(ctx, kw)
    add_textbox(slide, pt2emu(ix), pt2emu(mid - info_h / 2), pt2emu(iw), pt2emu(info_h + 10), paras, name="kw-info")
    if iw < SIDE_MIN_INFO_W - 20:
        rec.warnings.append("키워드 오른쪽 정보 칸이 좁음 — place: below 를 고려")


def _below(ctx: Ctx, slide, rec, kw: Keyword, spec):
    """긴 낱말: 키워드 위, 금색 가로선, 정보는 아래."""
    styles = {"body": ctx.st("keyword")}
    x = ML + 10
    sh, fit = place_text(slide, x, 0, W - ML - MR - 20, 200, kw.word, styles, [140, 128, 120, 110, 96], 1.12,
                         max_lines=1, balanced=False, name="keyword")
    fit_or_warn(rec, fit, 200, "키워드")
    kh = fit.size * 1.12
    info_h = _info_height(ctx, kw)
    total = kh + 30 + info_h
    top = (H - total) / 2 - 10
    sh.top, sh.height = pt2emu(top), pt2emu(kh)
    gold_rule(slide, ctx, x + 6, top + kh + 12, 64)
    add_textbox(slide, pt2emu(x + 4), pt2emu(top + kh + 34), pt2emu(W - ML - MR - 20), pt2emu(info_h + 10),
                _info_paras(ctx, kw), name="kw-info")
