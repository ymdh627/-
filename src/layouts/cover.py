"""T1 표지 / T6 사진 + 한 문장."""
from __future__ import annotations

from pathlib import Path

from ..images import credit_line, fetch_commons, treat_photo
from ..pptx_utils import add_rect, pt2emu
from .base import H, MB, ML, MR, MT, W, Ctx, caption, fit_or_warn, gold_rule, place_text

PX_PER_PT = 2.0  # 960pt → 1920px


def resolve_image(ctx: Ctx, img: dict | str | None, used_on: str) -> tuple[Path | None, dict | None]:
    """이미지 사양 → 원본 파일 경로와 크레딧 기록.

    img: "assets/user/x.jpg" | {"commons": "File:..."} | {"file": "...", "credit": {...}}
    """
    if not img:
        return None, None
    if isinstance(img, list):  # 후보 목록: 앞에서부터 받아지는 첫 이미지를 쓴다
        last = (None, None)
        for cand in img:
            path, rec = resolve_image(ctx, cand, used_on)
            if path:
                if isinstance(cand, dict):
                    ctx._img_opts = cand
                return path, rec
            last = (path, rec)
        return last
    if isinstance(img, str):
        img = {"file": img}
    if "commons" in img:
        try:
            path, rec = fetch_commons(img["commons"], ctx.root / "assets" / "credits.json",
                                      ctx.root / "assets" / "raw", ctx.root / "assets" / "_review", used_on)
        except Exception as e:  # 네트워크·요청 제한: 사진 없이 계속 만들고 보고서에 남긴다
            ctx.records[-1].warnings.append(f"이미지를 받지 못함 ({img['commons']}): {e}")
            return None, None
        if rec["status"] != "ok":
            return None, rec
    elif "met" in img:
        from ..images import fetch_met
        try:
            path, rec = fetch_met(int(img["met"]), ctx.root / "assets" / "credits.json",
                                  ctx.root / "assets" / "raw", ctx.root / "assets" / "_review", used_on)
        except Exception as e:
            ctx.records[-1].warnings.append(f"이미지를 받지 못함 (Met {img['met']}): {e}")
            return None, None
        if rec["status"] != "ok":
            return None, rec
    else:
        path = ctx.root / img["file"]
        if not path.exists():
            ctx.records[-1].warnings.append(f"사진 자리: {img['file']} 파일을 넣으면 들어갑니다")
            return None, None
        rec = img.get("credit") or {"file": img["file"], "source": "사용자 제공", "author": "", "license": "",
                                    "title": ""}
    rec = dict(rec)
    rec["used_on"] = used_on
    ctx.credits.append(rec)
    return path, rec


def _opts(ctx: Ctx, img) -> dict:
    if isinstance(img, list):
        return getattr(ctx, "_img_opts", {}) or {}
    return img if isinstance(img, dict) else {}


def _photo(ctx: Ctx, slide, src: Path, x, y, w, h, fade, img: dict, name="photo", overlay=0.42):
    """가공한 사진 → 네이비 오버레이 → (호출자가 글자). 세 겹으로 깊이를 만든다 (§8)."""
    px = (int(w * PX_PER_PT), int(h * PX_PER_PT))
    dest = ctx.root / "assets" / "processed" / f"{src.stem}_{px[0]}x{px[1]}_{fade or 'none'}"
    out = treat_photo(src, dest, ctx.theme, px, focus=tuple(img.get("focus", (0.5, 0.45))),
                      saturation=img.get("saturation", 0.2), duotone=img.get("duotone", 0.5),
                      brightness=img.get("brightness", 0.92), fade=fade, fade_extent=img.get("fade_extent", 0.5),
                      overlay=img.get("overlay", overlay))
    pic = slide.shapes.add_picture(str(out), pt2emu(x), pt2emu(y), pt2emu(w), pt2emu(h))
    pic.name = name
    return pic


def _min_px_warn(rec, src: Path, need_w: int, label: str):
    from PIL import Image
    with Image.open(src) as im:
        if im.width < need_w:
            rec.warnings.append(f"{label}: 해상도 부족 ({im.width}px < {need_w}px)")


def cover(ctx: Ctx, spec: dict) -> None:
    """T1. 표지: 제목(크게), 본문·날짜·예배명(작게), 본문과 연관된 실사 배경."""
    cfg = ctx.cfg
    slide, rec = ctx.new_slide("T1", f"표지: {cfg['title']}", spec.get("notes", ""))
    src, credit = resolve_image(ctx, spec.get("image"), "표지")
    photo_x = W * 0.30
    if src:
        _min_px_warn(rec, src, 1920 if spec.get("full", False) else 1000, "표지 사진")
        _photo(ctx, slide, src, photo_x, 0, W - photo_x, H, "left", _opts(ctx, spec.get("image")),
               overlay=spec.get("overlay", 0.40))
        rec.images.append(str(src.name))
        if credit:
            caption(slide, ctx, W - MR - 640, H - 32, 640 + MR - 24, credit_line(credit), align="r",
                    size=ctx.s.credit, name="credit")
    elif credit:
        rec.warnings.append(f"표지 사진 라이선스 확인 필요: {credit.get('source_url')}")

    # 글자: 왼쪽 정렬. 장절 → 금색 선 → 제목 → (아래) 날짜·예배
    x, tw = ML, W * 0.56
    title_styles = {"body": ctx.st("heading", size=60)}
    t_shape, fit = place_text(slide, x, 0, tw, 200, cfg["title"], title_styles, [64, 60, 56, 52, 48], 1.28,
                              max_lines=3, name="title")
    fit_or_warn(rec, fit, 200, "제목")
    th = fit.height_pt
    top = (H - th) / 2 - 10
    t_shape.top, t_shape.height = pt2emu(top), pt2emu(th + 6)
    gold_rule(slide, ctx, x + 2, top - 26, 56)
    caption(slide, ctx, x, top - 70, tw, cfg["passage"], size=24, color=ctx.p.sub, name="passage")
    meta = " · ".join(v for v in (cfg.get("date_label") or cfg.get("date"), cfg.get("service"), cfg.get("preacher")) if v)
    caption(slide, ctx, x, H - MB - 30, tw, meta, size=18, name="meta")


def photo_statement(ctx: Ctx, spec: dict) -> None:
    """T6. 사진 + 한 문장 (비대칭). side: 사진 위치 right(기본)/left."""
    side = spec.get("side", "right")
    slide, rec = ctx.new_slide("T6", spec.get("summary") or spec["text"][:30], spec.get("notes", ""))
    src, credit = resolve_image(ctx, spec.get("image"), f"슬라이드 {rec.no}")
    pw = W * 0.56
    px = W - pw if side == "right" else 0
    if src:
        _min_px_warn(rec, src, 1000, "사진")
        _photo(ctx, slide, src, px, 0, pw, H, "left" if side == "right" else "right", _opts(ctx, spec.get("image")),
               overlay=spec.get("overlay", 0.35))
        rec.images.append(src.name)
        if credit:
            cx = W - MR - 460 if side == "right" else ML
            caption(slide, ctx, cx, H - 30, 460, credit_line(credit), align="r" if side == "right" else "l",
                    size=ctx.s.credit, name="credit")
    tx = ML if side == "right" else W - pw + 40 + 0
    tw = W - pw - ML + 60 if side == "right" else W - (W - pw) - MR - 40
    styles = {"body": ctx.st("scripture", size=40)}
    sh, fit = place_text(slide, tx, 0, tw, 300, spec["text"], styles, [44, 40, 36, 34], 1.5, max_lines=5,
                         name="statement")
    fit_or_warn(rec, fit, 300, "문장")
    top = (H - fit.height_pt) / 2
    sh.top, sh.height = pt2emu(top), pt2emu(fit.height_pt + 4)
    gold_rule(slide, ctx, tx + 2, top - 28, 40)
    if spec.get("source"):
        caption(slide, ctx, tx, top + fit.height_pt + 16, tw, spec["source"], name="source")
