"""T7 거대한 숫자 / T8 차트·표 / T9 타임라인 / T10 지도 / T11 대조 도식 (§8)."""
from __future__ import annotations

from lxml import etree
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.util import Pt

from ..pptx_utils import Para, add_line, add_rect, add_textbox, pt2emu, soft_shadow, style_run
from ..textfit import text_width_pt
from ..theme import rgb
from .base import H, MB, ML, MR, MT, THIRD, W, Ctx, caption, fit_or_warn, gold_rule, place_text


def _title(ctx: Ctx, slide, text: str, size=40):
    if not text:
        return MT
    add_textbox(slide, pt2emu(ML), pt2emu(MT), pt2emu(W - ML - MR), pt2emu(size * 1.5),
                [Para([(text, ctx.st("heading", size=size))])], name="title")
    return MT + size * 1.5 + 18


# ─── T7 ──────────────────────────────────────────────────────────────────────

def big_number(ctx: Ctx, spec: dict) -> None:
    slide, rec = ctx.new_slide("T7", f"숫자: {spec['number']} {spec.get('unit', '')}", spec.get("notes", ""))
    num, unit = str(spec["number"]), spec.get("unit", "")
    nst = ctx.st("keyword", size=ctx.s.big_number, tracking=-4)
    ust = ctx.st("heading", size=56, bold=False, family=ctx.f.scripture)
    nw = text_width_pt(num, nst.family, nst.size, tracking_pt=nst.tracking)
    x = ML + 10
    top = H / 2 - 150
    add_textbox(slide, pt2emu(x), pt2emu(top), pt2emu(nw + 30), pt2emu(240), [Para([(num, nst)], line_pt=230)],
                name="number")
    if unit:
        add_textbox(slide, pt2emu(x + nw + 18), pt2emu(top + 108), pt2emu(300), pt2emu(90),
                    [Para([(unit, ust)])], name="unit")
    gold_rule(slide, ctx, x + 6, top + 238, 56)
    styles = {"body": ctx.st("body", size=32)}
    sh, fit = place_text(slide, x + 4, top + 258, W * 0.62, 110, spec.get("label", ""), styles, [32, 30, 28], 1.4,
                         max_lines=2, name="label")
    fit_or_warn(rec, fit, 110, "설명")
    if spec.get("source"):
        caption(slide, ctx, ML, H - MB - 6, W - ML - MR, "출처: " + spec["source"], size=16, name="source")


# ─── T8 ──────────────────────────────────────────────────────────────────────

def chart(ctx: Ctx, spec: dict) -> None:
    """네이티브 차트(막대·꺾은선·도넛). highlight: 금색으로 칠할 항목 이름."""
    slide, rec = ctx.new_slide("T8", f"차트: {spec.get('title', '')}", spec.get("notes", ""))
    top = _title(ctx, slide, spec.get("title", ""))
    kind = spec.get("kind", "bar")
    cd = CategoryChartData()
    cd.categories = spec["categories"]
    series = spec["series"] if isinstance(spec["series"], list) else [spec["series"]]
    for s in series:
        cd.add_series(s["name"], s["values"])
    ctype = {"bar": XL_CHART_TYPE.COLUMN_CLUSTERED, "hbar": XL_CHART_TYPE.BAR_CLUSTERED,
             "line": XL_CHART_TYPE.LINE_MARKERS, "donut": XL_CHART_TYPE.DOUGHNUT}[kind]
    x, y, w, h = ML, top + 6, W - ML - MR, H - top - MB - 40
    gf = slide.shapes.add_chart(ctype, pt2emu(x), pt2emu(y), pt2emu(w), pt2emu(h), cd)
    gf.name = "chart"
    ch = gf.chart
    ch.has_title = False   # 제목은 슬라이드 제목으로 충분하다
    font = ch.font
    font.size = Pt(22)
    font.color.rgb = ctx.theme.c("sub")
    font.name = ctx.f.caption
    ch.has_legend = len(series) > 1 or kind == "donut"
    if ch.has_legend:
        ch.legend.position = XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(20)
    hl = set(spec.get("highlight", []))
    colors = [ctx.p.sub, ctx.p.blue]
    plot = ch.plots[0]
    if kind in ("bar", "hbar"):
        plot.gap_width = 70
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.font.size = Pt(24)
        dl.font.color.rgb = ctx.theme.c("text")
        dl.position = XL_LABEL_POSITION.OUTSIDE_END
        dl.number_format = spec.get("number_format", "General")
        dl.number_format_is_linked = False
    for si, s in enumerate(plot.series):
        base = colors[si % len(colors)]
        if kind == "donut":
            for pi, cat in enumerate(spec["categories"]):
                pt = s.points[pi]
                pt.format.fill.solid()
                pt.format.fill.fore_color.rgb = rgb(ctx.p.gold if cat in hl else [ctx.p.sub, ctx.p.blue, "#3A4A60"][pi % 3])
                pt.format.line.color.rgb = ctx.theme.c("bg")
            continue
        if kind == "line":
            s.format.line.color.rgb = rgb(base)
            s.format.line.width = Pt(2.5)
            s.smooth = False
        else:
            s.format.fill.solid()
            s.format.fill.fore_color.rgb = rgb(base)
            for pi, cat in enumerate(spec["categories"]):
                if cat in hl:
                    p = s.points[pi]
                    p.format.fill.solid()
                    p.format.fill.fore_color.rgb = ctx.theme.c("gold")
    if kind != "donut":
        va, ca = ch.value_axis, ch.category_axis
        va.visible = False
        va.has_major_gridlines = False
        ca.format.line.color.rgb = rgb("#3A4A60")
        ca.tick_labels.font.size = Pt(22)
        ca.tick_labels.font.color.rgb = ctx.theme.c("text")
        ca.has_major_gridlines = False
    if spec.get("source"):
        caption(slide, ctx, ML, H - MB - 6, W - ML - MR, "출처: " + spec["source"], size=16, name="source")


def table(ctx: Ctx, spec: dict) -> None:
    """네이티브 표: 최대 4열 × 5행. highlight: [[행, 열], ...] (0부터, 머리글 행 포함) 칸만 금색."""
    rows = spec["rows"]
    slide, rec = ctx.new_slide("T8", f"표: {spec.get('title', '')}", spec.get("notes", ""))
    if len(rows) > 5 or max(len(r) for r in rows) > 4:
        rec.warnings.append("표가 4열 × 5행을 넘음")
    top = _title(ctx, slide, spec.get("title", ""))
    nr, nc = len(rows), max(len(r) for r in rows)
    x, w = ML, W - ML - MR
    row_h = 62
    gf = slide.shapes.add_table(nr, nc, pt2emu(x), pt2emu(top + 20), pt2emu(w), pt2emu(row_h * nr))
    gf.name = "table"
    tbl = gf.table
    # 기본 표 스타일(줄무늬, 머리글 채우기)을 끈다
    tblPr = tbl._tbl.tblPr
    for a in ("firstRow", "bandRow"):
        tblPr.set(a, "0")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is not None:
        sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # No Style, No Grid
    hl = {tuple(c) for c in spec.get("highlight", [])}
    for r in range(nr):
        tbl.rows[r].height = pt2emu(row_h)
        for c in range(nc):
            cell = tbl.cell(r, c)
            cell.fill.background()
            txt = rows[r][c] if c < len(rows[r]) else ""
            cell.text = ""
            p = cell.text_frame.paragraphs[0]
            run = p.add_run()
            run.text = str(txt)
            color = ctx.p.gold if (r, c) in hl else (ctx.p.sub if r == 0 else ctx.p.text)
            st = ctx.st("body", size=24 if r == 0 else 26, color=color)
            style_run(run, st)
            cell.margin_left = cell.margin_right = pt2emu(10)
            cell.vertical_anchor = 3  # middle
            _cell_border(cell, bottom=("#3A4A60" if r < nr - 1 else None), header=(r == 0), gold=ctx.p.gold)
    if spec.get("source"):
        caption(slide, ctx, ML, H - MB - 6, W - ML - MR, "출처: " + spec["source"], size=16, name="source")


def _cell_border(cell, bottom: str | None, header: bool, gold: str):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        el = etree.SubElement(tcPr, qn(tag))
        color = None
        width = 0
        if tag == "a:lnB" and (bottom or header):
            color, width = (gold, 9525) if header else (bottom, 6350)
        if color:
            el.set("w", str(width))
            sf = etree.SubElement(el, qn("a:solidFill"))
            c = etree.SubElement(sf, qn("a:srgbClr"))
            c.set("val", color.lstrip("#"))
        else:
            el.set("w", "0")
            etree.SubElement(el, qn("a:noFill"))
    # tcPr 자식 순서: lnL lnR lnT lnB ... fill — 채우기를 뒤로
    for k in list(tcPr):
        if k.tag in (qn("a:noFill"), qn("a:solidFill")):
            tcPr.remove(k)
            tcPr.append(k)


# ─── T9 ──────────────────────────────────────────────────────────────────────

def timeline(ctx: Ctx, spec: dict) -> None:
    """가로축 연대. events: [{year, label, bible: bool}] — 성경 사건은 금색 점, 세계사는 보조색."""
    slide, rec = ctx.new_slide("T9", f"타임라인: {spec.get('title', '')}", spec.get("notes", ""))
    _title(ctx, slide, spec.get("title", ""))
    evs = sorted(spec["events"], key=lambda e: e["year"])
    y0, y1 = min(e["year"] for e in evs), max(e["year"] for e in evs)
    pad = (y1 - y0) * 0.06 or 1
    y0, y1 = y0 - pad, y1 + pad
    x0, x1 = ML + 10, W - MR - 10
    axis_y = H / 2 + 20
    add_line(slide, pt2emu(x0), pt2emu(axis_y), pt2emu(x1), pt2emu(axis_y), "#3A4A60", 1.0, name="axis")
    fmt = spec.get("year_format") or (lambda y: f"BC {-y}" if y < 0 else (f"AD {y}" if spec.get("ad") else str(y)))
    if isinstance(fmt, str):
        tpl = fmt
        fmt = lambda y: tpl.format(abs=abs(y), y=y)
    gap = (x1 - x0) / max(len(evs), 1)
    lw = max(170.0, min(250.0, gap * 1.6))      # 위·아래 번갈아 놓으니 이웃과 겹치지 않는 폭
    bh = 112
    for i, e in enumerate(evs):
        x = x0 + (e["year"] - y0) / (y1 - y0) * (x1 - x0)
        bible = e.get("bible", True)
        color = ctx.p.gold if bible else ctx.p.blue
        d = 13 if bible else 10
        add_rect(slide, pt2emu(x - d / 2), pt2emu(axis_y - d / 2), pt2emu(d), pt2emu(d), color,
                 shape=MSO_SHAPE.OVAL, name=f"dot-{i + 1}")
        up = (i % 2 == 0)
        ly = axis_y - 26 - bh if up else axis_y + 26
        add_line(slide, pt2emu(x), pt2emu(axis_y + (-d if up else d)), pt2emu(x), pt2emu(axis_y + (-22 if up else 22)),
                 "#3A4A60", 0.75)
        lst = ctx.st("body", size=28, color=ctx.p.text if bible else ctx.p.text)
        yst = ctx.st("caption", size=24, color=ctx.p.gold if bible else ctx.p.sub)
        paras = [Para([(e.get("year_label") or fmt(e["year"]), yst)], line_pt=30),
                 Para([(e["label"], lst)], line_pt=34)]
        bx = min(max(x - lw / 2, ML - 40), W - MR + 40 - lw)   # 화면 밖으로 나가지 않게
        add_textbox(slide, pt2emu(bx), pt2emu(ly), pt2emu(lw), pt2emu(bh), paras, anchor="b" if up else "t",
                    name=f"event-{i + 1}")
    # 가운데 정렬
    for shp in slide.shapes:
        if shp.name.startswith("event-"):
            for p in shp.text_frame.paragraphs:
                p.alignment = 2
    if spec.get("source"):
        caption(slide, ctx, ML, H - MB - 6, W - ML - MR, "출처: " + spec["source"], size=16, name="source")


# ─── T10 ─────────────────────────────────────────────────────────────────────

def map_slide(ctx: Ctx, spec: dict) -> None:
    """지도 PNG(visuals.render_map으로 만든 것 또는 사용자 제공) + 제목 + 출처."""
    from .cover import resolve_image
    slide, rec = ctx.new_slide("T10", f"지도: {spec.get('title', '')}", spec.get("notes", ""))
    img = spec.get("image")
    if spec.get("places"):
        from ..visuals import render_map
        out = ctx.root / "assets" / "processed" / f"map_{rec.no}.png"
        render_map(spec, out, ctx.theme, size=(int(W * 0.62 * 2), int(H * 2)))
        used_ob = any(pl.get("lat") is None for pl in spec["places"])
        src_txt = "Natural Earth (퍼블릭 도메인)" + (" · OpenBible.info 지명 좌표 (CC BY 4.0)" if used_ob else "")
        img = {"file": str(out.relative_to(ctx.root)),
               "credit": {"file": str(out), "source": src_txt,
                          "author": "직접 제작", "license": "", "title": "지도"}}
    src, credit = resolve_image(ctx, img, f"슬라이드 {rec.no}")
    mx = W * 0.38
    if src:
        pic = slide.shapes.add_picture(str(src), pt2emu(mx), 0, pt2emu(W - mx), pt2emu(H))
        pic.name = "map"
    styles = {"body": ctx.st("heading", size=44)}
    sh, fit = place_text(slide, ML, 0, mx - ML - 20, 200, spec.get("title", ""), styles, [44, 40, 36], 1.3,
                         max_lines=3, name="title")
    top = H / 2 - fit.height_pt / 2 - 30
    sh.top, sh.height = pt2emu(top), pt2emu(fit.height_pt + 4)
    gold_rule(slide, ctx, ML + 2, top - 26, 40)
    if spec.get("subtitle"):
        caption(slide, ctx, ML, top + fit.height_pt + 14, mx - ML - 20, spec["subtitle"], size=24, name="subtitle")
    if credit:
        caption(slide, ctx, W - MR - 520, H - 30, 520, credit.get("source", ""), align="r", size=ctx.s.credit,
                name="credit")


# ─── T11 ─────────────────────────────────────────────────────────────────────

def contrast(ctx: Ctx, spec: dict) -> None:
    """대조 도식 A ↔ B. emphasis: 'a' 또는 'b' — 강조할 쪽은 아이보리, 다른 쪽은 보조색."""
    a, b = spec["a"], spec["b"]
    slide, rec = ctx.new_slide("T11", f"대조: {a['title']} ↔ {b['title']}", spec.get("notes", ""))
    top = _title(ctx, slide, spec.get("title", ""), size=36) if spec.get("title") else MT + 40
    emph = spec.get("emphasis", "b")
    col_w = (W - ML - MR - 120) / 2
    xs = [ML + 10, ML + 10 + col_w + 120]
    mid_x = ML + 10 + col_w + 60
    cy = (top + H - MB) / 2
    add_line(slide, pt2emu(mid_x), pt2emu(cy - 110), pt2emu(mid_x), pt2emu(cy + 110), ctx.p.gold, 0.75,
             name="divider")
    for side, x in zip(("a", "b"), xs):
        d = spec[side]
        strong = side == emph
        tcol = ctx.p.text if strong else ctx.p.sub
        tst = ctx.st("heading", size=48, color=tcol)
        bst = ctx.st("body", size=28, color=tcol)
        paras = [Para([(d["title"], tst)], after_pt=16, line_pt=60)]
        for line in d.get("lines", []):
            paras.append(Para([(line, bst)], line_pt=40))
        h = 60 + 16 + 40 * len(d.get("lines", []))
        add_textbox(slide, pt2emu(x), pt2emu(cy - h / 2), pt2emu(col_w), pt2emu(h + 8), paras, name=f"side-{side}")


# ─── 층 도식 (구조·계층) ──────────────────────────────────────────────────────

def layers(ctx: Ctx, spec: dict) -> None:
    """아래(기초)에서 위로 쌓이는 층. items는 아래부터. 클릭마다 한 층씩 올라간다(기초는 처음부터 보임)."""
    from .. import animation as anim
    items = spec["items"]
    slide, rec = ctx.new_slide("T11L", f"층 도식: {' → '.join(items)}", spec.get("notes", ""))
    _title(ctx, slide, spec.get("title", ""), size=40)
    n = len(items)
    row_h, gap = 58.0, 12.0
    total = n * row_h + (n - 1) * gap
    bottom = H - MB - 40
    cx = W / 2 + 40
    w0, dw = 640.0, 70.0
    shapes = []
    for i, label in enumerate(items):
        w = w0 - dw * i
        y = bottom - (i + 1) * row_h - i * gap
        base = i == 0
        rect = add_rect(slide, pt2emu(cx - w / 2), pt2emu(y), pt2emu(w), pt2emu(row_h), "#1A2B44",
                        line_color=ctx.p.gold if base else "#34496A", line_pt=0.75, name=f"layer-{i + 1}")
        soft_shadow(rect, blur_pt=24, dist_pt=6, alpha=0.18)
        tf = rect.text_frame
        tf.margin_left = tf.margin_right = 0
        p = tf.paragraphs[0]
        p.alignment = 2
        r = p.add_run()
        r.text = label
        style_run(r, ctx.st("body", size=28, color=ctx.p.text))
        shapes.append(rect)
    if spec.get("base_label"):
        caption(slide, ctx, cx - w0 / 2, bottom + 10, w0, spec["base_label"], align="ctr", size=18, name="caption")
    if not ctx.static and n > 1:
        ctx.apply_steps(slide, [anim.Step(appear=[s.shape_id]) for s in shapes[1:]])
