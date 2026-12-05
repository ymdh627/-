"""python-pptx 위에 얹는 작은 도구들: 글꼴 3종(latin/ea/cs) 지정, 수동 줄바꿈 문단,
투명도, 그림자, 슬라이드 배경 이미지, 발표자 노트."""
from __future__ import annotations

import copy
from dataclasses import dataclass, field
from pathlib import Path

from lxml import etree
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

from .theme import Theme, rgb

EMU_PER_PT = 12700


def pt2emu(v: float) -> Emu:
    return Emu(int(round(v * EMU_PER_PT)))


def emu2pt(v: int) -> float:
    return v / EMU_PER_PT


# ─── 글자 서식 ────────────────────────────────────────────────────────────────

@dataclass
class Style:
    family: str
    size: float
    color: str
    bold: bool = False
    italic: bool = False
    tracking: float = 0.0       # pt 단위 자간 (음수면 좁게)
    superscript: bool = False
    lang: str = "ko-KR"

    def but(self, **kw) -> "Style":
        d = dict(self.__dict__)
        d.update(kw)
        return Style(**d)


def style_run(run, st: Style) -> None:
    f = run.font
    f.size = Pt(st.size)
    f.bold = st.bold
    f.italic = st.italic
    f.color.rgb = rgb(st.color)
    rPr = run._r.get_or_add_rPr()
    rPr.set("lang", st.lang)
    if st.lang != "en-US":
        rPr.set("altLang", "en-US")
    if st.tracking:
        rPr.set("spc", str(int(round(st.tracking * 100))))
    if st.superscript:
        rPr.set("baseline", "30000")
    # latin / ea / cs 세 곳 모두 같은 글꼴을 넣어야 한글·원어가 의도한 글꼴로 나온다
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = etree.SubElement(rPr, qn(tag))
        el.set("typeface", st.family)
    _order_rpr(rPr)


_RPR_ORDER = ["a:ln", "a:noFill", "a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:grpFill",
              "a:effectLst", "a:effectDag", "a:highlight", "a:uLnTx", "a:uLn", "a:uFillTx", "a:uFill",
              "a:latin", "a:ea", "a:cs", "a:sym", "a:hlinkClick", "a:hlinkMouseOver", "a:rtl", "a:extLst"]


def _order_rpr(rPr) -> None:
    """스키마 순서대로 자식 요소를 정렬한다(PowerPoint는 순서가 틀리면 복구 대화상자를 띄운다)."""
    rank = {qn(t): i for i, t in enumerate(_RPR_ORDER)}
    kids = list(rPr)
    kids.sort(key=lambda e: rank.get(e.tag, 99))
    for k in kids:
        rPr.remove(k)
        rPr.append(k)


def set_run_alpha(run, alpha: float) -> None:
    """글자색 투명도 (0~1, 1=불투명)."""
    rPr = run._r.get_or_add_rPr()
    clr = rPr.find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
    if clr is not None:
        a = etree.SubElement(clr, qn("a:alpha"))
        a.set("val", str(int(alpha * 100000)))


# ─── 텍스트 상자 ──────────────────────────────────────────────────────────────

@dataclass
class Para:
    runs: list[tuple[str, Style]]          # (글자, 서식); 글자 안의 "\n"은 줄바꿈(<a:br/>)
    align: str = "l"                        # l, ctr, r, just
    line_pt: float | None = None            # 줄 간격(pt, 고정값)
    before_pt: float = 0
    after_pt: float = 0
    rtl: bool = False


ALIGN = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT, "just": PP_ALIGN.JUSTIFY}


def add_textbox(slide, x, y, w, h, paras: list[Para], anchor: str = "t", name: str | None = None):
    tb = slide.shapes.add_textbox(x, y, w, h)
    if name:
        tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    bodyPr = tf._txBody.find(qn("a:bodyPr"))
    for tag in ("a:spAutoFit", "a:normAutofit"):
        for el in bodyPr.findall(qn(tag)):
            bodyPr.remove(el)
    etree.SubElement(bodyPr, qn("a:noAutofit"))

    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = ALIGN[para.align]
        if para.line_pt:
            p.line_spacing = Pt(para.line_pt)
        if para.before_pt:
            p.space_before = Pt(para.before_pt)
        if para.after_pt:
            p.space_after = Pt(para.after_pt)
        if para.rtl:
            p._p.get_or_add_pPr().set("rtl", "1")
        for text, st in para.runs:
            parts = text.split("\n")
            for j, part in enumerate(parts):
                if j > 0:
                    _add_br(p, st)
                if part:
                    r = p.add_run()
                    r.text = part
                    style_run(r, st)
        # 빈 문단 끝 글자 크기(커서 높이)도 맞춘다
        if para.runs:
            endp = p._p.get_or_add_endParaRPr()
            endp.set("sz", str(int(para.runs[-1][1].size * 100)))
    return tb


def _add_br(p, st: Style) -> None:
    br = etree.SubElement(p._p, qn("a:br"))
    rPr = etree.SubElement(br, qn("a:rPr"))
    rPr.set("lang", st.lang)
    rPr.set("sz", str(int(st.size * 100)))
    # endParaRPr 뒤에 오면 안 된다
    end = p._p.find(qn("a:endParaRPr"))
    if end is not None:
        p._p.remove(end)
        p._p.append(end)


# ─── 도형 ─────────────────────────────────────────────────────────────────────

def add_line(slide, x1, y1, x2, y2, color: str, width_pt: float = 0.75, name: str | None = None, alpha: float | None = None):
    ln = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, x1, y1, x2, y2)
    ln.line.color.rgb = rgb(color)
    ln.line.width = Pt(width_pt)
    if alpha is not None:
        clr = ln.line._get_or_add_ln().find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
        a = etree.SubElement(clr, qn("a:alpha"))
        a.set("val", str(int(alpha * 100000)))
    if name:
        ln.name = name
    return ln


def add_rect(slide, x, y, w, h, color: str, alpha: float = 1.0, name: str | None = None, shape=MSO_SHAPE.RECTANGLE,
             line_color: str | None = None, line_pt: float = 0.75):
    sp = slide.shapes.add_shape(shape, x, y, w, h)
    sp.fill.solid()
    sp.fill.fore_color.rgb = rgb(color)
    if alpha < 1.0:
        clr = sp.fill._xPr.find(qn("a:solidFill") + "/" + qn("a:srgbClr"))
        a = etree.SubElement(clr, qn("a:alpha"))
        a.set("val", str(int(alpha * 100000)))
    if line_color:
        sp.line.color.rgb = rgb(line_color)
        sp.line.width = Pt(line_pt)
    else:
        sp.line.fill.background()
    sp.shadow.inherit = False
    if name:
        sp.name = name
    # 도형 안 기본 글자 스타일 제거(빈 텍스트)
    return sp


def soft_shadow(shape, blur_pt: float = 24, dist_pt: float = 6, alpha: float = 0.18, color: str = "000000") -> None:
    """옅고 넓은 그림자 (투명도 80% 이상, 흐림 20pt 이상) — §8."""
    spPr = shape._element.spPr
    eff = spPr.find(qn("a:effectLst"))
    if eff is None:
        eff = etree.SubElement(spPr, qn("a:effectLst"))
    for k in list(eff):
        eff.remove(k)
    sh = etree.SubElement(eff, qn("a:outerShdw"))
    sh.set("blurRad", str(int(blur_pt * EMU_PER_PT)))
    sh.set("dist", str(int(dist_pt * EMU_PER_PT)))
    sh.set("dir", "5400000")
    sh.set("algn", "t")
    sh.set("rotWithShape", "0")
    c = etree.SubElement(sh, qn("a:srgbClr"))
    c.set("val", color)
    a = etree.SubElement(c, qn("a:alpha"))
    a.set("val", str(int(alpha * 100000)))


# ─── 배경·노트 ────────────────────────────────────────────────────────────────

def set_background_image(slide, image_path: Path) -> None:
    """슬라이드 배경을 그림으로 채운다(선택·이동되지 않는 진짜 배경)."""
    _, rId = slide.part.get_or_add_image_part(str(image_path))
    cSld = slide._element.find(qn("p:cSld"))
    old = cSld.find(qn("p:bg"))
    if old is not None:
        cSld.remove(old)
    bg = etree.Element(qn("p:bg"))
    bgPr = etree.SubElement(bg, qn("p:bgPr"))
    blip_fill = etree.SubElement(bgPr, qn("a:blipFill"), dpi="0", rotWithShape="1")
    blip = etree.SubElement(blip_fill, qn("a:blip"))
    blip.set(qn("r:embed"), rId)
    etree.SubElement(blip_fill, qn("a:srcRect"))
    stretch = etree.SubElement(blip_fill, qn("a:stretch"))
    etree.SubElement(stretch, qn("a:fillRect"))
    etree.SubElement(bgPr, qn("a:effectLst"))
    cSld.insert(0, bg)


def set_background_color(slide, color: str) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)


def set_notes(slide, text: str) -> None:
    if not text:
        return
    slide.notes_slide.notes_text_frame.text = text.strip()


def shape_id(shape) -> int:
    return shape.shape_id
