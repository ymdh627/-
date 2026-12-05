"""슬라이드 전환(<p:transition>)과 클릭 애니메이션(<p:timing>)을 XML로 직접 넣는다 (§4.3).

python-pptx는 애니메이션을 지원하지 않는다. 여기서 만드는 XML은 PowerPoint가 저장하는 형태를 그대로 따른다.

- 전환: 페이드 0.6초. p14:dur(밀리초)를 쓰고, 이를 모르는 프로그램을 위해 mc:Fallback(spd="med")을 둔다.
- 입장: 페이드(presetID 10, entr), 0.5초.
- 흐리게: 투명도 강조 효과(presetID 9, emph) → 불투명도 50%.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from lxml import etree
from pptx.oxml.ns import qn

NS_P = "http://schemas.openxmlformats.org/presentationml/2006/main"
NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
NS_P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


# ─── 전환 ─────────────────────────────────────────────────────────────────────

def set_fade_transition(slide, ms: int = 600) -> None:
    sld = slide._element
    for el in sld.findall(qn("p:transition")):
        sld.remove(el)
    for el in sld.findall(f"{{{NS_MC}}}AlternateContent"):
        if el.find(f".//{{{NS_P}}}transition") is not None:
            sld.remove(el)
    spd = "fast" if ms <= 500 else ("med" if ms <= 750 else "slow")
    xml = (
        f'<mc:AlternateContent xmlns:mc="{NS_MC}">'
        f'<mc:Choice xmlns:p14="{NS_P14}" Requires="p14">'
        f'<p:transition xmlns:p="{NS_P}" spd="{spd}" p14:dur="{ms}"><p:fade/></p:transition>'
        f"</mc:Choice>"
        f'<mc:Fallback><p:transition xmlns:p="{NS_P}" spd="{spd}"><p:fade/></p:transition></mc:Fallback>'
        f"</mc:AlternateContent>"
    )
    el = etree.fromstring(xml)
    _insert_after_cSld(sld, el)


def _insert_after_cSld(sld, el) -> None:
    """p:sld 자식 순서: cSld, clrMapOvr, transition, timing, extLst."""
    anchor = sld.find(qn("p:clrMapOvr"))
    if anchor is None:
        anchor = sld.find(qn("p:cSld"))
    anchor.addnext(el)


# ─── 클릭 애니메이션 ───────────────────────────────────────────────────────────

@dataclass
class Step:
    """클릭 한 번에 일어나는 일."""
    appear: list[int] = field(default_factory=list)   # 페이드 인할 도형 id
    dim: list[int] = field(default_factory=list)      # 투명도 50%로 흐릴 도형 id


class _Ids:
    def __init__(self):
        self.n = 2  # 1=tmRoot, 2=mainSeq

    def __call__(self) -> int:
        self.n += 1
        return self.n


def _fade_in(ids: _Ids, spid: int, node_type: str, dur: int) -> str:
    return (
        f'<p:par><p:cTn id="{ids()}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="{node_type}">'
        f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        f'<p:set><p:cBhvr><p:cTn id="{ids()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
        f'<p:to><p:strVal val="visible"/></p:to></p:set>'
        f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{ids()}" dur="{dur}"/>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
        f"</p:childTnLst></p:cTn></p:par>"
    )


def _dim(ids: _Ids, spid: int, node_type: str, dur: int, opacity: float) -> str:
    return (
        f'<p:par><p:cTn id="{ids()}" presetID="9" presetClass="emph" presetSubtype="0" fill="hold" grpId="1" nodeType="{node_type}">'
        f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        f'<p:set><p:cBhvr><p:cTn id="{ids()}" dur="{dur}" fill="hold"/>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.opacity</p:attrName></p:attrNameLst></p:cBhvr>'
        f'<p:to><p:strVal val="{opacity:g}"/></p:to></p:set>'
        f'<p:animEffect filter="image" prLst="opacity: {opacity:g} "><p:cBhvr rctx="IE"><p:cTn id="{ids()}" dur="{dur}" fill="hold"/>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
        f"</p:childTnLst></p:cTn></p:par>"
    )


def set_click_sequence(slide, steps: list[Step], fade_ms: int = 500, dim_opacity: float = 0.5) -> None:
    """steps 순서대로 클릭마다 실행되는 애니메이션을 만든다."""
    sld = slide._element
    for el in sld.findall(qn("p:timing")):
        sld.remove(el)
    steps = [s for s in steps if s.appear or s.dim]
    if not steps:
        return

    ids = _Ids()
    clicks = []
    appeared: list[int] = []
    dimmed: list[int] = []
    for step in steps:
        outer, inner = ids(), ids()
        effects = []
        first = True
        for spid in step.appear:
            effects.append(_fade_in(ids, spid, "clickEffect" if first else "withEffect", fade_ms))
            first = False
            appeared.append(spid)
        for spid in step.dim:
            effects.append(_dim(ids, spid, "clickEffect" if first else "withEffect", fade_ms, dim_opacity))
            first = False
            dimmed.append(spid)
        clicks.append(
            f'<p:par><p:cTn id="{outer}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst>'
            f'<p:par><p:cTn id="{inner}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            + "".join(effects)
            + "</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>"
        )

    bld = "".join(f'<p:bldP spid="{s}" grpId="0" animBg="1"/>' for s in dict.fromkeys(appeared))
    bld += "".join(f'<p:bldP spid="{s}" grpId="1" animBg="1"/>' for s in dict.fromkeys(dimmed))
    xml = (
        f'<p:timing xmlns:p="{NS_P}"><p:tnLst><p:par>'
        f'<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
        f'<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
        + "".join(clicks)
        + "</p:childTnLst></p:cTn>"
        '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
        "</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>"
        f"<p:bldLst>{bld}</p:bldLst></p:timing>"
    )
    timing = etree.fromstring(xml)
    # transition(또는 그 AlternateContent) 뒤, extLst 앞
    ext = sld.find(qn("p:extLst"))
    if ext is not None:
        ext.addprevious(timing)
    else:
        sld.append(timing)


def cumulative_steps(spids: list[int], first_on_click: bool, dim_previous: bool = True) -> list[Step]:
    """구절 묶음·기도제목처럼 '하나씩 나타나고 앞의 것은 흐려지는' 순서를 만든다."""
    steps = []
    for i, sid in enumerate(spids):
        if i == 0 and not first_on_click:
            continue
        prev = [spids[i - 1]] if (dim_previous and i > 0) else []
        steps.append(Step(appear=[sid], dim=prev))
    return steps
