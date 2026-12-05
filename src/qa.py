"""자체 검수 (§12) 중 코드로 확인할 수 있는 항목."""
from __future__ import annotations

import re

from pptx import Presentation
from pptx.oxml.ns import qn

from .layouts.base import SlideRecord

# 24pt 미만을 허용하는 상자 이름 (장절·출처·크레딧·진행 표시·메타)
SMALL_OK = ("caption", "ref", "progress", "credit", "source", "meta", "passage", "credits-list", "subtitle",
            "section-label", "event-")
EMU_PER_PT = 12700
REF_RE = re.compile(r"^[1-3]?[가-힣A-Za-z ]+\s?\d+:\d+([-–,\s\d:]*)$")


def check(pptx_path, records: list[SlideRecord], static: bool = False) -> list[str]:
    prs = Presentation(str(pptx_path))
    issues: list[str] = []
    sw, sh = prs.slide_width, prs.slide_height
    for i, slide in enumerate(prs.slides, 1):
        rec = records[i - 1] if i - 1 < len(records) else None
        for shp in _walk(slide.shapes):
            name = shp.name or ""
            # 화면 밖으로 나간 도형
            if shp.left is not None and shp.width is not None:
                if shp.left + shp.width > sw + 12700 or shp.top + shp.height > sh + 12700 or shp.left < -12700:
                    issues.append(f"{i}번: '{name}' 도형이 화면 밖으로 나감")
            if not shp.has_text_frame or name.startswith(SMALL_OK):
                continue
            for r in shp._element.iter(qn("a:r")):
                rPr = r.find(qn("a:rPr"))
                t = r.find(qn("a:t"))
                if rPr is None or t is None or not (t.text or "").strip():
                    continue
                sz = rPr.get("sz")
                if REF_RE.match((t.text or "").strip()):
                    continue  # 장절 표기는 작게 쓴다
                if sz and int(sz) < 2400 and rPr.get("baseline") is None:
                    issues.append(f"{i}번: '{name}'에 24pt 미만 글자({int(sz) / 100:g}pt): {t.text[:20]!r}")
                    break
        # 발표자 노트
        notes = slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip()
        if not notes and rec and rec.layout not in ("CR",):
            issues.append(f"{i}번({rec.layout}): 발표자 노트가 비어 있음")
        # 전환 효과
        xml = slide._element.xml
        if "<p:fade" not in xml:
            issues.append(f"{i}번: 페이드 전환이 없음")
    # 연속 레이아웃
    for a, b in zip(records, records[1:]):
        if a.layout == b.layout and not (a.group and a.group == b.group):
            issues.append(f"{a.no}·{b.no}번: 같은 레이아웃({a.layout})이 연속됨")
    for rec in records:
        for w in rec.warnings:
            issues.append(f"{rec.no}번({rec.layout}): {w}")
    return issues


def _walk(shapes):
    for s in shapes:
        yield s
        if s.shape_type == 6:  # group
            yield from _walk(s.shapes)
