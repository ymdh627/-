"""디자인 시스템 (§3). 색·글꼴·크기·격자를 한곳에서 정한다.

글꼴 이름은 PowerPoint가 쓰는 '레거시 패밀리 이름'(nameID 1)으로 적는다.
예: Noto Serif KR의 SemiBold 웨이트는 Windows에서 "Noto Serif KR SemiBold"라는 별도 패밀리로 보인다.
그래서 굵기를 bold 속성 대신 패밀리 이름으로 고른다.
"""
from __future__ import annotations

from dataclasses import dataclass, field

from pptx.dml.color import RGBColor
from pptx.util import Emu, Pt


def rgb(hex_: str) -> RGBColor:
    return RGBColor.from_string(hex_.lstrip("#").upper())


@dataclass(frozen=True)
class Palette:
    bg: str = "#0F1B2D"          # 딥 네이비
    bg_edge: str = "#0A1422"     # 비네팅 가장자리
    bg_center: str = "#14243B"   # 비네팅 중심
    text: str = "#EDE6D8"        # 웜 아이보리 (순백 금지)
    sub: str = "#9FAEC2"         # 블루 그레이: 영어·원어·출처·장절
    gold: str = "#C9A86A"        # 앤티크 골드: 슬라이드당 한 곳
    blue: str = "#7FA3B8"        # 스모키 블루: 도표 두 번째 계열
    dim: str = "#5E6B7D"         # 흐려진 구절 색(투명도 대신 쓰는 정적 버전)


@dataclass(frozen=True)
class Fonts:
    # (패밀리 이름, 대체 글꼴)
    scripture: str = "Noto Serif KR SemiBold"
    keyword: str = "Noto Serif KR Black"
    heading: str = "Noto Serif KR"          # + bold=True → Bold 웨이트
    body: str = "Pretendard Medium"
    body_strong: str = "Pretendard SemiBold"
    caption: str = "Pretendard"
    english: str = "Cormorant Garamond Medium"   # + italic=True
    greek: str = "Gentium Plus"
    hebrew: str = "Ezra SIL"

    fallbacks: dict = field(default_factory=lambda: {
        "Noto Serif KR SemiBold": "KoPub바탕체 Medium / 바탕",
        "Noto Serif KR Black": "KoPub바탕체 Bold / 바탕",
        "Noto Serif KR": "KoPub바탕체 / 바탕",
        "Pretendard Medium": "맑은 고딕",
        "Pretendard SemiBold": "맑은 고딕",
        "Pretendard": "맑은 고딕",
        "Cormorant Garamond Medium": "EB Garamond / Georgia",
        "Gentium Plus": "SBL Greek / Times New Roman",
        "Ezra SIL": "SBL Hebrew / Times New Roman",
    })


@dataclass(frozen=True)
class Sizes:
    scripture: int = 40       # 36~44
    scripture_min: int = 34   # 길어서 자동 축소할 때 하한
    keyword: int = 140        # 96~160
    keyword_min: int = 96
    heading: int = 56         # 48~64
    body: int = 30            # 28~34
    english: int = 24         # 20~26
    greek: int = 26           # 22~28
    hebrew: int = 30          # 24~30
    caption: int = 17         # 16~18 (장절·출처)
    credit: int = 14          # 사진 크레딧
    big_number: int = 200


@dataclass(frozen=True)
class Theme:
    name: str = "navy-classic"
    palette: Palette = field(default_factory=Palette)
    fonts: Fonts = field(default_factory=Fonts)
    sizes: Sizes = field(default_factory=Sizes)

    # 16:9 = 13.333in × 7.5in
    slide_w: Emu = Emu(12192000)
    slide_h: Emu = Emu(6858000)

    gold_line_pt: float = 0.75
    transition_ms: int = 600
    fade_ms: int = 500
    dim_opacity: float = 0.5

    # 격자: 텍스트 시작선은 왼쪽 1/3 지점 근처(비대칭), 여백은 넉넉히
    @property
    def margin_x(self) -> Emu:
        return Emu(int(self.slide_w * 0.085))

    @property
    def margin_y(self) -> Emu:
        return Emu(int(self.slide_h * 0.11))

    @property
    def third_x(self) -> Emu:
        """왼쪽 1/3 정렬선. 긴 텍스트 블록은 여기서 시작한다."""
        return Emu(int(self.slide_w * 0.20))

    def c(self, key: str) -> RGBColor:
        return rgb(getattr(self.palette, key))


THEMES = {"navy-classic": Theme()}


def get_theme(name: str = "navy-classic") -> Theme:
    try:
        return THEMES[name]
    except KeyError:
        raise SystemExit(f"알 수 없는 테마: {name} (가능: {', '.join(THEMES)})")


PT = Pt  # re-export
