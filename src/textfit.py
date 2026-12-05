"""글자 폭을 실제 글꼴로 재서 줄을 나누고, 상자에 맞는 크기를 고른다.

PowerPoint와 LibreOffice는 한글 줄바꿈 규칙이 서로 다르다(어절 단위 vs 음절 단위).
화면마다 다르게 깨지지 않도록 줄바꿈을 여기서 계산해 수동 줄바꿈으로 넣는다.
"""
from __future__ import annotations

from dataclasses import dataclass
from functools import lru_cache
from pathlib import Path

from PIL import ImageFont

ROOT = Path(__file__).resolve().parent.parent
FONT_DIRS = [ROOT / "fonts", Path.home() / ".fonts", Path("/usr/share/fonts")]

# PowerPoint 패밀리 이름(+굵게/기울임) → 글꼴 파일
FONT_FILES = {
    ("Noto Serif KR", False, False): "NotoSerifKR-Regular.ttf",
    ("Noto Serif KR", True, False): "NotoSerifKR-Bold.ttf",
    ("Noto Serif KR SemiBold", False, False): "NotoSerifKR-SemiBold.ttf",
    ("Noto Serif KR Black", False, False): "NotoSerifKR-Black.ttf",
    ("Pretendard", False, False): "Pretendard-Regular.otf",
    ("Pretendard", True, False): "Pretendard-Bold.otf",
    ("Pretendard Medium", False, False): "Pretendard-Medium.otf",
    ("Pretendard SemiBold", False, False): "Pretendard-SemiBold.otf",
    ("Pretendard ExtraBold", False, False): "Pretendard-ExtraBold.otf",
    ("Cormorant Garamond Medium", False, True): "CormorantGaramond-MediumItalic.ttf",
    ("Cormorant Garamond Medium", False, False): "CormorantGaramond-Medium.ttf",
    ("Cormorant Garamond SemiBold", False, True): "CormorantGaramond-SemiBoldItalic.ttf",
    ("Gentium Plus", False, False): "GentiumPlus-Regular.ttf",
    ("Gentium Plus", False, True): "GentiumPlus-Italic.ttf",
    ("Ezra SIL", False, False): "SILEOT.ttf",
    ("Noto Serif Hebrew Medium", False, False): "NotoSerifHebrew-Medium.ttf",
}

_REF_SIZE = 200  # 이 크기로 재고 비례 환산한다


def _find(fname: str) -> Path | None:
    for d in FONT_DIRS:
        p = d / fname
        if p.exists():
            return p
        if d.exists():
            hit = next(d.rglob(fname), None)
            if hit:
                return hit
    return None


@lru_cache(maxsize=64)
def _font(family: str, bold: bool, italic: bool) -> ImageFont.FreeTypeFont | None:
    fname = FONT_FILES.get((family, bold, italic)) or FONT_FILES.get((family, False, False))
    if not fname:
        return None
    path = _find(fname)
    if not path:
        return None
    return ImageFont.truetype(str(path), _REF_SIZE)


def text_width_pt(text: str, family: str, size_pt: float, bold=False, italic=False, tracking_pt: float = 0.0) -> float:
    """글자열의 폭(pt). 글꼴 파일이 없으면 보수적인 추정값을 쓴다."""
    f = _font(family, bold, italic)
    if f is None:
        w = 0.0
        for ch in text:
            if "가" <= ch <= "힣" or "㄰" <= ch <= "㆏":
                w += 0.95
            elif ch == " ":
                w += 0.28
            else:
                w += 0.55
        base = w * size_pt
    else:
        base = f.getlength(text) * size_pt / _REF_SIZE
    return base + tracking_pt * max(len(text) - 1, 0)


@dataclass
class Token:
    """줄바꿈 단위. 앞에 공백이 오는지(space_before)를 함께 기억한다."""
    text: str
    style: str = "body"      # 호출자가 정하는 서식 이름 (예: "verse_no", "body", "hl")
    space_before: bool = True
    glue_next: bool = False   # 다음 토큰과 같은 줄에 붙어 있어야 함 (절 번호 + 첫 어절)


def tokenize(text: str, style: str = "body") -> list[Token]:
    out = []
    for i, w in enumerate(text.split()):
        out.append(Token(w, style, space_before=(i > 0)))
    return out


def _line_width(tokens: list[Token], measure) -> float:
    w = 0.0
    for i, t in enumerate(tokens):
        if i > 0 and t.space_before:
            w += measure(" ", t.style)
        w += measure(t.text, t.style)
    return w


def _units(tokens: list[Token]) -> list[list[Token]]:
    """glue_next로 묶인 토큰을 나눌 수 없는 한 덩어리로 만든다."""
    units, cur = [], []
    for t in tokens:
        cur.append(t)
        if not t.glue_next:
            units.append(cur)
            cur = []
    if cur:
        units.append(cur)
    return units


def wrap_greedy(tokens: list[Token], max_w: float, measure) -> list[list[Token]]:
    lines: list[list[Token]] = []
    cur: list[Token] = []
    for unit in _units(tokens):
        trial = cur + unit
        if cur and _line_width(trial, measure) > max_w:
            lines.append(cur)
            cur = list(unit)
        else:
            cur = trial
    if cur:
        lines.append(cur)
    return lines


def wrap_balanced(tokens: list[Token], max_w: float, measure, min_ratio: float = 0.55) -> list[list[Token]]:
    """같은 줄 수를 유지하는 가장 좁은 폭을 찾아 줄 길이를 고르게 한다.

    마지막 줄에 한두 어절만 남는 '외톨이 줄'을 막는다.
    """
    base = wrap_greedy(tokens, max_w, measure)
    n = len(base)
    if n <= 1:
        return base
    lo, hi = max_w * min_ratio, max_w
    best = base
    for _ in range(14):
        mid = (lo + hi) / 2
        trial = wrap_greedy(tokens, mid, measure)
        if len(trial) <= n:
            best, hi = trial, mid
        else:
            lo = mid
    return best


@dataclass
class Fit:
    size: float
    lines: list[list[Token]]
    line_pt: float

    @property
    def height_pt(self) -> float:
        return len(self.lines) * self.line_pt


def fit_tokens(tokens, max_w_pt, max_h_pt, sizes, measure_at, line_ratio=1.55, max_lines=None, balanced=True) -> Fit:
    """sizes(큰 것부터)를 차례로 시도해 상자에 맞는 첫 크기를 돌려준다."""
    fit = None
    for s in sizes:
        m = measure_at(s)
        wrap = wrap_balanced if balanced else wrap_greedy
        lines = wrap(tokens, max_w_pt, m)
        fit = Fit(s, lines, s * line_ratio)
        if fit.height_pt <= max_h_pt and (max_lines is None or len(lines) <= max_lines):
            return fit
    return fit  # 가장 작은 크기로도 넘치면 그대로 돌려주고 검수 단계에서 잡는다
