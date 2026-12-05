"""구절 나누기·묶기 알고리즘 (§4.2, §4.3).

글자 수는 '공백을 뺀 글자 수'로 센다. 개역 계열 한 절은 공백 포함 60자 안팎이고,
공백을 빼면 45~55자쯤이라 "120자 = 보통 2~3절" 기준과 맞는다.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

from .bible import Verse


def nchars(text: str) -> int:
    return len(re.sub(r"\s+", "", text))


# ─── §4.2 긴 본문 나누기 ───────────────────────────────────────────────────────

@dataclass
class Piece:
    """슬라이드에 올라갈 구절 조각. 긴 절은 여러 조각으로 나뉜다."""
    verse: int
    text: str
    show_number: bool = True     # 절 번호 표시 (긴 절의 두 번째 조각부터는 False)
    continued: bool = False      # 앞 슬라이드에서 이어짐


@dataclass
class Page:
    pieces: list[Piece]
    index: int = 0
    total: int = 0

    @property
    def verses(self) -> list[int]:
        return sorted({p.verse for p in self.pieces})

    @property
    def chars(self) -> int:
        return sum(nchars(p.text) for p in self.pieces)

    @property
    def continues(self) -> bool:
        """이 페이지의 마지막 조각이 다음 페이지로 이어지는가."""
        return getattr(self, "_continues", False)


# 문장이 끝나는 어미(개역 문체). 여기서 끊으면 의미 단락이 자연스럽다.
_SENT_END = re.compile(r"(니라|이라|하라|도다|노라|리라|느니라|었다|였다|이다|하다|라 하시니라|시니라|더라|로다|이니라|소서|아멘)[.!?]?[\"'’”」)]*$")
_CONNECTIVE_END = re.compile(r"(요|며|고|니|되|나|사|여|매|면|와|과|하고|하며|하니|하여|하사|으나|으니|으며|는데)[,]?$")


def boundary_penalty(text: str) -> float:
    t = text.strip()
    if re.search(r"[.!?][\"'’”」)]*$", t) or _SENT_END.search(t):
        return 0.0
    if t.endswith((",", ";", ":")):
        return 25.0
    if _CONNECTIVE_END.search(t):
        return 45.0
    return 20.0


def split_long_verse(v: Verse, max_chars: int = 120) -> list[Piece]:
    """한 절이 너무 길면 쉼표·연결어미 위치에서 나눈다."""
    words = v.text.split()
    total = nchars(v.text)
    parts_n = -(-total // max_chars)
    if parts_n <= 1:
        return [Piece(v.verse, v.text)]
    # 후보 분할점: 쉼표나 연결어미로 끝나는 어절 뒤
    cands = []
    run = 0
    for i, w in enumerate(words[:-1]):
        run += nchars(w)
        score = 0 if w.endswith(",") else (10 if _CONNECTIVE_END.search(w) else 40)
        cands.append((i + 1, run, score))
    pieces, start, consumed = [], 0, 0
    for k in range(1, parts_n):
        ideal = total * k / parts_n
        best = min(
            (c for c in cands if c[0] > start),
            key=lambda c: c[2] + abs(c[1] - ideal) * 0.8,
            default=None,
        )
        if best is None:
            break
        end = best[0]
        pieces.append(" ".join(words[start:end]))
        start = end
    pieces.append(" ".join(words[start:]))
    return [Piece(v.verse, t, show_number=(i == 0), continued=(i > 0)) for i, t in enumerate(pieces)]


def split_passage(verses: list[Verse], max_chars: int = 120, long_verse: int = 150, max_verses: int = 3,
                  fits=None) -> list[Page]:
    """설교 본문을 절 경계에서 슬라이드 단위로 나눈다.

    동적계획법으로 '슬라이드 수 + 의미 단락이 아닌 곳에서 끊는 벌점 + 길이 불균형'을 최소화한다.
    fits(pieces) → bool 을 주면 실제 글꼴로 재서 화면에 들어가는 묶음만 허용한다(글자 수 기준보다 우선).
    """
    # 1) 긴 절은 미리 조각낸다
    units: list[list[Piece]] = []
    for v in verses:
        if nchars(v.text) > long_verse:
            for p in split_long_verse(v, max_chars):
                units.append([p])
        else:
            units.append([Piece(v.verse, v.text)])
    lens = [sum(nchars(p.text) for p in u) for u in units]
    n = len(units)
    if n == 0:
        return []
    total = sum(lens)
    k_min = max(1, -(-total // max_chars))
    ideal = total / k_min

    INF = float("inf")
    best = [INF] * (n + 1)
    prev = [-1] * (n + 1)
    best[0] = 0.0
    for j in range(1, n + 1):
        for i in range(j - 1, -1, -1):
            chunk_len = sum(lens[i:j])
            nverses = len({p.verse for u in units[i:j] for p in u})
            if j - i > 1 and (chunk_len > max_chars or nverses > max_verses):
                break
            if j - i > 1 and fits is not None and not fits([p for u in units[i:j] for p in u]):
                break
            last_text = units[j - 1][-1].text
            pen = 0.0 if j == n else boundary_penalty(last_text)
            if units[j - 1][-1].verse == (units[j][0].verse if j < n else None):
                pen += 15  # 한 절이 슬라이드를 넘어감(조각난 긴 절) — 불가피할 때만
            cost = best[i] + 100 + pen + 0.01 * (chunk_len - ideal) ** 2
            if cost < best[j]:
                best[j], prev[j] = cost, i
    cuts = []
    j = n
    while j > 0:
        cuts.append((prev[j], j))
        j = prev[j]
    cuts.reverse()
    pages = []
    for i, j in cuts:
        pieces = [p for u in units[i:j] for p in u]
        pages.append(Page(pieces))
    for idx, pg in enumerate(pages):
        pg.index, pg.total = idx + 1, len(pages)
        nxt = pages[idx + 1] if idx + 1 < len(pages) else None
        pg._continues = bool(nxt and nxt.pieces[0].continued)
    return pages


# ─── §4.3 관련 구절 묶기 ──────────────────────────────────────────────────────

@dataclass
class Passage:
    """관련 구절 하나(한 장절 표기, 여러 절일 수 있음)."""
    label: str
    text: str
    verses: list[Verse] = field(default_factory=list)

    @property
    def chars(self) -> int:
        return nchars(self.text)


def group_capacity(lengths: list[int]) -> int:
    m = max(lengths)
    if m <= 60:
        return 3
    if m <= 120:
        return 2
    return 1


def group_related(passages: list[Passage], total_max: int = 180, fits=None) -> list[list[Passage]]:
    """순서를 지키며 §4.3 기준(60자 이하 3개 / 61~120자 2개 / 120자 초과 단독 / 합계 180자)으로 묶는다.

    fits(group) → bool 을 주면 실제로 화면에 들어가는지도 함께 확인한다.
    """
    groups: list[list[Passage]] = []
    cur: list[Passage] = []
    for p in passages:
        trial = cur + [p]
        lens = [x.chars for x in trial]
        if cur and (len(trial) > group_capacity(lens) or sum(lens) > total_max
                    or (fits is not None and not fits(trial))):
            groups.append(cur)
            cur = [p]
        else:
            cur = trial
    if cur:
        groups.append(cur)
    return groups
