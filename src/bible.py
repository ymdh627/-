"""성경 장절 해석과 구절 본문 저장소 (§4.1).

구절 본문은 다음 순서로 찾는다. 기억에 의존해 써 넣지 않는다.
  1. analysis/verses.json 에 이미 기록된 본문 (원고 인용문 포함)
  2. input/bible/*.txt  — 사용자가 준 성경 텍스트.  한 줄에 "요한복음 3:16 하나님이 …" 또는 "요 3:16 …"
  3. 온라인 공개 API (bolls.life) — 이용 조건이 허락하는 번역본만. 개역개정은 여기서 가져오지 않는다.
찾지 못한 구절은 missing 목록으로 돌려주고, 사용자에게 본문을 요청한다.
"""
from __future__ import annotations

import json
import re
import time
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import requests

# (번호, 한글 이름, 약어들, 영어 이름)
BOOKS = [
    (1, "창세기", ["창"], "Genesis"), (2, "출애굽기", ["출"], "Exodus"), (3, "레위기", ["레"], "Leviticus"),
    (4, "민수기", ["민"], "Numbers"), (5, "신명기", ["신"], "Deuteronomy"), (6, "여호수아", ["수"], "Joshua"),
    (7, "사사기", ["삿"], "Judges"), (8, "룻기", ["룻"], "Ruth"), (9, "사무엘상", ["삼상"], "1 Samuel"),
    (10, "사무엘하", ["삼하"], "2 Samuel"), (11, "열왕기상", ["왕상"], "1 Kings"), (12, "열왕기하", ["왕하"], "2 Kings"),
    (13, "역대상", ["대상"], "1 Chronicles"), (14, "역대하", ["대하"], "2 Chronicles"), (15, "에스라", ["스"], "Ezra"),
    (16, "느헤미야", ["느"], "Nehemiah"), (17, "에스더", ["에"], "Esther"), (18, "욥기", ["욥"], "Job"),
    (19, "시편", ["시"], "Psalms"), (20, "잠언", ["잠"], "Proverbs"), (21, "전도서", ["전"], "Ecclesiastes"),
    (22, "아가", ["아"], "Song of Songs"), (23, "이사야", ["사"], "Isaiah"), (24, "예레미야", ["렘"], "Jeremiah"),
    (25, "예레미야애가", ["애"], "Lamentations"), (26, "에스겔", ["겔"], "Ezekiel"), (27, "다니엘", ["단"], "Daniel"),
    (28, "호세아", ["호"], "Hosea"), (29, "요엘", ["욜"], "Joel"), (30, "아모스", ["암"], "Amos"),
    (31, "오바댜", ["옵"], "Obadiah"), (32, "요나", ["욘"], "Jonah"), (33, "미가", ["미"], "Micah"),
    (34, "나훔", ["나"], "Nahum"), (35, "하박국", ["합"], "Habakkuk"), (36, "스바냐", ["습"], "Zephaniah"),
    (37, "학개", ["학"], "Haggai"), (38, "스가랴", ["슥"], "Zechariah"), (39, "말라기", ["말"], "Malachi"),
    (40, "마태복음", ["마"], "Matthew"), (41, "마가복음", ["막"], "Mark"), (42, "누가복음", ["눅"], "Luke"),
    (43, "요한복음", ["요"], "John"), (44, "사도행전", ["행"], "Acts"), (45, "로마서", ["롬"], "Romans"),
    (46, "고린도전서", ["고전"], "1 Corinthians"), (47, "고린도후서", ["고후"], "2 Corinthians"),
    (48, "갈라디아서", ["갈"], "Galatians"), (49, "에베소서", ["엡"], "Ephesians"), (50, "빌립보서", ["빌"], "Philippians"),
    (51, "골로새서", ["골"], "Colossians"), (52, "데살로니가전서", ["살전"], "1 Thessalonians"),
    (53, "데살로니가후서", ["살후"], "2 Thessalonians"), (54, "디모데전서", ["딤전"], "1 Timothy"),
    (55, "디모데후서", ["딤후"], "2 Timothy"), (56, "디도서", ["딛"], "Titus"), (57, "빌레몬서", ["몬"], "Philemon"),
    (58, "히브리서", ["히"], "Hebrews"), (59, "야고보서", ["약"], "James"), (60, "베드로전서", ["벧전"], "1 Peter"),
    (61, "베드로후서", ["벧후"], "2 Peter"), (62, "요한일서", ["요일"], "1 John"), (63, "요한이서", ["요이"], "2 John"),
    (64, "요한삼서", ["요삼"], "3 John"), (65, "유다서", ["유"], "Jude"), (66, "요한계시록", ["계"], "Revelation"),
]

_NAME2NUM: dict[str, int] = {}
for _n, _name, _abbrs, _en in BOOKS:
    _NAME2NUM[_name] = _n
    for _a in _abbrs:
        _NAME2NUM[_a] = _n
    _NAME2NUM[_en.lower()] = _n
_NAME2NUM.update({"시편": 19, "시": 19, "아가서": 22, "요한1서": 62, "요한2서": 63, "요한3서": 64, "요1": 62})

BOOK_NAME = {n: name for n, name, _, _ in BOOKS}
BOOK_ABBR = {n: abbrs[0] for n, _, abbrs, _ in BOOKS}
BOOK_EN = {n: en for n, _, _, en in BOOKS}


@dataclass(frozen=True)
class Ref:
    book: int
    chapter: int
    verses: tuple[int, ...]     # 연속 또는 나열된 절

    @property
    def key(self) -> str:
        return f"{self.book}:{self.chapter}:" + ",".join(map(str, self.verses))

    def label(self, short: bool = False) -> str:
        name = BOOK_ABBR[self.book] if short else BOOK_NAME[self.book]
        return f"{name} {self.chapter}:{_fmt_verses(self.verses)}"

    def single(self, v: int) -> "Ref":
        return Ref(self.book, self.chapter, (v,))


def _fmt_verses(vs: tuple[int, ...]) -> str:
    """(16,17,18) → 16-18, (16,18) → 16, 18"""
    if not vs:
        return ""
    out, start, prev = [], vs[0], vs[0]
    for v in list(vs[1:]) + [None]:
        if v is not None and v == prev + 1:
            prev = v
            continue
        out.append(str(start) if start == prev else f"{start}-{prev}")
        if v is not None:
            start = prev = v
    return ", ".join(out)


_REF_RE = re.compile(r"^\s*(?P<book>[1-3]?\s?[가-힣A-Za-z]+(?:\s[A-Za-z]+)?)\s*(?P<ch>\d+)\s*(?:[:장]\s*(?P<vs>[\d\-–~,\s절]+))?\s*$")


def parse_ref(s: str) -> Ref:
    """'요한복음 3:16-21', '요 3:16', '롬 5:8', '요일 4:9,10', '요한복음 3장 16절' 등을 해석한다."""
    s = s.strip().replace("절", "")
    m = _REF_RE.match(s)
    if not m:
        raise ValueError(f"장절을 해석할 수 없음: {s!r}")
    book_s = m.group("book").strip()
    book = _NAME2NUM.get(book_s) or _NAME2NUM.get(book_s.lower()) or _NAME2NUM.get(book_s.replace(" ", ""))
    if not book:
        raise ValueError(f"알 수 없는 책 이름: {book_s!r}")
    ch = int(m.group("ch"))
    vs_s = (m.group("vs") or "").replace("–", "-").replace("~", "-").replace(" ", "")
    verses: list[int] = []
    for part in filter(None, vs_s.split(",")):
        if "-" in part:
            a, b = part.split("-", 1)
            verses.extend(range(int(a), int(b) + 1))
        else:
            verses.append(int(part))
    return Ref(book, ch, tuple(verses))


# ─── 구절 저장소 ──────────────────────────────────────────────────────────────

@dataclass
class Verse:
    book: int
    chapter: int
    verse: int
    text: str
    translation: str
    source: str
    english: str = ""
    english_translation: str = ""

    @property
    def label(self) -> str:
        return f"{BOOK_NAME[self.book]} {self.chapter}:{self.verse}"


BOLLS_CODES = {"개역한글": "KRV", "새번역": "RNKSV", "NASB1995": "NASB", "NASB": "NASB", "ESV": "ESV", "KJV": "KJV"}
# 온라인에서 가져와도 되는(또는 퍼블릭 도메인인) 번역본. 개역개정은 사용자 제공 본문만 쓴다.
ONLINE_OK = {"개역한글", "NASB1995", "NASB", "KJV"}


class VerseStore:
    def __init__(self, path: Path, user_dir: Path | None = None):
        self.path = path
        self.user_dir = user_dir
        self.data: dict[str, dict] = {}
        if path.exists():
            self.data = json.loads(path.read_text(encoding="utf-8"))
        self._user = self._load_user_texts() if user_dir else {}

    # 키: "43:3:16"
    @staticmethod
    def _k(book, ch, v) -> str:
        return f"{book}:{ch}:{v}"

    def _load_user_texts(self) -> dict[str, str]:
        out = {}
        if not self.user_dir or not self.user_dir.exists():
            return out
        line_re = re.compile(r"^\s*([1-3]?[가-힣A-Za-z]+)\s*(\d+):(\d+)\s+(.+?)\s*$")
        for f in sorted(self.user_dir.glob("*.txt")):
            for line in f.read_text(encoding="utf-8").splitlines():
                m = line_re.match(line)
                if not m:
                    continue
                b = _NAME2NUM.get(m.group(1))
                if b:
                    out[self._k(b, int(m.group(2)), int(m.group(3)))] = m.group(4)
        return out

    def put(self, v: Verse) -> None:
        self.data[self._k(v.book, v.chapter, v.verse)] = v.__dict__ | {"label": v.label}

    def get(self, book, ch, v) -> Verse | None:
        d = self.data.get(self._k(book, ch, v))
        if d:
            d = {k: d[k] for k in Verse.__dataclass_fields__ if k in d}
            return Verse(**d)
        return None

    def save(self) -> None:
        self.path.parent.mkdir(parents=True, exist_ok=True)
        ordered = dict(sorted(self.data.items(), key=lambda kv: tuple(int(x) for x in kv[0].split(":"))))
        self.path.write_text(json.dumps(ordered, ensure_ascii=False, indent=2), encoding="utf-8")

    def resolve(self, ref: Ref, translation: str, english_translation: str | None = None,
                allow_online: bool = True) -> tuple[list[Verse], list[str]]:
        """ref의 모든 절을 찾아 돌려준다. (찾은 절들, 못 찾은 장절 목록)"""
        found, missing = [], []
        need_online = []
        for v in ref.verses:
            cur = self.get(ref.book, ref.chapter, v)
            if cur and cur.translation == translation:
                found.append(cur)
                continue
            k = self._k(ref.book, ref.chapter, v)
            if k in self._user:
                cur = Verse(ref.book, ref.chapter, v, self._user[k], translation, "사용자 제공 (input/bible)")
                self.put(cur)
                found.append(cur)
                continue
            need_online.append(v)
        if need_online and allow_online and translation in ONLINE_OK:
            got = fetch_bolls(ref.book, ref.chapter, need_online, translation)
            for v in need_online:
                if v in got:
                    cur = Verse(ref.book, ref.chapter, v, got[v], translation, f"bolls.life ({BOLLS_CODES[translation]})")
                    self.put(cur)
                    found.append(cur)
                else:
                    missing.append(ref.single(v).label())
        else:
            missing.extend(ref.single(v).label() for v in need_online)
        # 영어 보조 번역
        if english_translation and allow_online and english_translation in ONLINE_OK:
            lack = [x.verse for x in found if not x.english]
            if lack:
                eng = fetch_bolls(ref.book, ref.chapter, lack, english_translation)
                for x in found:
                    if x.verse in eng:
                        x.english = eng[x.verse]
                        x.english_translation = english_translation
                        self.put(x)
        found.sort(key=lambda x: x.verse)
        return found, missing


_SESSION = requests.Session()
_SESSION.headers["User-Agent"] = "sermon-ppt/0.1 (church worship slides)"


def fetch_bolls(book: int, chapter: int, verses: list[int], translation: str) -> dict[int, str]:
    code = BOLLS_CODES[translation]
    url = f"https://bolls.life/get-text/{code}/{book}/{chapter}/"
    for attempt in range(4):
        try:
            r = _SESSION.get(url, timeout=30)
            if r.status_code == 429:
                time.sleep(int(r.headers.get("retry-after", 5)))
                continue
            r.raise_for_status()
            rows = r.json()
            want = set(verses)
            return {row["verse"]: _clean(row["text"]) for row in rows if row["verse"] in want}
        except requests.RequestException:
            time.sleep(2 ** attempt)
    return {}


def _clean(t: str) -> str:
    t = re.sub(r"<[^>]+>", "", t)          # 남은 태그
    t = re.sub(r"^\s*['‘’\"]+", "", t)      # NASB의 인용 시작 부호(문단 시작 표시)
    t = re.sub(r"['‘’]\s*$", "", t) if t.count("'") % 2 else t
    return re.sub(r"\s+", " ", t).strip()
