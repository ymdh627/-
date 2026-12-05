"""키워드와 원어 검증 (§5).

헬라어는 SBLGNT 형태 분석 자료(MorphGNT)로, 히브리어는 OSHB(Open Scriptures Hebrew Bible, WLC)로 검증한다.
키워드에 적은 원형(lemma)이나 형태(form)가 해당 절에 실제로 있는지 확인하고, 없으면 오류로 보고한다.
음역은 SBL 학술 표기법으로 자동 생성한다(헬라어). 히브리어 음역은 사람이 적은 값을 쓴다.
"""
from __future__ import annotations

import re
import time
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

import requests

from .bible import Ref

ROOT = Path(__file__).resolve().parent.parent
CACHE = ROOT / ".cache" / "original"

MORPHGNT_FILES = {
    40: "61-Mt", 41: "62-Mk", 42: "63-Lk", 43: "64-Jn", 44: "65-Ac", 45: "66-Ro", 46: "67-1Co", 47: "68-2Co",
    48: "69-Ga", 49: "70-Eph", 50: "71-Php", 51: "72-Col", 52: "73-1Th", 53: "74-2Th", 54: "75-1Ti", 55: "76-2Ti",
    56: "77-Tit", 57: "78-Phm", 58: "79-Heb", 59: "80-Jas", 60: "81-1Pe", 61: "82-2Pe", 62: "83-1Jn", 63: "84-2Jn",
    64: "85-3Jn", 65: "86-Jud", 66: "87-Re",
}
MORPHGNT_URL = "https://raw.githubusercontent.com/morphgnt/sblgnt/master/{f}-morphgnt.txt"

OSHB_BOOKS = ["Gen", "Exod", "Lev", "Num", "Deut", "Josh", "Judg", "Ruth", "1Sam", "2Sam", "1Kgs", "2Kgs", "1Chr",
              "2Chr", "Ezra", "Neh", "Esth", "Job", "Ps", "Prov", "Eccl", "Song", "Isa", "Jer", "Lam", "Ezek", "Dan",
              "Hos", "Joel", "Amos", "Obad", "Jonah", "Mic", "Nah", "Hab", "Zeph", "Hag", "Zech", "Mal"]
OSHB_URL = "https://raw.githubusercontent.com/openscriptures/morphhb/master/wlc/{b}.xml"


def _download(url: str, dest: Path) -> Path:
    if dest.exists():
        return dest
    dest.parent.mkdir(parents=True, exist_ok=True)
    for attempt in range(4):
        try:
            r = requests.get(url, timeout=60, headers={"User-Agent": "sermon-ppt/0.1"})
            r.raise_for_status()
            dest.write_bytes(r.content)
            return dest
        except requests.RequestException:
            time.sleep(2 ** attempt)
    raise RuntimeError(f"원어 자료를 내려받지 못함: {url}")


def strip_accents(s: str) -> str:
    return "".join(c for c in unicodedata.normalize("NFD", s) if unicodedata.category(c) != "Mn")


def norm_greek(s: str) -> str:
    s = re.sub(r"[⸀⸁⸂⸃⸄⸅.,;·’'\[\]()]", "", s)
    s = s.replace("ς", "σ")
    return strip_accents(s).lower()


@dataclass
class GreekToken:
    text: str
    word: str
    normalized: str
    lemma: str
    pos: str
    parse: str


def greek_verse(ref: Ref, verse: int) -> list[GreekToken]:
    f = MORPHGNT_FILES.get(ref.book)
    if not f:
        raise ValueError("헬라어 검증은 신약(마태복음~요한계시록)만 가능")
    path = _download(MORPHGNT_URL.format(f=f), CACHE / f"{f}-morphgnt.txt")
    bcv = f"{ref.book - 39:02d}{ref.chapter:02d}{verse:02d}"
    out = []
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith(bcv):
            _, pos, parse, text, word, normalized, lemma = line.split(" ")
            out.append(GreekToken(text, word, normalized, lemma, pos, parse))
    return out


# ─── SBL 음역 ────────────────────────────────────────────────────────────────

_GR = {
    "α": "a", "β": "b", "γ": "g", "δ": "d", "ε": "e", "ζ": "z", "η": "ē", "θ": "th", "ι": "i", "κ": "k",
    "λ": "l", "μ": "m", "ν": "n", "ξ": "x", "ο": "o", "π": "p", "ρ": "r", "σ": "s", "ς": "s", "τ": "t",
    "υ": "y", "φ": "ph", "χ": "ch", "ψ": "ps", "ω": "ō",
}
_IOTA_SUB = {"α": "ą", "η": "ę", "ω": "ǫ"}


def translit_greek(word: str) -> str:
    """SBL Handbook of Style 학술 음역. 예: μονογενής → monogenēs, ζωὴ αἰώνιος → zōē aiōnios"""
    out_words = []
    for w in word.split():
        decomp = unicodedata.normalize("NFD", w)
        # (기본 글자, 거친숨표 여부, 이오타 하기 여부)
        chars: list[list] = []
        for c in decomp:
            if unicodedata.category(c) == "Mn":
                if not chars:
                    continue
                if c == "̔":       # 거친 숨표
                    chars[-1][1] = True
                elif c == "ͅ":     # 이오타 하기
                    chars[-1][2] = True
                elif c == "̈":     # 분음 부호 → 이중모음 아님
                    chars[-1][3] = True
                continue
            chars.append([c, False, False, False])
        res = []
        rough_pending = False
        i = 0
        lower = [ch[0].lower() for ch in chars]
        while i < len(chars):
            c, rough, isub, diaer = chars[i]
            lc = c.lower()
            cap = c != lc
            if lc not in _GR:
                res.append(c)
                i += 1
                continue
            nxt = lower[i + 1] if i + 1 < len(chars) else ""
            # 이중모음의 υ → u; 거친 숨표는 이중모음 두 번째 글자에 붙는다
            if lc == "υ" and nxt == "ι" and not chars[i + 1][3]:
                piece = "ui"
                rough = rough or chars[i + 1][1]
                i += 2
            elif lc in "αεηο" and nxt == "υ" and not chars[i + 1][3]:
                piece = _GR[lc] + "u"
                rough = rough or chars[i + 1][1]
                i += 2
            elif lc in "αεο" and nxt == "ι" and not chars[i + 1][3]:
                piece = _GR[lc] + "i"
                rough = rough or chars[i + 1][1]
                i += 2
            elif lc == "γ" and nxt in "γκξχ":
                piece = "n"
                i += 1
            elif lc == "ρ" and rough:
                piece = "rh"
                rough = False
                i += 1
            else:
                piece = _IOTA_SUB[lc] if (isub and lc in _IOTA_SUB) else _GR[lc]
                i += 1
            if rough:
                piece = "h" + piece
            if cap:
                piece = piece[0].upper() + piece[1:]
            res.append(piece)
        out_words.append("".join(res))
    return " ".join(out_words)


# ─── 키워드 검증 ──────────────────────────────────────────────────────────────

@dataclass
class Keyword:
    word: str                      # 한글 키워드 (대형)
    english: str = ""              # NASB 표기
    lang: str = "greek"            # greek | hebrew | none
    lemma: str = ""                # 사전형 (원형)
    form: str = ""                 # 본문에 실제 나온 형태 (선택)
    translit: str = ""             # 비우면 자동(헬라어)
    meaning: str = ""              # 뜻 한 줄
    ref: str = ""                  # 장절 (예: 요 3:16)
    note: str = ""                 # 설교자용 메모(노트에 들어감)
    verified: bool = False
    problems: list[str] = field(default_factory=list)


def verify_greek(kw: Keyword, ref: Ref) -> Keyword:
    lemmas = [l.strip() for l in re.split(r"\s*[…·]\s*|\s+", kw.lemma) if l.strip() and l.strip() != "…"]
    found_all = True
    tokens = []
    for v in ref.verses:
        tokens.extend(greek_verse(ref, v))
    if not tokens:
        kw.problems.append(f"{ref.label()}: 원어 자료에서 절을 찾지 못함")
        kw.verified = False
        return kw
    tok_lemmas = {norm_greek(t.lemma): t for t in tokens}
    for l in lemmas:
        if norm_greek(l) not in tok_lemmas:
            found_all = False
            kw.problems.append(f"원형 '{l}'이(가) SBLGNT {ref.label()}에 없음 "
                               f"(본문 원형: {', '.join(dict.fromkeys(t.lemma for t in tokens))})")
        elif l != tok_lemmas[norm_greek(l)].lemma:
            kw.problems.append(f"원형 '{l}'의 강세 표기가 자료('{tok_lemmas[norm_greek(l)].lemma}')와 다름")
    if kw.form:
        forms = {norm_greek(t.normalized) for t in tokens}
        for f in kw.form.split():
            if f in ("…", "..."):
                continue
            if norm_greek(f) not in forms:
                found_all = False
                kw.problems.append(f"형태 '{f}'이(가) 본문에 없음")
    if not kw.translit:
        kw.translit = translit_greek(kw.lemma.replace("…", " ").strip())
    kw.verified = found_all
    return kw


_HEB_MARKS = re.compile(r"[֑-ֽ֯׀׃׆/]")  # 강세 부호·문장부호·형태소 구분선


def hebrew_verse_words(ref: Ref, verse: int) -> list[tuple[str, str]]:
    """(단어, lemma) 목록. OSHB XML에서 읽는다."""
    from lxml import etree

    b = OSHB_BOOKS[ref.book - 1]
    path = _download(OSHB_URL.format(b=b), CACHE / f"{b}.xml")
    tree = etree.parse(str(path))
    ns = {"o": "http://www.bibletechnologies.net/2003/OSIS/namespace"}
    osis = f"{b}.{ref.chapter}.{verse}"
    out = []
    for vs in tree.iterfind(f".//o:verse[@osisID='{osis}']", ns):
        for w in vs.iterfind(".//o:w", ns):
            out.append(("".join(w.itertext()), w.get("lemma", "")))
    return out


def verify_hebrew(kw: Keyword, ref: Ref) -> Keyword:
    words = []
    for v in ref.verses:
        words.extend(hebrew_verse_words(ref, v))
    if not words:
        kw.problems.append(f"{ref.label()}: OSHB에서 절을 찾지 못함")
        return kw
    plain = lambda s: _HEB_MARKS.sub("", unicodedata.normalize("NFC", s))
    target = plain(kw.form or kw.lemma)
    ok = any(target and target in plain(w) for w, _ in words)
    if not ok:
        kw.problems.append(f"'{kw.form or kw.lemma}'이(가) OSHB {ref.label()} 본문에 없음")
    if not kw.translit:
        kw.problems.append("히브리어 음역(translit)을 직접 적어 주세요")
    kw.verified = ok
    return kw


def verify(kw: Keyword, ref_str: str) -> Keyword:
    from .bible import parse_ref

    if kw.lang in ("", "none"):
        kw.verified = True
        return kw
    ref = parse_ref(ref_str)
    try:
        if kw.lang == "greek":
            return verify_greek(kw, ref)
        if kw.lang == "hebrew":
            return verify_hebrew(kw, ref)
    except Exception as e:  # 네트워크 등
        kw.problems.append(f"검증 실패: {e}")
    return kw


# 원고에서 자주 보이는 '사실과 다른 원어 설명' (§5.4). 원고에서 발견하면 고치지 말고 보고한다.
KNOWN_MYTHS = [
    (r"두나미스|뒤나미스|δύναμις|dynamis", r"다이너마이트|dynamite",
     "δύναμις를 '다이너마이트'로 설명: 다이너마이트(1867)는 이 단어에서 이름을 땄을 뿐, 거꾸로 뜻을 설명하지 않는다 (시대착오)."),
    (r"아가페|agape|ἀγάπη", r"하나님만의 사랑|신적인 사랑만|오직 하나님의 사랑을 뜻",
     "ἀγάπη가 언제나 '신적 사랑'만 뜻한다는 설명: 요 3:19(어둠을 사랑함), 딤후 4:10(세상을 사랑함)에도 같은 어근(ἀγαπάω)이 쓰인다."),
    (r"용서|아페시스|ἄφεσις", r"보내 버리|멀리 보내",
     "어원(ἀπό+ἵημι)만으로 뜻을 정하는 어원 오류 가능성: 문맥 확인 필요."),
    (r"교회|에클레시아|ἐκκλησία", r"세상에서 불러냄|불러낸 자들",
     "ἐκκλησία를 '세상에서 불러낸 자들'로 풀이하는 어원 오류: 당대 용례는 '모임, 회중'."),
]


def scan_myths(manuscript: str) -> list[str]:
    hits = []
    for a, b, msg in KNOWN_MYTHS:
        for m in re.finditer(a, manuscript, flags=re.I):
            window = manuscript[max(0, m.start() - 200): m.end() + 200]
            if re.search(b, window, flags=re.I):
                hits.append(msg)
                break
    return hits
