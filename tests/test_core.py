"""핵심 알고리즘 검사: 장절 해석, 구절 나누기·묶기, 음역, 애니메이션 XML. 네트워크 없이 돈다."""
from pptx import Presentation

from src import animation as anim
from src.bible import Verse, parse_ref
from src.keywords import scan_myths, translit_greek
from src.verses import Passage, boundary_penalty, group_related, nchars, split_passage


def V(n, text):
    return Verse(43, 3, n, text, "test", "test")


# ─── 장절 ─────────────────────────────────────────────────────────────────────

def test_parse_ref_forms():
    assert parse_ref("요한복음 3:16-21").verses == (16, 17, 18, 19, 20, 21)
    assert parse_ref("요 3:16").book == 43
    assert parse_ref("요일 4:9,10").verses == (9, 10)
    assert parse_ref("요한일서 4:9").book == 62
    assert parse_ref("롬 5:8").label() == "로마서 5:8"
    assert parse_ref("요한복음 3장 16절").verses == (16,)
    assert parse_ref("요한복음 3:16-18").label(short=True) == "요 3:16-18"


# ─── §4.2 나누기 ──────────────────────────────────────────────────────────────

def test_split_respects_max_chars_and_verse_boundaries():
    verses = [V(i, "가나다라마바사 " * 6 + "하심이니라") for i in range(1, 8)]  # 절당 47자
    pages = split_passage(verses, max_chars=120)
    assert sum(len(p.verses) for p in pages) == 7
    for p in pages:
        assert p.chars <= 120 or len(p.verses) == 1
        assert 1 <= len(p.verses) <= 3
    assert [p.index for p in pages] == list(range(1, len(pages) + 1))


def test_split_prefers_sentence_end():
    # 슬라이드 수가 같으면, 연결어미('~요')로 끝나는 2절 뒤가 아니라 문장이 끝나는 1절 뒤에서 끊는다
    verses = [V(1, "가" * 40 + "니라"), V(2, "나" * 40 + "것이요"), V(3, "다" * 40 + "하시니라")]
    pages = split_passage(verses, max_chars=90)
    assert [p.verses for p in pages] == [[1], [2, 3]]


def test_long_verse_is_split_with_continuation():
    long = " ".join(["말씀하시기를,"] + ["가나다라마바사아"] * 24 + ["하시니라"])
    pages = split_passage([V(1, long)], max_chars=120, long_verse=150)
    assert len(pages) >= 2
    assert pages[0].continues
    assert pages[1].pieces[0].continued and not pages[1].pieces[0].show_number


def test_split_uses_fit_callback():
    verses = [V(i, "가나다 " * 10) for i in range(1, 5)]
    pages = split_passage(verses, max_chars=500, fits=lambda pieces: len(pieces) <= 1)
    assert all(len(p.verses) == 1 for p in pages)


def test_boundary_penalty():
    assert boundary_penalty("하심이니라") == 0
    assert boundary_penalty("행위가 드러날까 함이요") > 0


# ─── §4.3 묶기 ────────────────────────────────────────────────────────────────

def P(n):
    return Passage(f"p{n}", "가" * n)


def test_group_capacity_rules():
    assert [len(g) for g in group_related([P(50), P(50), P(50), P(50)])] == [3, 1]
    assert [len(g) for g in group_related([P(50), P(90), P(50)])] == [2, 1]
    assert [len(g) for g in group_related([P(130), P(40)])] == [1, 1]
    # 합계 180자 제한
    assert [len(g) for g in group_related([P(100), P(100)])] == [1, 1]


def test_nchars_ignores_spaces():
    assert nchars("하나님이 세상을") == 7


# ─── 원어 ─────────────────────────────────────────────────────────────────────

def test_translit_sbl():
    assert translit_greek("μονογενής") == "monogenēs"
    assert translit_greek("ζωή αἰώνιος") == "zōē aiōnios"
    assert translit_greek("οὕτως") == "houtōs"
    assert translit_greek("κόσμος") == "kosmos"
    assert translit_greek("ἄγγελος") == "angelos"
    assert translit_greek("υἱός") == "huios"
    assert translit_greek("ῥῆμα") == "rhēma"


def test_myth_scan():
    text = "두나미스는 다이너마이트의 어원입니다. 복음은 다이너마이트 같은 능력입니다."
    assert scan_myths(text)
    assert not scan_myths("하나님의 능력(두나미스)은 부활의 능력이다.")


# ─── 애니메이션 XML ───────────────────────────────────────────────────────────

def _slide():
    prs = Presentation()
    s = prs.slides.add_slide(prs.slide_layouts[6])
    a = s.shapes.add_textbox(0, 0, 100, 100)
    b = s.shapes.add_textbox(0, 0, 100, 100)
    return prs, s, a, b


def test_transition_and_timing_order():
    prs, s, a, b = _slide()
    anim.set_fade_transition(s, 600)
    anim.set_click_sequence(s, anim.cumulative_steps([a.shape_id, b.shape_id], first_on_click=True))
    xml = s._element.xml
    assert 'p14:dur="600"' in xml and "<p:fade/>" in xml
    tags = [c.tag.split("}")[1] for c in s._element]
    assert tags.index("AlternateContent") < tags.index("timing")
    assert xml.count('presetClass="entr"') == 2
    assert xml.count('presetClass="emph"') == 1
    assert xml.count('delay="indefinite"') == 2  # 클릭 두 번
    assert 'filter="fade"' in xml and "style.opacity" in xml


def test_first_item_without_click():
    prs, s, a, b = _slide()
    steps = anim.cumulative_steps([a.shape_id, b.shape_id], first_on_click=False)
    assert len(steps) == 1 and steps[0].appear == [b.shape_id] and steps[0].dim == [a.shape_id]


def test_roundtrip_save(tmp_path):
    prs, s, a, b = _slide()
    anim.set_fade_transition(s, 600)
    anim.set_click_sequence(s, [anim.Step(appear=[a.shape_id]), anim.Step(appear=[b.shape_id], dim=[a.shape_id])])
    p = tmp_path / "t.pptx"
    prs.save(p)
    again = Presentation(p)
    assert "p:timing" in again.slides[0]._element.xml
