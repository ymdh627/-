"""자동 검사 — python -m pytest -q"""
import shutil
import sys
from pathlib import Path

import pytest
import yaml
from pptx import Presentation
from pptx.oxml.ns import qn

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
import make_slides as ms  # noqa: E402

SAMPLE = ROOT / "songs" / "예시_테스트.yaml"


def write_song(tmp_path, slides, **extra):
    data = {"title": "테스트곡", "original_language": "ko", "slides": slides} | extra
    p = tmp_path / "song.yaml"
    p.write_text(yaml.safe_dump(data, allow_unicode=True), encoding="utf-8")
    return p


ONE = {"en": "Holy is the Lord", "ko": "거룩하신 주님", "zh": "圣哉我主"}


# ── 입력 해석 ──────────────────────────────────────────

def test_parse_blank_line_is_slide_and_language_detect():
    d = ms.parse_raw_input("제목: 시험\n[가사]\nHello Lord\n안녕 주님\n你好主\n\nSecond\n둘째\n第二\n")
    assert d["title"] == "시험"
    assert len(d["slides"]) == 2
    assert d["slides"][0] == {"en": "Hello Lord", "ko": "안녕 주님", "zh": "你好主", "repeat_of": None}


def test_parse_repeat_markers_expand():
    d = ms.parse_raw_input("제목: 시험\nA\n가\n(후렴 x3)\n\nB\n나\n\n[반복]\n")
    reps = [s.get("repeat_of") for s in d["slides"]]
    assert reps == [None, 1, 1, None, 4]


def test_missing_language_left_as_todo():
    d = ms.parse_raw_input("제목: 시험\n주님만 사랑해\n")
    assert "TODO" in ms.dump_song_yaml(d)


# ── 렌더링 + §8.1 자동 검사 ──────────────────────────────

def test_sample_song_passes_all_checks(tmp_path):
    rep = ms.run(SAMPLE, tmp_path, preview=False)
    assert rep.ok, rep.failures
    prs = Presentation(str(rep.pptx))
    assert len(prs.slides) == 4  # 3단락 + 후렴 반복 1


def test_every_slide_has_three_lines_above_limit_and_black(tmp_path):
    rep = ms.run(SAMPLE, tmp_path, preview=False)
    prs = Presentation(str(rep.pptx))
    half = prs.slide_height * ms.load_yaml(ROOT / "layout.yaml")["no_text_below_ratio"]
    for slide in prs.slides:
        names = {sh.name: sh for sh in slide.shapes}
        for n in ("LYRIC_EN", "LYRIC_KO", "LYRIC_ZH"):
            assert names[n].text_frame.text.strip()
        for sh in slide.shapes:
            assert sh.top + sh.height <= half + 5000
        assert str(slide.background.fill.fore_color.rgb) == "000000"


def test_chinese_runs_use_noto_sans_sc_and_zh_cn(tmp_path):
    rep = ms.run(SAMPLE, tmp_path, preview=False)
    prs = Presentation(str(rep.pptx))
    for slide in prs.slides:
        zh = next(sh for sh in slide.shapes if sh.name == "LYRIC_ZH")
        ko = next(sh for sh in slide.shapes if sh.name == "LYRIC_KO")
        for p in zh.text_frame.paragraphs:
            rPr = p.runs[0]._r.find(qn("a:rPr"))
            assert rPr.get("lang") == "zh-CN"
            assert rPr.find(qn("a:latin")).get("typeface") == "Noto Sans SC"
            assert rPr.find(qn("a:ea")).get("typeface") == "Noto Sans SC"
        rPr = ko.text_frame.paragraphs[0].runs[0]._r.find(qn("a:rPr"))
        assert rPr.get("lang") == "ko-KR" and rPr.get("b") == "1"


def test_single_line_slide_uses_spec_coordinates(tmp_path):
    rep = ms.run(write_song(tmp_path, [ONE]), tmp_path / "out", preview=False)
    assert rep.ok, rep.failures
    s = Presentation(str(rep.pptx)).slides[0]
    pos = {sh.name: (round(sh.left / 914400, 2), round(sh.top / 914400, 2), round(sh.height / 914400, 2))
           for sh in s.shapes}
    assert pos["LYRIC_EN"] == (0.67, 0.60, 0.85)
    assert pos["LYRIC_KO"] == (0.67, 1.50, 1.25)
    assert pos["LYRIC_ZH"] == (0.67, 2.85, 0.85)


def test_repeat_copies_text_exactly_and_notes(tmp_path):
    rep = ms.run(write_song(tmp_path, [ONE, {"repeat_of": 1}]), tmp_path / "out", preview=False)
    assert rep.ok, rep.failures
    prs = Presentation(str(rep.pptx))
    t = [[sh.text_frame.text for sh in s.shapes] for s in prs.slides]
    assert t[0] == t[1]
    assert "(후렴 반복)" in prs.slides[1].notes_slide.notes_text_frame.text
    assert "슬라이드 2 (후렴 반복)" in rep.manuscript.read_text(encoding="utf-8")


def test_repeat_with_different_text_is_rejected(tmp_path):
    bad = {"repeat_of": 1, "en": "Holy is the Lord!", "ko": ONE["ko"], "zh": ONE["zh"]}
    with pytest.raises(ms.InputError):
        ms.run(write_song(tmp_path, [ONE, bad]), tmp_path / "out", preview=False)


def test_missing_language_fails(tmp_path):
    rep = ms.run(write_song(tmp_path, [{"en": "Only English", "ko": "한글만", "zh": ""}]), tmp_path / "o", preview=False)
    assert any("중국어 줄이 비어" in f for f in rep.failures)


def test_mixed_divine_names_fail(tmp_path):
    s = {"en": "God is good", "ko": "하나님은 선하시다", "zh": "上帝是美善的"}
    rep = ms.run(write_song(tmp_path, [ONE | {"zh": "神是美善的"}, s]), tmp_path / "o", preview=False)
    assert any("신명 표기" in f for f in rep.failures)


def test_traditional_chinese_flagged(tmp_path):
    rep = ms.run(write_song(tmp_path, [ONE | {"zh": "我們愛祢"}]), tmp_path / "o", preview=False)
    assert any("번체자" in f for f in rep.failures)


def test_dense_slide_shrinks_but_not_below_minimum(tmp_path):
    dense = {"en": "We lift Your name on high\nForever we will sing Your praise",
             "ko": "주의 이름 높이며\n영원히 찬양하리",
             "zh": "我们高举祢的名\n永远赞美祢"}
    rep = ms.run(write_song(tmp_path, [dense]), tmp_path / "o", preview=False)
    assert rep.ok, rep.failures
    s = Presentation(str(rep.pptx)).slides[0]
    for sh in s.shapes:
        sz = int(sh.text_frame.paragraphs[0].runs[0]._r.find(qn("a:rPr")).get("sz")) / 100
        assert sz >= (30 if sh.name == "LYRIC_KO" else 22)


def test_join_lines_balances_into_two():
    assert ms.join_lines("가나다\n라마\n바사아자\n차", 2) == "가나다 라마\n바사아자 차"
    assert ms.join_lines("one\ntwo", 2) == "one\ntwo"


def test_wrap_breaks_near_middle_not_leaving_one_word():
    words = "모든 싸움 이기고 근심 걱정 벗은후 올라가 올라가 독수리 같이"
    out = ms.wrap_line(words, "ko", 600, lambda t: len(t) * 25)
    assert len(out) == 2 and len(out[1].split()) > 1
    assert abs(len(out[0]) - len(out[1])) <= 6


def test_paren_before_korean_counts_extra_space():
    m = ms.Measurer()
    a = m.width_pt("거룩하신 (거룩하신)", "Noto Sans KR", True, 35)
    b = m.width_pt("거룩하신 거룩하신", "Noto Sans KR", True, 35)
    assert a - b > 0.7 * 35


def test_four_short_lines_become_two_long_lines(tmp_path):
    four = {"en": "Holy\nHoly\nHoly is\nthe Lord", "ko": "거룩\n거룩\n거룩하신\n주님", "zh": "圣哉\n圣哉\n圣哉\n我主"}
    rep = ms.run(write_song(tmp_path, [four]), tmp_path / "o", preview=False)
    assert rep.ok, rep.failures
    ko = next(sh for sh in Presentation(str(rep.pptx)).slides[0].shapes if sh.name == "LYRIC_KO")
    assert ko.text_frame.text == "거룩 거룩\n거룩하신 주님"


def test_too_long_paragraph_is_reported_not_split(tmp_path):
    long_ko = "주님의 크신 사랑 안에서 우리는 날마다 새로운 노래로 주를 찬양하며 살아가리라 " * 3
    huge = {"en": "line one", "ko": long_ko.strip() + "\n" + long_ko.strip(), "zh": "一"}
    rep = ms.run(write_song(tmp_path, [huge]), tmp_path / "o", preview=False)
    assert not rep.ok
    assert any("슬라이드 1" in f and "단락을 나눌지" in f for f in rep.failures)
    assert len(Presentation(str(rep.pptx)).slides) == 1


def test_ccli_goes_top_right_of_last_slide(tmp_path):
    settings = ms.load_yaml(ROOT / "settings.yaml")
    settings["ccli"] = {"enabled": True, "license_number": "1234567"}
    sp = tmp_path / "settings.yaml"
    sp.write_text(yaml.safe_dump(settings, allow_unicode=True), encoding="utf-8")
    song = write_song(tmp_path, [ONE, ONE | {"en": "Holy Lord"}],
                      credits={"authors": "작곡가", "copyright": "2026 Test", "ccli_song_number": 111})
    rep = ms.run(song, tmp_path / "o", preview=False, settings_path=sp)
    assert rep.ok, rep.failures
    prs = Presentation(str(rep.pptx))
    assert not any(sh.name == "EXTRA_CCLI" for sh in prs.slides[0].shapes)
    ccli = next(sh for sh in prs.slides[-1].shapes if sh.name == "EXTRA_CCLI")
    assert ccli.top < 914400 * 0.5 and ccli.left > prs.slide_width / 2
    assert "1234567" in ccli.text_frame.text


def test_block_center_ratio_moves_block(tmp_path):
    layout = ms.load_yaml(ROOT / "layout.yaml")
    layout["block_center_ratio"] = 0.25
    lp = tmp_path / "layout.yaml"
    lp.write_text(yaml.safe_dump(layout, allow_unicode=True), encoding="utf-8")
    rep = ms.run(write_song(tmp_path, [ONE]), tmp_path / "o", preview=False, layout_path=lp)
    ko = next(sh for sh in Presentation(str(rep.pptx)).slides[0].shapes if sh.name == "LYRIC_KO")
    assert abs(ko.top / 914400 - (1.50 - 0.375)) < 0.01


# ── 미리보기(§8.2) — LibreOffice가 있을 때만 ────────────────

@pytest.mark.skipif(not ms.find_soffice(), reason="LibreOffice 없음")
def test_preview_png_has_no_ink_in_blocked_zone(tmp_path):
    pytest.importorskip("pymupdf")
    rep = ms.run(SAMPLE, tmp_path, preview=True)
    assert rep.ok, rep.failures
    assert len(rep.previews) == 4
    assert all(p.exists() for p in rep.previews)


def test_shared_simplified_traditional_chars_not_flagged(tmp_path):
    rep = ms.run(write_song(tmp_path, [ONE | {"zh": "连我的软弱也成为夸口"}]), tmp_path / "o", preview=False)
    assert not any("번체자" in f for f in rep.failures), rep.failures
