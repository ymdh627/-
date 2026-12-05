# 설교 PPT 생성 도구

설교 원고를 넣으면 예배당 뒷자리까지 읽히는 설교 PPT(16:9)를 만든다.
딥 네이비 + 웜 아이보리 + 앤티크 골드, 여백 40% 이상, 슬라이드당 메시지 하나.

## 빠른 시작

```bash
pip install -r requirements.txt
python3 tools/fetch_fonts.py --install      # 글꼴 내려받기 + 설치 (미리보기용)
python3 -m src.build --deck samples/john3_16/deck.yaml --out output/sample
```

결과 (`output/…`):

| 파일 | 내용 |
|---|---|
| `{날짜}_{제목}.pptx` | 애니메이션·전환 포함 (PowerPoint용) |
| `{날짜}_{제목}_애니메이션없음.pptx` | 구절 묶음·질문·기도제목을 슬라이드로 나눈 버전 (Keynote·Google Slides·구형 프로그램용) |
| `{날짜}_{제목}.pdf` | 글꼴이 없는 PC용 |
| `preview/slide-NN.png`, `preview/contact.png` | 미리보기 |
| `preview/projector/…` | 프로젝터 밝기 +15%·검정 들뜸 시뮬레이션 |
| `report.md` | 슬라이드 목록, 확인 필요 항목, 본문·이미지 출처 |

## 작업 흐름 (새 설교)

1. 원고를 `input/`에 넣고 읽는다: `python3 -m src.ingest input/원고.docx`
   → `analysis/manuscript.txt`(문단 번호), `analysis/refs_found.txt`(원고 속 장절), 원어 설명 오류 의심 경고
2. `analysis/sermon_map.md` 작성 (`analysis/sermon_map.template.md`) → **승인**
3. `analysis/deck.yaml` 작성 (아래 형식), 본문 확보, 이미지 선택 → **승인**
4. `python3 -m src.build` → `output/report.md` 확인 → 수정 → 다시 빌드

## 성경 본문은 어디서 오나

기억으로 써 넣지 않는다. 다음 순서로 찾고, 없으면 "[본문 필요]" 슬라이드와 보고서 항목을 만든다.

1. `analysis/verses.json` 에 이미 있는 본문 (원고 인용문을 여기에 넣는다)
2. `input/bible/*.txt` — 사용자가 준 본문, 한 줄에 `요한복음 3:16 하나님이 …`
3. bolls.life 공개 API — **개역한글(퍼블릭 도메인), NASB1995 등**만. **개역개정은 온라인에서 가져오지 않는다.**

## deck.yaml 형식

```yaml
config: ../../sermon.config.yaml
slides:
  - layout: cover          # T1
    image:                 # 후보 목록 — 앞에서부터 받아지는 첫 이미지
      - commons: "File:…jpg"          # Wikimedia Commons
      - met: 382505                   # 메트로폴리탄 미술관 Open Access
      - file: assets/user/사진.jpg     # 사용자 사진 (최우선으로 두기)
    paras: [1]             # 발표자 노트 = analysis/manuscript.txt의 [1]번 문단 (여러 개 가능)
    notes: "덧붙일 메모"     # paras 뒤에 "— 메모"로 붙음 (paras 없이 쓰면 노트 전체)
  - layout: scripture      # T2 — 절 경계에서 자동 분할, 1 / 3 진행 표시
    ref: "요한복음 3:16-21"
  - layout: scripture      # T2 변형 — 키워드 시퀀스 앞, 구절 속 낱말을 금색으로
    ref: "요한복음 3:16"
    highlight: ["세상", "독생자"]
  - layout: related        # T3 — §4.3 기준으로 자동 묶음, 클릭마다 페이드 인, 앞 구절 50%
    refs: ["로마서 5:8", "요한일서 4:9", "요한일서 4:10"]
  - layout: keyword        # T4 — 원어를 SBLGNT/OSHB로 검증, 음역 자동(헬라어)
    word: 독생자
    english: His only begotten Son
    lang: greek            # greek | hebrew | none
    lemma: μονογενής
    form: μονογενῆ
    meaning: 하나뿐인, 유일한
    ref: 요 3:16
    verify_ref: 요한복음 3:16
  - layout: section        # T5  {number, title, ref}
  - layout: photo          # T6  {text, image, side: right|left}
  - layout: number         # T7  {number, unit, label, source}
  - layout: chart          # T8  {title, kind: bar|hbar|line|donut, categories, series, highlight, source}
  - layout: table          # T8  {title, rows (최대 4열×5행), highlight: [[행,열]]}
  - layout: timeline       # T9  {title, events: [{year, label, bible, year_label}], ad: true}
  - layout: map            # T10 {title, subtitle, bbox, places: [{name(OpenBible 영어 이름), label, main}], route}
  - layout: contrast       # T11 {title, a: {title, lines}, b: {…}, emphasis: a|b}
  - layout: map            #     장소 좌표를 직접 줄 때: places: [{label, lat, lon, main}]
  - layout: big_idea       # T12 {text}
  - layout: question       # T13 {text} 또는 {questions: [...]}
  - layout: prayer         # T14 {items, verbatim: true(첨부 문구 그대로)}
  - layout: quote          # 인용 {text, source} — 원고 속 핵심 문장, 칼뱅 같은 인용
  - layout: layers         # 층 도식 {title, items(아래→위), base_label} — 클릭마다 한 층씩 쌓임
  - layout: credits        # 출처 {bible_notices, hidden}
```

## 글꼴

PPTX에는 글꼴이 들어가지 않는다. 발표 PC에 설치하거나, 없으면 PDF로 발표한다.

| 용도 | 글꼴 (PPTX 속 이름) | 없을 때 |
|---|---|---|
| 성경 본문 | Noto Serif KR SemiBold | KoPub바탕 Medium / 바탕 |
| 키워드 | Noto Serif KR Black | KoPub바탕 Bold |
| 제목·대지 | Noto Serif KR (Bold) | KoPub바탕 |
| 설명·적용 | Pretendard Medium / SemiBold | 맑은 고딕 |
| 영어 | Cormorant Garamond Medium·SemiBold (Italic) | EB Garamond / Georgia |
| 헬라어 | Gentium Plus | SBL Greek |
| 히브리어 | Ezra SIL | SBL Hebrew |

`python3 tools/fetch_fonts.py` 가 `fonts/` 에 모두 받아 둔다(전부 SIL OFL). Windows에서는 파일을 오른쪽 클릭 → "모든 사용자용으로 설치".

## 애니메이션

python-pptx가 지원하지 않아 `src/animation.py`가 XML을 직접 넣는다.

- 전환: 모든 슬라이드 페이드 0.6초 (`p14:dur`, 구형 프로그램용 대체값 포함)
- 구절 묶음: 클릭 → 페이드 인 0.5초, 앞 구절은 투명도 강조 효과로 50%
- 기도제목·질문: 클릭마다 하나씩

LibreOffice에서 읽어 들여 전환·클릭 순서·시간이 그대로 들어오는 것을 확인했다.
PowerPoint·Keynote·Google Slides 실기 확인은 아직 하지 못했다 — Keynote·Google Slides는 `_애니메이션없음.pptx`를 쓰는 것이 안전하다.

## 폴더

```
src/theme.py        색·글꼴·크기
src/layouts/        T1~T14 레이아웃
src/animation.py    <p:transition>, <p:timing>
src/verses.py       본문 나누기(§4.2)·관련 구절 묶기(§4.3)
src/bible.py        장절 해석, 본문 저장소
src/keywords.py     원어 검증(MorphGNT·OSHB), SBL 음역, 원어 설명 오류 목록
src/images.py       이미지 수집(Wikimedia·Met)·가공, credits.json
src/visuals.py      지도
src/textfit.py      실제 글꼴로 재서 줄바꿈·크기 맞춤
src/qa.py           자동 검수 (24pt 미만, 화면 밖, 연속 레이아웃, 노트, 전환)
src/build.py        빌드
tests/              pytest
```
