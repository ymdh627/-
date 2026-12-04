# 찬양 슬라이드 제작기 — 3개 국어 예배 자막 PPT

영어·한글·중국어(간체) 가사를 **화면 위쪽 70%에만** 배치한 예배용 .pptx를 만듭니다.
싱어가 일어서도 자막이 가려지지 않도록, 화면 아래 30%에는 글자를 두지 않습니다.

## 설치

```bash
pip install -r requirements.txt
```

미리보기 PNG를 만들려면 [LibreOffice](https://www.libreoffice.org/download/)가 필요합니다(없으면 미리보기만 건너뜀).

### 폰트 (예배용 PC에 꼭 설치)

| 용도 | 폰트 | 받는 곳 |
|------|------|---------|
| 한글·영어 | Noto Sans KR (Regular, Bold) | https://fonts.google.com/noto/specimen/Noto+Sans+KR |
| 중국어(간체) | Noto Sans SC (Regular) | https://fonts.google.com/noto/specimen/Noto+Sans+SC |

- 내려받은 zip의 `static` 폴더 안 **고정 굵기 파일**(`NotoSansKR-Regular.ttf`, `NotoSansKR-Bold.ttf`, `NotoSansSC-Regular.ttf`)을 설치하세요. PowerPoint는 가변 폰트(`[wght]`)의 굵기를 제대로 못 쓰는 경우가 있습니다.
- 중국어에 Noto Sans KR을 쓰면 간체자 일부(们, 这 등)가 다른 폰트로 바뀌거나 깨집니다. 그래서 중국어만 Noto Sans SC를 씁니다.
- 스크립트가 글자 폭을 잴 때도 이 폰트 파일을 씁니다. 이 PC에 없으면 `python make_slides.py --download-fonts`로 `fonts/`에 받으세요.

## 사용법

```bash
# 1) 곡 하나
python make_slides.py songs/곡제목.yaml

# 2) 예배 순서대로 여러 곡을 한 파일로 (곡 사이 빈 검정 슬라이드)
python make_slides.py songs/a.yaml songs/b.yaml songs/c.yaml --name "2026-04-12 주일예배"

# 3) 입력 텍스트(제목: …, [가사] …)를 곡 YAML 뼈대로
python make_slides.py --init 입력.txt

# 4) 기존 예배 PPT를 곡별 YAML로 나누기 (새 배치로 다시 만들 때)
python make_slides.py --import-pptx 기존.pptx --name 2026-04-10
```

결과물:

```
output/
├── {제목}.pptx           예배용 슬라이드
├── {제목}_원고.txt        텍스트 원고
└── preview/{제목}_01.png  검수용 미리보기 (하단 30% 빨간 박스 = 싱어 가림 구역)
```

종료 코드 `0` = 검수 통과, `1` = 검수 실패(파일은 만들어지지만 고쳐야 함), `2` = 입력 오류.

## 곡 YAML

```yaml
title: "번안 제목"
original_title: "Original Title"   # 영어 원곡일 때
original_language: "en"            # en | ko
divine_name_zh: null               # 비우면 settings.yaml (神)
second_person_zh: null             # 비우면 settings.yaml (你)
credits: {authors: null, copyright: null, ccli_song_number: null}
slides:
  - en: |-
      First line
      Second line
    ko: |-
      첫째 줄
      둘째 줄
    zh: |-
      第一行
      第二行
    repeat_of: null
  - repeat_of: 1        # 후렴 반복: 내용은 1번 슬라이드에서 그대로 복사
```

- 한 항목 = 슬라이드 한 장. 줄바꿈은 YAML에 적은 그대로 화면에 나옵니다.
- 반복 슬라이드에 가사를 적으면 원본과 **글자 하나까지** 같아야 합니다(다르면 오류).

### 번역 원칙 (교회 결정: 한글 중심)

- **한글 가사가 기준**입니다. 영어·중국어 줄은 같은 화면의 한글 줄 뜻을 따라갑니다.
- 단, **영어 원곡은 영어 줄에 원곡 가사를 그대로** 씁니다 (번역하지 않음). 원곡 가사를 한글 슬라이드 나눔에 맞춰 배치하고,
  `original_title`에 원제를 적습니다. 중국어는 한글 줄을 따릅니다.
- 중국어는 간체자, 하나님 = 神, 하나님을 부르는 2인칭 = 你.

## 배치 규칙과 위치 조정 (`layout.yaml`)

| 줄 | 크기(기본/하한) | 기준 상자 (x, y, w, h) | 세로 정렬 |
|----|----------------|------------------------|-----------|
| 영어 | 25 / 22pt | 0.67, 0.60, 12.0, 0.85 in | 아래 |
| 한글 | 35 / 30pt Bold | 0.67, 1.50, 12.0, 1.25 in | 가운데 |
| 중국어 | 25 / 22pt | 0.67, 2.85, 12.0, 0.85 in | 위 |

한 슬라이드가 기준 상자에 안 들어가면 이 순서로 맞춥니다.

0. 한 언어의 줄이 2줄보다 많으면 이웃한 줄을 이어 붙여 **두 줄로 길게** 만듭니다 (`join_lines: true`, 줄 길이가 고르게).
1. 상자를 정렬 방향으로 늘림 (영어는 위로, 한글은 위아래로, 중국어는 아래로). 세 줄 사이 간격은 그대로 유지.
2. 중국어가 금지 구역 선(화면 70%)에 닿으면 블록 전체를 위로 올림 (`top_margin_in`까지). 영어가 위쪽 여백을 넘으면 아래 여유만큼 내림.
3. 그래도 안 되면 글자를 하한까지 줄임.
4. 하한에서도 안 들어가면 **나누지 않고** 검수 실패로 알림 → 단락을 나눌지 사람이 결정.

자주 바꾸는 값:

- `block_center_ratio: 0.30` — 블록 전체 높이. 0.25로 바꾸면 0.375in 위로, 0.33이면 0.225in 아래로.
- `no_text_below_ratio: 0.70` — 글자 금지 구역의 시작(화면 위에서부터 비율). 0.70 = 하단 30% 비움, 0.50 = 하단 절반 비움.
- `boxes.*.size / min_size` — 언어별 글자 크기와 하한.
- `line_height_em: 1.2` — 한 줄 높이(글자 크기 대비). PowerPoint 기준값.

## 설정 (`settings.yaml`)

- `divine_name_zh` 神/上帝, `second_person_zh` 祢/你
- `title_slide`, `slide_number`, `logo` — 기본은 꺼짐(화면에는 가사만)
- `ccli.enabled` + `license_number` — 마지막 슬라이드 **오른쪽 위**에 회색 10pt로 표기
- `notes.enabled` — 발표자 노트에 `슬라이드 n / 총 N`, `(후렴 반복)`

## 검수

`make_slides.py`가 실행할 때마다 자동으로 확인합니다.

- 슬라이드 수, 모든 슬라이드에 세 언어 다 있음, 배경 #000000
- 모든 상자가 금지 구역(하단 30%) 위에 있음, 글자 크기 하한 이상, 상자 밖으로 안 넘침, 언어별 최대 2줄
- 중국어 run = Noto Sans SC + `zh-CN`, 한글 run = `ko-KR`
- 폰트에 없는 글자(두부 □), 번체자 의심, 신명 표기(神/上帝) 섞임, 반복 후렴 불일치
- 미리보기 렌더링에서 하단 30%에 실제로 그려진 글자가 없는지 픽셀 검사, 다른 폰트로 바뀌었는지

테스트: `python -m pytest -q`
