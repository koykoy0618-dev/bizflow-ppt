---
name: bizflow-ppt
description: 아무 PPT(.pptx)를 BizFlow 스타일(2025 PPT Template - Innovation & QM New 템플릿 + "Claude 업무 활용 가이드_Final"의 표·글꼴·색·카드 느낌)로 바꿔 주는 스킬. "BizFlow 스타일로 PPT 바꿔줘", "이 PPT 우리 템플릿 입혀줘", "bizflow-ppt", "PPT 디자인 통일/리스타일/템플릿 적용", 새 슬라이드를 BizFlow 룩으로 만들 때 사용.
---

# bizflow-ppt — 아무 PPT → BizFlow 스타일

**기준**
- 뼈대(마스터·레이아웃·제목바·로고·푸터): `template/BizFlow_Template.pptx` (= `2025 PPT Template - Innovation & QM New.pptx`)
- 표·글꼴·색·카드 느낌: `Claude 업무 활용 가이드_Final.pptx`에서 뽑은 규칙 (`reference/style-spec.md`)

## 빠른 사용법

> `<이 스킬 폴더>`는 이 스킬이 로드될 때 알려 주는 "Base directory for this skill" 경로다. 스크립트·템플릿은 모두 그 아래(`scripts/`, `template/`)에 있다.

```bash
python3 "<이 스킬 폴더>/scripts/restyle.py" "입력.pptx" -o "출력_BizFlow.pptx"
```
- `-o` 생략 시 `입력_BizFlow.pptx` (원본은 절대 안 건드림).
- 필요: `python3` + `python-pptx` (`pip3 install --user python-pptx`). **`python3 -I`로 돌리지 말 것** (user site-packages를 무시해서 lxml/pptx를 못 찾음).
- 끝에 `WARN ...` 줄이 나오면 사람이 손봐야 하는 슬라이드 목록이다 → 사용자에게 그대로 알린다.

## 작업 순서 (사용자가 PPT 파일을 줬을 때)

1. 입력 파일 확인 (경로, 슬라이드 수, 크기 4:3/16:9).
2. `restyle.py` 실행 → 결과 `.pptx` 생성.
3. **눈으로 확인**: `python3 scripts/preview.py 결과.pptx <출력폴더> 1 3 5 ...` → 슬라이드별 PNG(`sN.png`)를 `Read`로 보고 원본과 비교.
   - 미리보기(qlmanage)는 폰트가 대체 서체(명조 계열)로 그려진다. 실제 PowerPoint에선 맑은 고딕. 글자 크기·줄바꿈·겹침만 본다.
   - 중간 작업물은 scratchpad에. Downloads에 임시 파일 쌓지 말 것.
4. 겹침/넘침/어색한 슬라이드는 python-pptx로 직접 손본다 (`scripts/bizflow_style.py`의 `add_card`, `add_arrow`, `set_cell_borders`, `style_rpr` 재사용).
5. 최종 파일 경로와, 자동 변환 못 한 항목(WARN)·눈으로 확인한 범위를 사용자에게 보고. **PowerPoint에서 열어 "복구" 메시지가 뜨는지는 사용자가 한 번 확인해야 한다고 알린다** (여기선 qlmanage 미리보기만 가능).

## 변환기가 하는 일 (슬라이드별)

| 원본 요소 | 결과 |
|---|---|
| 첫 슬라이드 | Title Slide 레이아웃 (그라데이션 배경, 왼쪽 정렬 48pt 굵게 제목 + 18pt 부제목 줄들, 우하단 로고) |
| 제목만 있는 슬라이드 | Section Header 레이아웃 |
| 나머지 | Title and Content 레이아웃 (상단 그라데이션 제목바 + 28pt 굵은 제목, 푸터 "Proprietary and Confidential…", 쪽번호, 로고) — 본문 placeholder는 지우고 카드·표·텍스트상자로 구성 (가이드와 동일) |
| 제목 아래 장식선/띠 | 삭제 (템플릿 제목바가 대신함) |
| 표 | 가이드 표 규칙 (아래) — 병합 셀 유지, 열 폭 비례 재배분, 행 수에 따라 16→10.5pt 자동 축소 |
| 상자/도형 | 카드(`F4F6F9`, 둥근 모서리, 테두리 없음). 큰 진한 패널은 밝은 카드로, 작은 라벨/칩은 `2E5A9C`/`1B2A4A` 위 흰 글씨 |
| 화살표 도형 | `C3CAD5` 단색 블록 화살표 |
| 선/커넥터 | 회색 `595F6B` (빨강/파랑 계열 원본은 `C0392B`/`2E5A9C`) |
| 글머리 텍스트 | 계층이 있으면 1단계=20pt 굵은 남색 제목, 2단계~=15pt 본문 / 계층 없으면 16pt 글머리 |
| 글꼴 | 전부 **맑은 고딕** (latin/ea/cs). 코드용 고정폭 글꼴(Consolas 등)은 유지 |
| 그림 | 그대로 가져와 콘텐츠 영역에 맞춰 축소/이동 (비율 유지) |
| 그림 ↔ 글 겹침 | 글 상자 아래에 놓인 그림/차트는 글 높이를 보수적으로(×1.3) 추정해 그 아래로 내리고, 영역을 넘으면 비율 유지하며 축소 (`_avoid_text_picture_overlap`) |
| 차트 | 가져옴 (색은 원본 그대로 — 필요하면 수동 조정) |
| 발표자 노트 | 유지 |
| SmartArt/OLE/영상 | 변환 불가 → WARN + 슬라이드 하단에 빨간 안내문. 영상은 포스터 이미지만 남김 |

## 핵심 스타일 (요약 — 상세는 `reference/style-spec.md`)

- 팔레트: 본문 `1A1A1A` · 제목/소제목 `1B2A4A`(네이비) · 보조/출처 `595F6B` · 강조/번호 `2E5A9C` · 카드 `F4F6F9` · 화살표 `C3CAD5` · 표 가는 줄 `BFBFBF` · 경고만 `C0392B`
- 표: 가운데 정렬 헤더(채움 없음), **검정 1pt 외곽선 + 검정 세로선 + 헤더 아래 검정 1pt**, 본문 행 사이는 `BFBFBF` 0.5pt, 셀 여백 0.15in, 세로 가운데
- 폰트 크기: 제목 28 / 소제목 20 / 본문 15~16 / 카드 13~17 / 표 14~16 / 출처·각주 12~12.5(`595F6B`)
- 콘텐츠 영역: 좌 320040, 우 11871960, 상 822960, 하 6217920 (EMU, 슬라이드 12192000×6858000)

## 한계 / 주의

- 완전 자동 디자인이 아님: 겹치는 도형이 많은 포스터형·다이어그램형 슬라이드는 결과를 꼭 눈으로 확인.
- 원본의 색 구분(예: 카테고리별 빨강/초록/파랑)은 가이드의 단색(네이비·블루) 팔레트로 합쳐진다. 색 구분이 의미라면 라벨 텍스트로 보완.
- 글자 넘침은 추정치로 폰트를 최대 ~30%까지 줄여 막지만, 한글이 많은 도형은 사람이 한 번 확인.
- 4:3 원본은 16:9 콘텐츠 영역에 맞춰 축소/가운데 정렬.
- 새 슬라이드를 처음부터 만들 때: `Presentation('template/BizFlow_Template.pptx')`에서 샘플 슬라이드를 지우고 `Title and Content` 레이아웃에 `bizflow_style.add_card / add_arrow / style_rpr`로 구성 (가이드 슬라이드 8·14의 5단계 카드 + 화살표, 표+콜아웃 구조 참고).

## 파일

- `scripts/restyle.py` — 변환기 (메인)
- `scripts/bizflow_style.py` — 팔레트·표 테두리·텍스트 스타일·카드/화살표 빌더
- `scripts/preview.py` — 슬라이드별 PNG 미리보기 (`preview.py 파일.pptx 출력폴더 슬라이드번호...`)
- `template/BizFlow_Template.pptx` — 기준 템플릿
- `reference/style-spec.md` — 가이드에서 측정한 상세 규격
