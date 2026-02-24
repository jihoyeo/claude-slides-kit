# /slides-to-pptx — slides.md → PPTX 변환

옵션: $ARGUMENTS

## 파이프라인에서의 위치
```
notes/brainstorm.md  →  content/slides.md  →  [여기] output/*.pptx
```

## 실행

### 1. 사전 확인
- `content/slides.md` 읽기
- SLIDE_CONVENTION.md 포맷에 맞는지 확인 (## 챕터, ### 슬라이드, [image]/[compare]/[stats]/[table]/[quote] 태그)
- 슬라이드 수, 목차 간략 보고

### 2. 변환 (md2gachon.js — 기본)
```bash
bash scripts/build_pptx.sh content/slides.md output/발표자료.pptx
```
- pptxgenjs 기반으로 가천대 템플릿 스타일 자동 적용
- 별도 .pptx 템플릿 파일 불필요

### 3. 변환 (generate_pptx.py — 대안)
템플릿 .pptx 파일이 있고 그 서식을 그대로 써야 하는 경우:
```bash
python scripts/generate_pptx.py
```

### 4. 결과
- 생성된 파일 경로, 슬라이드 수 보고
- 오류 시 원인 분석 및 자동 수정 시도

### 5. 옵션
- 인자로 출력 파일명 지정 가능: `/slides-to-pptx my_talk.pptx`
