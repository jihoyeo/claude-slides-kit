# /slides-to-pptx — slides.md → PPTX 변환

옵션: $ARGUMENTS

## 파이프라인에서의 위치
```
notes/brainstorm.md  →  content/slides.md  →  [여기] output/*.pptx
```

## 실행

### 1. 사전 확인
- `content/slides.md` 읽기
- 슬라이드 수, 목차 간략 보고
- 문제가 있으면 (빈 파일, 포맷 오류 등) 사용자에게 알림

### 2. 변환
```bash
python scripts/generate_pptx.py
```
- `templates/` 폴더의 .pptx 템플릿 자동 감지 및 적용
- 템플릿 없으면 기본 스타일 적용

### 3. 결과
- 생성된 파일 경로, 슬라이드 수 보고
- 오류 시 원인 분석 및 자동 수정 시도

### 4. 옵션
- 인자로 출력 파일명 지정 가능: `/slides-to-pptx my_talk.pptx`
- 특정 템플릿 지정: `/slides-to-pptx --template templates/특정템플릿.pptx`
