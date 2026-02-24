# /make-slides — 브레인스토밍 → 슬라이드 → PPT 전체 파이프라인

주제/지시: $ARGUMENTS

## 파이프라인 개요
```
notes/brainstorm.md  →  content/slides.md  →  output/*.pptx
  (사용자 아이디어)      (체계화된 콘텐츠)      (최종 발표자료)
```

## 단계별 실행

### 1단계: brainstorm.md 읽기 & 분석
- `notes/brainstorm.md`를 읽어서 사용자가 적어둔 아이디어/메모 전체 파악
- CLAUDE.md가 있으면 읽어서 프로젝트 스타일 가이드 확인
- `references/links.md`와 `references/SLIDE_CONVENTION.md`도 확인
- 핵심 메시지, 논점, 의도를 정리하여 사용자에게 요약 보고

### 2단계: slides.md 작성 (사용자 확인 필수)
brainstorm.md의 내용을 SLIDE_CONVENTION.md 포맷으로 변환:

- `content/slides.md`에 저장
- 포맷 규칙 (references/SLIDE_CONVENTION.md 참조):
  - YAML front matter: `title`, `subtitle`, `instructor`, `semester`, `email`
  - `## 01 챕터제목 | English Title` = 챕터 구분 (섹션 디바이더 자동 생성)
  - `### 슬라이드 제목` = 기본 텍스트 슬라이드
  - `### [image] 제목` = 이미지+텍스트 2단 레이아웃
  - `### [compare] 제목` = 좌/우 비교 카드
  - `### [stats] 제목` = 핵심 수치 3개
  - `### [table] 제목` = 마크다운 표
  - `### [quote] 인용문` = 인용/강조
  - `### [fullscreen] 제목` = 전체화면 이미지
  - `- **굵은텍스트**` = 레벨0, `  - 세부` = 레벨1

- **반드시 사용자에게 슬라이드 구성을 보여주고 확인받은 후 진행**

### 3단계: PPTX 생성
사용자가 slides.md를 승인하면:

```bash
bash scripts/build_pptx.sh content/slides.md output/발표자료.pptx
```

- md2gachon.js가 가천대 템플릿 스타일로 자동 생성
- 생성 결과 (파일 경로, 슬라이드 수) 보고

## 핵심 원칙
- brainstorm.md에 사용자가 적은 내용이 **원본** — 빠뜨리지 말 것
- 사용자의 톤과 의도를 살릴 것
- 각 단계에서 사용자 확인을 받고 다음으로 진행
- 다양한 슬라이드 유형([image], [compare], [stats] 등)을 적극 활용하여 시각적으로 풍부하게
