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
- `references/links.md`가 있으면 참고자료도 확인
- 핵심 메시지, 논점, 의도를 정리하여 사용자에게 요약 보고

### 2단계: slides.md 작성 (사용자 확인 필수)
brainstorm.md의 내용을 체계적인 슬라이드 구조로 변환:

- `content/slides.md`에 저장
- 포맷 규칙:
  - YAML front matter: `title`, `subtitle`, `author`, `affiliation`, `date`
  - `## 제목` = 새 슬라이드
  - `- 글머리기호` = 본문 (하위는 들여쓰기)
  - `**굵게**` = 강조
  - `> 인용` = 발표자 노트
  - `| 표 |` = 테이블
  - `<!-- image: references/파일명 -->` = 이미지 삽입

- **반드시 사용자에게 슬라이드 구성을 보여주고 확인받은 후 진행**
- 사용자 피드백 반영하여 수정

### 3단계: PPTX 생성
사용자가 slides.md를 승인하면:

```bash
python scripts/generate_pptx.py
```

- `templates/` 폴더에 .pptx 템플릿이 있으면 자동 적용
- 없으면 기본 스타일(청색 바 + 회색 헤더) 적용
- 생성 결과 (파일 경로, 슬라이드 수) 보고
- 오류 시 원인 분석 및 수정

## 핵심 원칙
- brainstorm.md에 사용자가 적은 내용이 **원본** — 빠뜨리지 말 것
- 사용자의 톤과 의도를 살릴 것
- 각 단계에서 사용자 확인을 받고 다음으로 진행
