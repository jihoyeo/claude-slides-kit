# Claude Slides Kit

Claude Code에서 발표 슬라이드를 만드는 워크플로우 키트.
가천대학교 디자인 템플릿을 코드로 재현하여 일관된 PPT를 생성합니다.

## 파이프라인

```
notes/brainstorm.md  →  content/slides.md  →  output/*.pptx
   (아이디어 메모)        (체계화된 콘텐츠)      (가천대 PPT)
```

## 설치

```bash
# Mac / Linux / Git Bash
bash install.sh

# Windows PowerShell
powershell -ExecutionPolicy Bypass -File install.ps1
```

## 사용법

### 새 프로젝트 시작
```
mkdir 내발표주제
cd 내발표주제
claude
/init-slides 발표 제목
```

### 슬래시 커맨드

| 커맨드 | 하는 일 |
|--------|---------|
| `/init-slides [제목]` | 새 프로젝트 폴더 초기화 |
| `/brainstorm [주제]` | 대화형 브레인스토밍 → `notes/brainstorm.md` |
| `/research [주제]` | 웹 검색 자료 수집 → `references/links.md` |
| `/make-slides` | 전체 파이프라인 (brainstorm → slides → PPTX) |
| `/slides-to-pptx` | `slides.md` → PPTX 변환만 |

### 워크플로우

1. `notes/brainstorm.md`에 하고 싶은 말을 자유롭게 적기
2. `/brainstorm`으로 Claude와 대화하며 아이디어 정리
3. `/research 키워드`로 참고자료 수집
4. `/make-slides`로 슬라이드 생성

## PPT 생성 방법

### 1. md2gachon.js (기본 - 권장)
pptxgenjs로 가천대 디자인 토큰을 코드에서 직접 생성. 템플릿 파일 불필요.
```bash
bash scripts/build_pptx.sh content/slides.md output/발표자료.pptx
```

### 2. generate_pptx.py (대안)
python-pptx 기반. `templates/` 폴더의 .pptx 파일을 템플릿으로 사용.
```bash
python scripts/generate_pptx.py
```

## slides.md 포맷

`SLIDE_CONVENTION.md` 참조. 지원하는 슬라이드 유형:

| 문법 | 슬라이드 유형 |
|------|-------------|
| `## 01 제목 \| English` | 챕터 구분 (섹션 디바이더 + 목차) |
| `### 제목` | 기본 텍스트 |
| `### [image] 제목` | 이미지 + 텍스트 |
| `### [compare] 제목` | 좌/우 비교 카드 |
| `### [stats] 제목` | 핵심 수치 (최대 3개) |
| `### [table] 제목` | 마크다운 표 |
| `### [quote] 인용문` | 인용/강조 |
| `### [fullscreen] 제목` | 전체화면 이미지 |

## 프로젝트 구조

```
내발표/
├── CLAUDE.md                       # 프로젝트 가이드 (자동 생성)
├── notes/
│   └── brainstorm.md               # 자유 아이디어 공간
├── content/
│   └── slides.md                   # 슬라이드 콘텐츠
├── references/
│   ├── SLIDE_CONVENTION.md         # slides.md 작성 규칙
│   └── links.md                    # 참고자료
├── output/                         # 생성된 PPT
└── scripts/
    ├── md2gachon.js                # MD → PPTX (pptxgenjs, 메인)
    ├── build_pptx.sh               # md2gachon.js 실행 래퍼
    └── generate_pptx.py            # MD → PPTX (python-pptx, 대안)
```

## 요구사항

- [Claude Code](https://claude.com/claude-code)
- Node.js 18+ & npm (`npm install pptxgenjs`)
- (대안) Python 3.8+ & python-pptx
