# Claude Slides Kit

Claude Code에서 발표 슬라이드를 만드는 워크플로우 키트.

## 파이프라인

```
notes/brainstorm.md  →  content/slides.md  →  output/*.pptx
   (아이디어 메모)        (체계화된 콘텐츠)      (최종 PPT)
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
5. `templates/`에 기존 PPT를 넣으면 서식 자동 적용

## 프로젝트 구조

```
내발표/
├── CLAUDE.md          # 프로젝트 가이드 (자동 생성)
├── notes/
│   └── brainstorm.md  # 자유 아이디어 공간
├── content/
│   └── slides.md      # 체계화된 슬라이드 콘텐츠
├── templates/         # PPT 템플릿 (.pptx)
├── references/
│   └── links.md       # 참고자료
├── output/            # 생성된 PPT
└── scripts/
    └── generate_pptx.py
```

## 요구사항

- [Claude Code](https://claude.com/claude-code)
- Python 3.8+
- python-pptx (`pip install python-pptx`)
