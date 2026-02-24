# /init-slides — 새 발표 프로젝트 초기화

프로젝트 정보: $ARGUMENTS

## 역할
현재 디렉터리를 슬라이드 제작 워크스페이스로 초기화합니다.

## 실행 절차

### 1. 폴더 생성
```bash
mkdir -p notes content templates references output scripts
```

### 2. CLAUDE.md 생성
아래 내용으로 CLAUDE.md를 생성. 사용자가 $ARGUMENTS로 제목/발표자 정보를 주면 반영:

```markdown
# [발표 제목] — 슬라이드 제작 워크스페이스

## 발표자
[이름] ([소속])

## 폴더 구조
| 폴더 | 용도 |
|------|------|
| `notes/` | 브레인스토밍, 아이디어 메모 |
| `content/` | 슬라이드 콘텐츠 (마크다운) |
| `templates/` | PPT 템플릿 파일 (.pptx) |
| `references/` | 참고자료 (PDF, 이미지, 링크) |
| `output/` | 생성된 .pptx 결과물 |
| `scripts/` | MD → PPTX 변환 스크립트 |

## 워크플로우
1. `/brainstorm` — notes/brainstorm.md에 아이디어 정리
2. `/make-slides` — 전체 파이프라인 실행
3. `/research` — 자료 수집
4. `/slides-to-pptx` — PPTX 변환만

## slides.md 포맷
- YAML front matter: title, subtitle, author, affiliation, date
- `## 제목` = 새 슬라이드
- `- 글머리`, `**굵게**`, `> 발표자노트`, `| 표 |`
- `<!-- image: references/파일명 -->` = 이미지
```

### 3. generate_pptx.py 복사
`~/.claude/scripts/generate_pptx.py`가 있으면 그걸 복사.
없으면 AI시대_교통연구 프로젝트의 것을 참고하여 동일한 스크립트를 `scripts/generate_pptx.py`에 생성.

### 4. 빈 파일 생성
- `notes/brainstorm.md` — 빈 브레인스토밍 템플릿
- `references/links.md` — 빈 참고자료 템플릿

### 5. 안내
초기화 완료 후 사용자에게 안내:
- "notes/brainstorm.md에 하고 싶은 말을 자유롭게 적으세요"
- "준비되면 `/make-slides`로 슬라이드를 만듭니다"
- "templates/ 폴더에 기존 PPT를 넣으면 서식이 자동 적용됩니다"
