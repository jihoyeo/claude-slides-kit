#!/bin/bash
# Claude Slides Kit 설치 스크립트
# 사용법: bash install.sh

set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
CLAUDE_DIR="$HOME/.claude"

echo "[*] Claude Slides Kit 설치 중..."

# 1. 디렉터리 생성
mkdir -p "$CLAUDE_DIR/commands"
mkdir -p "$CLAUDE_DIR/scripts"

# 2. 슬래시 커맨드 복사
cp "$SCRIPT_DIR/commands/"*.md "$CLAUDE_DIR/commands/"
echo "[+] 슬래시 커맨드 설치 완료:"
ls "$CLAUDE_DIR/commands/"*.md | xargs -I{} basename {}

# 3. 공용 스크립트 복사
cp "$SCRIPT_DIR/scripts/generate_pptx.py" "$CLAUDE_DIR/scripts/"
cp "$SCRIPT_DIR/scripts/md2gachon.js" "$CLAUDE_DIR/scripts/"
cp "$SCRIPT_DIR/scripts/build_pptx.sh" "$CLAUDE_DIR/scripts/"
echo "[+] 스크립트 설치 완료 (md2gachon.js, build_pptx.sh, generate_pptx.py)"

# 4. pptxgenjs 설치 확인
if node -e "require('pptxgenjs')" 2>/dev/null; then
    echo "[+] pptxgenjs 이미 설치됨"
else
    echo "[*] pptxgenjs 설치 중..."
    mkdir -p /tmp/pptx_modules
    cd /tmp/pptx_modules
    npm init -y > /dev/null 2>&1
    npm install pptxgenjs > /dev/null 2>&1
    echo "[+] pptxgenjs 설치 완료 (/tmp/pptx_modules)"
fi

# 5. python-pptx 설치 확인 (대안용)
if python -c "import pptx" 2>/dev/null; then
    echo "[+] python-pptx 이미 설치됨"
else
    echo "[*] python-pptx 설치 중..."
    pip install python-pptx 2>/dev/null || echo "[!] python-pptx 설치 실패 (선택사항)"
fi

echo ""
echo "=== 설치 완료 ==="
echo ""
echo "사용법:"
echo "  1. 빈 폴더 만들고 Claude Code 열기"
echo "  2. /init-slides 발표제목"
echo "  3. notes/brainstorm.md에 아이디어 적기"
echo "  4. /make-slides 로 PPT 생성"
