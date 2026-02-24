#!/bin/bash
# MD → PPTX 빌드 스크립트 (OneDrive node_modules segfault 우회)
# 사용법: bash scripts/build_pptx.sh [input.md] [output.pptx]

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
PROJECT_DIR="$(dirname "$SCRIPT_DIR")"
BUILD_DIR="/tmp/pptx_build_$$"

INPUT="${1:-$PROJECT_DIR/content/slides.md}"
OUTPUT="${2:-$PROJECT_DIR/output/$(date +%Y%m%d)_presentation.pptx}"

echo "[*] 입력: $INPUT"
echo "[*] 출력: $OUTPUT"

# 빌드 디렉터리 준비
mkdir -p "$BUILD_DIR"
cd "$BUILD_DIR"

# node_modules가 없으면 설치
if [ ! -d "/tmp/pptx_modules/node_modules" ]; then
  echo "[*] pptxgenjs 설치 중..."
  mkdir -p /tmp/pptx_modules
  cd /tmp/pptx_modules
  npm init -y > /dev/null 2>&1
  npm install pptxgenjs > /dev/null 2>&1
fi

# 빌드
cp "$SCRIPT_DIR/md2gachon.js" "$BUILD_DIR/"
cp "$INPUT" "$BUILD_DIR/input.md"
ln -sf /tmp/pptx_modules/node_modules "$BUILD_DIR/node_modules"

cd "$BUILD_DIR"
node md2gachon.js input.md output.pptx

if [ $? -eq 0 ]; then
  mkdir -p "$(dirname "$OUTPUT")"
  cp output.pptx "$OUTPUT"
  echo "[OK] 저장 완료: $OUTPUT"
else
  echo "[ERROR] PPTX 생성 실패"
  exit 1
fi

# 정리
rm -rf "$BUILD_DIR"
