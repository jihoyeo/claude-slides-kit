# Claude Slides Kit 설치 스크립트 (Windows PowerShell)
# 사용법: powershell -ExecutionPolicy Bypass -File install.ps1

$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$ClaudeDir = "$env:USERPROFILE\.claude"

Write-Host "[*] Claude Slides Kit 설치 중..."

# 1. 디렉터리 생성
New-Item -ItemType Directory -Force -Path "$ClaudeDir\commands" | Out-Null
New-Item -ItemType Directory -Force -Path "$ClaudeDir\scripts" | Out-Null

# 2. 슬래시 커맨드 복사
Copy-Item "$ScriptDir\commands\*.md" "$ClaudeDir\commands\" -Force
Write-Host "[+] 슬래시 커맨드 설치 완료:"
Get-ChildItem "$ClaudeDir\commands\*.md" | ForEach-Object { Write-Host "    $($_.Name)" }

# 3. 공용 스크립트 복사
Copy-Item "$ScriptDir\scripts\generate_pptx.py" "$ClaudeDir\scripts\" -Force
Write-Host "[+] generate_pptx.py 설치 완료"

# 4. python-pptx 설치 확인
try {
    python -c "import pptx" 2>$null
    Write-Host "[+] python-pptx 이미 설치됨"
} catch {
    Write-Host "[*] python-pptx 설치 중..."
    pip install python-pptx
    Write-Host "[+] python-pptx 설치 완료"
}

Write-Host ""
Write-Host "=== 설치 완료 ===" -ForegroundColor Green
Write-Host ""
Write-Host "사용법:"
Write-Host "  1. 빈 폴더 만들고 Claude Code 열기"
Write-Host "  2. /init-slides 발표제목"
Write-Host "  3. notes/brainstorm.md에 아이디어 적기"
Write-Host "  4. /make-slides 로 PPT 생성"
