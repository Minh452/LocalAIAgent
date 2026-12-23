# 重新打包 LocalAIAgent（单文件 exe）
# 用法（在仓库根目录）：
#   .\build.ps1
# 可选指定 Python：
#   .\build.ps1 -Python "D:\Python313\python.exe"
param(
    [string]$Python = "python"
)

$ErrorActionPreference = "Stop"
$Root = $PSScriptRoot
$Entry = Join-Path $Root "local_ai_agent.py"
$Icon = Join-Path $Root "app.ico"
$Work = Join-Path $Root "build"
$Dist = Join-Path $Root "dist"

Write-Host "[1/3] 检查 Python 与依赖 ..." -ForegroundColor Cyan
& $Python --version
if ($LASTEXITCODE -ne 0) { throw "找不到 Python，请用 -Python 指定 python.exe 路径" }
& $Python -m pip install --disable-pip-version-check -q -r (Join-Path $Root "requirements.txt") pyinstaller
if ($LASTEXITCODE -ne 0) { throw "依赖安装失败" }

Write-Host "[2/3] 准备构建目录 ..." -ForegroundColor Cyan
New-Item -ItemType Directory -Force -Path $Work | Out-Null
New-Item -ItemType Directory -Force -Path $Dist | Out-Null

Write-Host "[3/3] 打包 exe ..." -ForegroundColor Cyan
& $Python -m PyInstaller `
    --noconfirm --clean --onefile --windowed `
    --name "LocalAIAgent" `
    --icon $Icon `
    --distpath $Dist `
    --workpath $Work `
    --specpath $Work `
    --collect-all ddgs `
    --collect-submodules pypdf `
    --hidden-import pypdf `
    --exclude-module pandas `
    --exclude-module scipy `
    --exclude-module cv2 `
    --exclude-module PyQt5 `
    --exclude-module PyQt6 `
    --exclude-module PySide2 `
    --exclude-module PySide6 `
    --exclude-module IPython `
    --exclude-module pytest `
    $Entry
if ($LASTEXITCODE -ne 0) { throw "PyInstaller 打包失败" }

Write-Host "完成：$(Join-Path $Dist 'LocalAIAgent.exe')" -ForegroundColor Green