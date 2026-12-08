# PDF 表格转 Excel —— Windows 打包脚本
# 用法：双击 build_windows.bat；或 PowerShell 中执行 .\packaging\build_windows.ps1 [-Mirror] [-SkipTests]
param([switch]$Mirror, [switch]$SkipTests)
$ErrorActionPreference = "Stop"
Set-Location (Split-Path $PSScriptRoot -Parent)
$ver = (Select-String -Path pdf2excel\__init__.py -Pattern '"(.+)"').Matches[0].Groups[1].Value
Write-Host "==== PDF 表格转 Excel v$ver  Windows 打包 ====" -ForegroundColor Cyan

# 1. Python
$py = Get-Command py -ErrorAction SilentlyContinue
if ($py) { $PY = "py"; $PYARGS = @("-3") } else { $PY = "python"; $PYARGS = @() }
& $PY @PYARGS -c "import sys; assert sys.version_info >= (3,8) and sys.maxsize > 2**32, '需要 64 位 Python 3.8+'; print('Python', sys.version)"
if ($LASTEXITCODE) { Write-Host "未找到 64 位 Python 3.8+，请先安装：https://www.python.org/downloads/ （推荐 3.11，勾选 Add to PATH）" -ForegroundColor Red; exit 1 }

# 2. 虚拟环境 + 依赖
if (-not (Test-Path .venv)) { & $PY @PYARGS -m venv .venv }
$VPY = ".venv\Scripts\python.exe"
$pipArgs = @("install", "-r", "requirements.txt")
if ($Mirror) { $pipArgs += @("-i", "https://pypi.tuna.tsinghua.edu.cn/simple") }
& $VPY -m pip install --upgrade pip
& $VPY -m pip @pipArgs
if ($LASTEXITCODE) { Write-Host "依赖安装失败。网络慢可加 -Mirror 使用清华镜像" -ForegroundColor Red; exit 1 }

# 3. 自测
if (-not $SkipTests) {
  & $VPY tests\selftest.py
  if ($LASTEXITCODE) { Write-Host "自测未通过，已停止打包（可加 -SkipTests 跳过）" -ForegroundColor Red; exit 1 }
}

# 4. PyInstaller：图形界面(目录版，启动快) + 命令行(单文件)
Remove-Item -Recurse -Force build, dist -ErrorAction SilentlyContinue
$common = @("--noconfirm", "--clean", "--collect-data", "pdfminer", "--collect-all", "pypdfium2",
            "--hidden-import", "pdf2excel.templates", "--icon", "assets\icon.ico")
& $VPY -m PyInstaller @common --windowed --onedir --name PDF2Excel --add-data "assets;assets" app.py
& $VPY -m PyInstaller @common --console --onefile --name pdf2excel-cli cli.py
Copy-Item dist\pdf2excel-cli.exe dist\PDF2Excel\
Copy-Item README.md dist\PDF2Excel\使用说明.md

# 5. 打包产物：绿色版 zip + 安装包(如已安装 Inno Setup 6)
$zip = "dist\PDF2Excel-$ver-win64-portable.zip"
Compress-Archive -Path dist\PDF2Excel\* -DestinationPath $zip -Force
Write-Host "绿色版: $zip" -ForegroundColor Green
$iscc = @("${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe", "${env:ProgramFiles}\Inno Setup 6\ISCC.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
if ($iscc) {
  & $iscc "/DMyVer=$ver" packaging\installer.iss
  Write-Host "安装包: dist\PDF2Excel-$ver-setup.exe" -ForegroundColor Green
} else {
  Write-Host "未检测到 Inno Setup 6，跳过安装包（需要的话安装 https://jrsoftware.org/isdl.php 后重跑）" -ForegroundColor Yellow
}
Write-Host "完成。运行 dist\PDF2Excel\PDF2Excel.exe 测试。" -ForegroundColor Cyan
