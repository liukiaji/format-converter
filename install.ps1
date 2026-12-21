#requires -Version 5.1
<#
  万能格式转换工具 · 一键安装脚本（Windows）
  ------------------------------------------------
  作用：
    1. 自动寻找本机 Python 3.10+（优先 WorkBuddy 自带 Python / 系统 Python）
    2. 在仓库目录创建独立虚拟环境 .venv 并安装 requirements.txt 中的依赖
    3. 创建桌面快捷方式「格式转换工具」，双击即可打开本地网页界面
  用法：
    双击 install.bat
    或：powershell -ExecutionPolicy Bypass -File install.ps1 [-IndexUrl <pip源>] [-NoShortcut]
#>
[CmdletBinding()]
param(
    [string]$IndexUrl = "",
    [switch]$NoShortcut
)

$ErrorActionPreference = "Stop"
try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}

$Root    = Split-Path -Parent $MyInvocation.MyCommand.Path
$AppDir  = Join-Path $Root "plugins\format-converter\app"
$VenvDir = Join-Path $Root ".venv"
$VenvPy  = Join-Path $VenvDir "Scripts\python.exe"
$VenvPyw = Join-Path $VenvDir "Scripts\pythonw.exe"
$Req     = Join-Path $Root "requirements.txt"

function Write-Step([string]$msg) { Write-Host "==> $msg" -ForegroundColor Cyan }
function Stop-Install([string]$msg) { Write-Host ""; Write-Host "[失败] $msg" -ForegroundColor Red; exit 1 }

function Test-Python([string]$exe) {
    if (-not $exe) { return $false }
    if (-not (Test-Path -LiteralPath $exe)) { return $false }
    try {
        $ver = & $exe -c "import sys; print(sys.version_info[0]*100 + sys.version_info[1])" 2>$null
        if ($LASTEXITCODE -ne 0) { return $false }
        return ([int]$ver -ge 310)
    } catch { return $false }
}

Write-Host ""
Write-Host "  万能格式转换工具 · 一键安装" -ForegroundColor Green
Write-Host "  安装目录：$Root"
Write-Host ""

if (-not (Test-Path -LiteralPath (Join-Path $AppDir "server.py"))) {
    Stop-Install "未找到 $AppDir\server.py。请确认是在本仓库根目录运行 install.bat（不要单独移动 install.ps1）。"
}

# ---------- 1. 找可用的 Python ----------
$py = $null
if (Test-Path -LiteralPath $VenvPy) {
    $py = $VenvPy
    Write-Step "检测到已创建的虚拟环境 .venv"
}
if (-not $py) {
    $cands = @()
    if ($env:FC_PYTHON) { $cands += $env:FC_PYTHON }
    $cmd = Get-Command python -ErrorAction SilentlyContinue
    if ($cmd -and $cmd.Source) { $cands += $cmd.Source }
    $cands += (Join-Path $env:USERPROFILE ".workbuddy\binaries\python\envs\default\Scripts\python.exe")
    $pyRoots = @(
        (Join-Path $env:LOCALAPPDATA "Programs\Python"),
        (Join-Path $env:ProgramFiles "Python")
    )
    foreach ($pr in $pyRoots) {
        if (Test-Path -LiteralPath $pr) {
            $cands += @(Get-ChildItem -LiteralPath $pr -Directory -Filter "Python3*" -ErrorAction SilentlyContinue |
                Sort-Object Name -Descending | ForEach-Object { Join-Path $_.FullName "python.exe" })
        }
    }
    $wbVers = Join-Path $env:USERPROFILE ".workbuddy\binaries\python\versions"
    if (Test-Path -LiteralPath $wbVers) {
        $cands += @(Get-ChildItem -LiteralPath $wbVers -Directory -ErrorAction SilentlyContinue |
            Sort-Object Name -Descending | ForEach-Object { Join-Path $_.FullName "python.exe" })
    }
    foreach ($c in $cands) {
        if (Test-Python $c) { $py = $c; break }
    }
}

# 再试试 Windows 的 py 启动器
if (-not $py) {
    $pyLauncher = Get-Command py -ErrorAction SilentlyContinue
    if ($pyLauncher) {
        Write-Step "通过 py 启动器创建虚拟环境"
        & py -3 -m venv $VenvDir 2>$null
        if ($LASTEXITCODE -eq 0 -and (Test-Path -LiteralPath $VenvPy)) {
            $py = $VenvPy
        }
    }
}

if (-not $py) {
    Write-Host ""
    Write-Host "未找到 Python 3.10 及以上版本。" -ForegroundColor Yellow
    Write-Host "请先安装 Python 3.12（安装界面记得勾选 Add python.exe to PATH）："
    Write-Host "    https://www.python.org/downloads/"
    Write-Host "装好后重新双击 install.bat 即可。"
    Write-Host "（如果你已在用 WorkBuddy，也可以直接安装 WorkBuddy，它会自带 Python。）"
    exit 1
}
Write-Host "使用 Python：$py"

# ---------- 2. 创建虚拟环境 ----------
if (-not (Test-Path -LiteralPath $VenvPy)) {
    Write-Step "创建独立虚拟环境 .venv（不影响系统里的其他 Python 环境）"
    & $py -m venv $VenvDir
    if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $VenvPy)) {
        Write-Host "创建虚拟环境失败，改为直接在现有 Python 中安装依赖……" -ForegroundColor Yellow
        $pythonDir = Split-Path -Parent $py
        $VenvPy = $py
        $candPyw = Join-Path $pythonDir "pythonw.exe"
        if (Test-Path -LiteralPath $candPyw) { $VenvPyw = $candPyw } else { $VenvPyw = $py }
    }
}
if (-not (Test-Path -LiteralPath $VenvPyw)) { $VenvPyw = $VenvPy }

# ---------- 3. 安装依赖 ----------
Write-Step "安装依赖（首次需要下载约 150~250MB，视网速可能要几分钟，请耐心等待）"
& $VenvPy -m pip install --upgrade pip --disable-pip-version-check -q 2>$null
$pipArgs = @("-m", "pip", "install", "--disable-pip-version-check", "-r", $Req)
if ($IndexUrl) { $pipArgs += @("-i", $IndexUrl) }
& $VenvPy @pipArgs
if ($LASTEXITCODE -ne 0 -and -not $IndexUrl) {
    Write-Host ""
    Write-Host "默认源安装失败，自动改用清华大学镜像重试……" -ForegroundColor Yellow
    & $VenvPy -m pip install --disable-pip-version-check -r $Req -i https://pypi.tuna.tsinghua.edu.cn/simple
}
if ($LASTEXITCODE -ne 0) {
    Stop-Install "依赖安装失败。请检查网络后重试；也可以手动指定镜像源：install.bat -IndexUrl https://pypi.tuna.tsinghua.edu.cn/simple"
}

Write-Step "验证安装结果"
& $VenvPy -c "import pymupdf, PIL, docx, openpyxl, win32com.client, pypandoc, imageio_ffmpeg, pptx; print('核心依赖 OK')"
if ($LASTEXITCODE -ne 0) {
    Stop-Install "核心依赖验证失败，请删除 .venv 文件夹后重新运行 install.bat。"
}
& $VenvPy -c "import rapidocr_onnxruntime; print('OCR 组件 OK')" 2>$null
if ($LASTEXITCODE -ne 0) {
    Write-Host "提示：OCR 组件未装好，仅影响「OCR 文字识别」工具，其余功能不受影响。" -ForegroundColor Yellow
}

# ---------- 4. 桌面快捷方式 ----------
if (-not $NoShortcut) {
    Write-Step "创建桌面快捷方式「格式转换工具」"
    try {
        $desktop = [Environment]::GetFolderPath("Desktop")
        $ws = New-Object -ComObject WScript.Shell
        $lnk = $ws.CreateShortcut((Join-Path $desktop "格式转换工具.lnk"))
        $lnk.TargetPath = $VenvPyw
        $lnk.Arguments = '"' + (Join-Path $AppDir "server.py") + '" --open'
        $lnk.WorkingDirectory = $AppDir
        $lnk.IconLocation = (Join-Path $AppDir "icon.ico") + ",0"
        $lnk.Description = "万能格式转换工具（本地离线 · 排版保真）"
        $lnk.Save()
    } catch {
        Write-Host "创建桌面快捷方式失败：$($_.Exception.Message)" -ForegroundColor Yellow
        Write-Host "可改为手动运行仓库根目录下的「启动（显示日志）.cmd」。" -ForegroundColor Yellow
    }
}

Write-Host ""
Write-Host "安装完成！" -ForegroundColor Green
Write-Host "  1) 双击桌面「格式转换工具」打开界面（浏览器访问 http://127.0.0.1:8765）"
Write-Host "  2) 直达 PDF 工具箱：http://127.0.0.1:8765/#tools"
Write-Host "  3) 在 WorkBuddy 里当插件用：对话中说“把 xx.docx 转成 pdf”或“给这个 PDF 加水印”"
Write-Host ""
