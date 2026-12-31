<#
dsh-origin-local 一键安装脚本（Windows PowerShell 5.1 / PowerShell 7 均可）

作用：
  1. 用 64 位 Python 在你自己的目录建一个 venv
  2. 往 venv 里装 originpro（OriginLab 官方 Python 包）和 numpy
  3. 把 origin_mcp.py 拷到安装目录
  4. 自动改写 cordis.patch.yml 里两处占位路径

用法（在本文件夹内打开 PowerShell）：
    powershell -ExecutionPolicy Bypass -File .\install.ps1

如果自动找不到 Python，可以手动指定：
    powershell -ExecutionPolicy Bypass -File .\install.ps1 -Python "D:\Python311\python.exe"

可选：-InstallDir 指定安装目录（默认 %USERPROFILE%\.dsh-origin）
#>
param(
    [string]$Python = "",
    [string]$InstallDir = (Join-Path $env:USERPROFILE ".dsh-origin")
)

$ErrorActionPreference = "Stop"
$repo = Split-Path -Parent $MyInvocation.MyCommand.Path

function Find-Python {
    param([string]$Explicit)
    if ($Explicit) { return $Explicit }
    foreach ($cand in @("py", "python")) {
        $cmd = Get-Command $cand -ErrorAction SilentlyContinue
        if (-not $cmd) { continue }
        try {
            if ($cand -eq "py") {
                $exe = & py -3 -c "import sys; print(sys.executable)" 2>$null
            }
            else {
                $exe = & $cmd.Source -c "import sys; print(sys.executable)" 2>$null
            }
            if ($exe -and (Test-Path ($exe.Trim()))) { return $exe.Trim() }
        }
        catch { }
    }
    return ""
}

$py = Find-Python -Explicit $Python
if (-not $py -or -not (Test-Path $py)) {
    Write-Host "找不到 Python。请先安装 64 位 Python 3.10-3.12（位数要和 Origin 一致），" -ForegroundColor Red
    Write-Host "然后重试，或用 -Python 指定 python.exe 的路径。" -ForegroundColor Red
    exit 1
}

$bits = (& $py -c "import struct; print(struct.calcsize('P')*8)").Trim()
if ($bits -ne "64") {
    Write-Host "检测到 $bits 位 Python。Origin 是 64 位的，必须用 64 位 Python，请换一个解释器。" -ForegroundColor Red
    exit 1
}
Write-Host "使用 Python: $py"

New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
$venv = Join-Path $InstallDir "venv"
$vpy = Join-Path $venv "Scripts\python.exe"

if (-not (Test-Path $vpy)) {
    Write-Host "创建虚拟环境: $venv"
    & $py -m venv $venv
    if ($LASTEXITCODE -ne 0) { Write-Host "创建 venv 失败" -ForegroundColor Red; exit 1 }
}

Write-Host "安装依赖（originpro、numpy），首次会下载几十 MB ..."
& $vpy -m pip install --disable-pip-version-check -q -r (Join-Path $repo "requirements.txt")
if ($LASTEXITCODE -ne 0) { Write-Host "pip 安装失败" -ForegroundColor Red; exit 1 }

Copy-Item -LiteralPath (Join-Path $repo "origin_mcp.py") -Destination (Join-Path $InstallDir "origin_mcp.py") -Force
Write-Host "已拷贝 origin_mcp.py -> $InstallDir"

$patchPath = Join-Path $repo "cordis.patch.yml"
$text = Get-Content -Raw -Encoding UTF8 $patchPath
$vpyF = $vpy -replace '\\', '/'
$srvF = (Join-Path $InstallDir "origin_mcp.py") -replace '\\', '/'
$placeholder1 = "C:/Users/YOUR_NAME/.dsh-origin/venv/Scripts/python.exe"
$placeholder2 = "C:/Users/YOUR_NAME/.dsh-origin/origin_mcp.py"
if ($text.Contains($placeholder1) -or $text.Contains($placeholder2)) {
    $text = $text.Replace($placeholder1, $vpyF).Replace($placeholder2, $srvF)
    $utf8NoBom = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText($patchPath, $text, $utf8NoBom)
    Write-Host "已把 cordis.patch.yml 的路径填成:"
    Write-Host "  python : $vpyF"
    Write-Host "  server : $srvF"
}
else {
    Write-Host "cordis.patch.yml 里没有占位路径（可能已配置过），未改动。若换过安装目录请手动改那两行。" -ForegroundColor Yellow
}

& $vpy -c "import originpro, numpy; print('originpro import OK')"

Write-Host ""
Write-Host "================ 安装完成 ================" -ForegroundColor Green
Write-Host "接下来两步："
Write-Host "  1. 让 DSH 把这整个文件夹装成插件（把下面这句话发给 DSH 助手）："
Write-Host "       请安装插件：$repo"
Write-Host "     （或在 DSH 插件页面里选择本地文件夹安装）"
Write-Host "  2. 装好后对 DSH 说：用 Origin 画一条正弦曲线"
Write-Host ""
Write-Host "注意：使用前请先关闭手动打开的 Origin；server 自己会拉起一个可见的 Origin 窗口。"
