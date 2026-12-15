# 一键构建：Nuitka 打包 + Inno Setup 生成安装包（输出到 released/）
# 用法：powershell -ExecutionPolicy Bypass -File packaging\build.ps1
param(
    [string]$Version = "1.0.0"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

$buildDir = Join-Path $root "build"
$releaseDir = Join-Path $root "released"
$iconPath = Join-Path $buildDir "app.ico"
New-Item -ItemType Directory -Force $buildDir | Out-Null
New-Item -ItemType Directory -Force $releaseDir | Out-Null

Write-Host "==> 生成图标"
$env:QT_QPA_PLATFORM = "offscreen"
python packaging\make_icon.py $iconPath
if ($LASTEXITCODE -ne 0) { throw "图标生成失败" }

Write-Host "==> Nuitka 打包（约需数分钟）"
$nuitkaArgs = @(
    "-m", "nuitka",
    "--standalone",
    "--enable-plugin=pyqt6",
    "--windows-console-mode=disable",
    "--assume-yes-for-downloads",
    "--jobs=3",
    "--output-dir=$buildDir",
    "--output-filename=WpsBitableSync.exe",
    "--windows-icon-from-ico=$iconPath",
    "--company-name=WpsBitableSync",
    "--product-name=多维表格同步助手 by 春风予LU",
    "--file-description=多维表格同步助手 by 春风予LU",
    "--file-version=$Version.0",
    "--product-version=$Version.0",
    "--include-data-files=airscript/source_export.js=airscript/source_export.js",
    "--include-data-files=airscript/target_write.js=airscript/target_write.js",
    "--include-package=openpyxl",
    "--include-package=PIL",
    "--include-package-data=openpyxl",
    "gui.py"
)
python @nuitkaArgs
if ($LASTEXITCODE -ne 0) { throw "Nuitka 打包失败" }

$dist = Get-ChildItem $buildDir -Directory | Where-Object { $_.Name -like "*.dist" } |
    Sort-Object LastWriteTime -Descending | Select-Object -First 1
if (-not $dist) { throw "未找到 Nuitka 输出目录（*.dist）" }
Write-Host "==> 程序目录：$($dist.FullName)"

Write-Host "==> Inno Setup 生成安装包"
$isccCandidates = @(
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe",
    (Join-Path $env:LOCALAPPDATA "Programs\Inno Setup 6\ISCC.exe")
)
$iscc = $isccCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $iscc) { throw "未找到 Inno Setup 6 的 ISCC.exe，请先安装 Inno Setup 6" }

& $iscc "/DMyAppVersion=$Version" "/DDistDir=$($dist.FullName)" "/DMyIcon=$iconPath" "packaging\wps-bitable-sync.iss"
if ($LASTEXITCODE -ne 0) { throw "Inno Setup 编译失败" }

$installer = Get-ChildItem $releaseDir -Filter "WpsBitableSync-Setup-*.exe" |
    Sort-Object LastWriteTime -Descending | Select-Object -First 1
if (-not $installer) { throw "未生成安装包" }
Write-Host "==> 完成：$($installer.FullName)"
