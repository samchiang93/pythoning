$ErrorActionPreference = "Stop"

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  公文格式修正工具 - Windows安装包构建" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

$projectDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $projectDir

$distDir = Join-Path $projectDir "dist\公文格式修正工具"
$exePath = Join-Path $distDir "公文格式修正工具.exe"

if (-not (Test-Path $exePath)) {
    Write-Host "[!] 未找到已构建的程序，先执行构建..." -ForegroundColor Yellow
    & powershell -ExecutionPolicy Bypass -File (Join-Path $projectDir "build_windows.ps1")
    if ($LASTEXITCODE -ne 0) {
        Write-Host "  构建失败，无法制作安装包" -ForegroundColor Red
        exit 1
    }
}

Write-Host "[*] 查找Inno Setup..." -ForegroundColor Yellow
$isccPaths = @(
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe",
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "${env:ProgramFiles}\Inno Setup 6\ISCC.exe"
)

$iscc = $null
foreach ($p in $isccPaths) {
    if (Test-Path $p) {
        $iscc = $p
        break
    }
}

if (-not $iscc) {
    $iscc = Get-Command ISCC.exe -ErrorAction SilentlyContinue
    if ($iscc) { $iscc = $iscc.Source }
}

if (-not $iscc) {
    Write-Host ""
    Write-Host "  未找到Inno Setup!" -ForegroundColor Red
    Write-Host ""
    Write-Host "  请安装Inno Setup 6:" -ForegroundColor White
    Write-Host "    下载地址: https://jrsoftware.org/isdl.php" -ForegroundColor White
    Write-Host "    或使用 winget:  winget install JRSoftware.InnoSetup" -ForegroundColor White
    Write-Host ""
    Write-Host "  安装后重新运行此脚本" -ForegroundColor White
    exit 1
}

Write-Host "  找到Inno Setup: $iscc" -ForegroundColor Green
Write-Host ""
Write-Host "[*] 开始制作安装包..." -ForegroundColor Yellow

& $iscc (Join-Path $projectDir "installer.iss")
if ($LASTEXITCODE -ne 0) {
    Write-Host "  安装包制作失败" -ForegroundColor Red
    exit 1
}

$outputDir = Join-Path $projectDir "installer_output"
if (Test-Path $outputDir) {
    $installer = Get-ChildItem $outputDir -Filter "*.exe" | Select-Object -First 1
    if ($installer) {
        Write-Host ""
        Write-Host "  安装包制作成功！" -ForegroundColor Green
        Write-Host "  文件路径: $($installer.FullName)" -ForegroundColor White
        $sizeMB = [math]::Round($installer.Length / 1MB, 2)
        Write-Host "  文件大小: ${sizeMB} MB" -ForegroundColor White
    }
}

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  安装包构建完成！" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
