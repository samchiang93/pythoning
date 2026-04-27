$ErrorActionPreference = "Stop"

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  公文格式修正工具 - Windows构建脚本" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

$projectDir = Split-Path -Parent $MyInvocation.MyCommand.Path
Set-Location $projectDir

Write-Host "[1/4] 检查Python环境..." -ForegroundColor Yellow
$pythonCmd = $null
foreach ($cmd in @("python", "python3", "py")) {
    try {
        $version = & $cmd --version 2>&1
        if ($version -match "3\.(\d+)") {
            $minor = [int]$Matches[1]
            if ($minor -ge 8) {
                $pythonCmd = $cmd
                Write-Host "  找到Python: $version" -ForegroundColor Green
                break
            }
        }
    } catch {}
}
if (-not $pythonCmd) {
    Write-Host "  未找到Python 3.8+，请先安装Python" -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "[2/4] 安装依赖..." -ForegroundColor Yellow
& $pythonCmd -m pip install --upgrade pip -q
& $pythonCmd -m pip install -r requirements_gui.txt -q
if ($LASTEXITCODE -ne 0) {
    Write-Host "  依赖安装失败" -ForegroundColor Red
    exit 1
}
Write-Host "  依赖安装完成" -ForegroundColor Green

Write-Host ""
Write-Host "[3/4] 使用PyInstaller构建..." -ForegroundColor Yellow
& $pythonCmd -m PyInstaller build_windows.spec --clean --noconfirm
if ($LASTEXITCODE -ne 0) {
    Write-Host "  PyInstaller构建失败" -ForegroundColor Red
    exit 1
}
Write-Host "  PyInstaller构建完成" -ForegroundColor Green

Write-Host ""
Write-Host "[4/4] 检查构建结果..." -ForegroundColor Yellow
$distDir = Join-Path $projectDir "dist\公文格式修正工具"
$exePath = Join-Path $distDir "公文格式修正工具.exe"
if (Test-Path $exePath) {
    Write-Host "  构建成功！" -ForegroundColor Green
    Write-Host ""
    Write-Host "  可执行文件: $exePath" -ForegroundColor White
    Write-Host "  分发目录:   $distDir" -ForegroundColor White
    Write-Host ""
    Write-Host "  你可以将 dist\公文格式修正工具 整个目录打包为ZIP分发" -ForegroundColor White
    Write-Host "  或使用Inno Setup制作安装包 (运行 build_installer.ps1)" -ForegroundColor White
} else {
    Write-Host "  未找到生成的exe文件，构建可能失败" -ForegroundColor Red
    exit 1
}

Write-Host ""
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  构建完成！" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
