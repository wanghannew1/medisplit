# uv-run.ps1 - 一键:安装 uv → 同步依赖(清华镜像) → 启动主程序
# 用法:在资源管理器右键 → “使用 PowerShell 运行” 本脚本,或直接执行 .\uv-run.ps1
$ErrorActionPreference = 'Stop'
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
Push-Location $scriptDir | Out-Null

$pyScript  = "XFormz_zlh_v7.py"
$uvInstall = "https://astral.sh/uv/install.ps1"

Write-Host "========================================" -ForegroundColor Cyan
Write-Host "  medisplit 一键运行脚本" -ForegroundColor Cyan
Write-Host "  工作目录: $scriptDir" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan

# 1. 确保 uv 已安装(没有就自动装)
$uvCmd = Get-Command uv 2>$null
if ($uvCmd) {
    Write-Host "[1/3] uv 已安装。" -ForegroundColor Green
} else {
    Write-Host "`n[1/3] 未检测到 uv，正在自动安装..." -ForegroundColor Yellow
    try {
        iex (iwr $uvInstall -UseBasicParsing)
    } catch {
        Write-Host "uv 安装失败：$_" -ForegroundColor Red
        Write-Host "可参考 https://uv.doczh.com/getting-started/installation/ 手动安装后重试。" -ForegroundColor Yellow
        exit 1
    }
    # 刷新当前会话 PATH,使本次运行可直接使用 uv
    $userPath = [Environment]::GetEnvironmentVariable('PATH', 'User')
    $machinePath = [Environment]::GetEnvironmentVariable('PATH', 'Machine')
    $env:PATH = "$userPath;$machinePath"
    if (-not (Get-Command uv -ErrorAction SilentlyContinue)) {
        Write-Host "uv 安装后仍未生效，请重新打开 PowerShell 后再运行本脚本。" -ForegroundColor Red
        exit 1
    }
    Write-Host "uv 安装完成。" -ForegroundColor Green
}

# 2. 一键同步依赖(读 pyproject.toml + uv.lock,自动创建 .venv,清华镜像加速)
Write-Host "`n[2/3] 正在同步依赖包（清华镜像加速，首次运行需下载，请耐心等待）..." -ForegroundColor Yellow
uv sync
if ($LASTEXITCODE -ne 0) {
    Write-Host "依赖安装失败，请检查网络后重试。" -ForegroundColor Red
    Pop-Location | Out-Null
    exit 1
}
Write-Host "依赖就绪。" -ForegroundColor Green

# 3. 运行主程序
Write-Host "`n[3/3] 正在启动 $pyScript ..." -ForegroundColor Cyan
uv run .\$pyScript

Pop-Location | Out-Null
