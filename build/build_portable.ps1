$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent $PSScriptRoot
Set-Location $Root

Write-Host "=== 1. 运行自动化测试 ===" -ForegroundColor Cyan
& "$Root\.venv\Scripts\pytest.exe" tests/ -v
if ($LASTEXITCODE -ne 0) {
    throw "自动化测试未通过，已终止打包。"
}

Write-Host "=== 2. 使用 PyInstaller 构建离线绿色免安装包 ===" -ForegroundColor Cyan
& "$Root\.venv\Scripts\pyinstaller.exe" --noconfirm --clean "$Root\build\docbridge.spec"
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller 打包失败。"
}

$DistDir = Join-Path $Root "dist\DocBridge"
Copy-Item "$Root\README.md" (Join-Path $DistDir "使用说明.txt") -Force

Write-Host "=== 打包完成 ===" -ForegroundColor Green
Write-Host "离线绿色包目录：$DistDir"
Write-Host "可直接将整个 DocBridge 文件夹拷贝到其他无网 Windows 电脑，双击 DocBridge.exe 运行。"
