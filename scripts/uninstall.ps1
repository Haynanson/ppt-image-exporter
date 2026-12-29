param(
    [switch]$Silent
)

$ErrorActionPreference = "SilentlyContinue"

$InstallDir = Join-Path $env:LOCALAPPDATA "PPTImageExporter"
$Guid       = "{B9E3D721-5A4C-48F2-8D1E-9F2B7C6A3E02}"
$ProgId     = "PPTImageExporter.Connect"

foreach ($key in @(
    "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$ProgId",
    "HKCU:\Software\Classes\$ProgId",
    "HKCU:\Software\Classes\CLSID\$Guid",
    "HKCU:\Software\Classes\WOW6432Node\CLSID\$Guid"
)) {
    if (Test-Path $key) {
        Remove-Item -Path $key -Recurse -Force
    }
}

if (Test-Path $InstallDir) {
    Remove-Item -Path $InstallDir -Recurse -Force
}

if (-not $Silent) {
    Write-Host "已干净卸载「图片型 PPT 导出插件」，请重启 PowerPoint。" -ForegroundColor Green
}
