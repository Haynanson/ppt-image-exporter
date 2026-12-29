param(
    [switch]$Silent
)

$ErrorActionPreference = "Stop"

$RepoRoot   = Split-Path -Parent $PSScriptRoot
$InstallDir = Join-Path $env:LOCALAPPDATA "PPTImageExporter"
$TargetDll  = Join-Path $InstallDir "PPTImageExporter.dll"

$Guid       = "{B9E3D721-5A4C-48F2-8D1E-9F2B7C6A3E02}"
$ProgId     = "PPTImageExporter.Connect"

# 1. Locate or build DLL
$SourceDll = Join-Path $RepoRoot "PPTImageExporter.dll"
if (-not (Test-Path $SourceDll)) {
    $BuildScript = Join-Path $PSScriptRoot "build.ps1"
    if (Test-Path $BuildScript) {
        & $BuildScript -OutDir $RepoRoot
    }
}
if (-not (Test-Path $SourceDll)) {
    throw "未找到 PPTImageExporter.dll，请先运行 scripts\build.ps1 或确保安装包完整。"
}

# Check running PowerPoint
$pptProcs = Get-Process -Name "POWERPNT" -ErrorAction SilentlyContinue
if ($pptProcs -and -not $Silent) {
    Write-Host "提示：检测到 PowerPoint 正在运行，安装完成后请关闭并重新打开 PowerPoint 以生效。" -ForegroundColor Yellow
}

# 2. Copy DLL to stable user-local folder
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
try {
    Copy-Item -Path $SourceDll -Destination $TargetDll -Force
} catch {
    throw "无法写入 $TargetDll，请先关闭 PowerPoint 后重试。详细错误：$($_.Exception.Message)"
}

# 3. Register COM Add-in in HKCU (both 64-bit & 32-bit views, no admin required)
$asm = [System.Reflection.Assembly]::LoadFrom($TargetDll)
$asmFullName = $asm.FullName
$codeBase = (New-Object System.Uri($TargetDll)).AbsoluteUri

$clsidRoots = @(
    "HKCU:\Software\Classes\CLSID\$Guid",
    "HKCU:\Software\Classes\WOW6432Node\CLSID\$Guid"
)

New-Item -Path "HKCU:\Software\Classes\$ProgId\CLSID" -Force | Out-Null
Set-ItemProperty -Path "HKCU:\Software\Classes\$ProgId" -Name "(default)" -Value $ProgId
Set-ItemProperty -Path "HKCU:\Software\Classes\$ProgId\CLSID" -Name "(default)" -Value $Guid

foreach ($clsidKey in $clsidRoots) {
    $inprocKey  = "$clsidKey\InprocServer32"
    $progIdKey  = "$clsidKey\ProgId"
    $implCatKey = "$clsidKey\Implemented Categories\{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}"

    foreach ($k in @($clsidKey, $inprocKey, $progIdKey, $implCatKey)) {
        New-Item -Path $k -Force | Out-Null
    }
    Set-ItemProperty -Path $clsidKey  -Name "(default)"      -Value $ProgId
    Set-ItemProperty -Path $progIdKey -Name "(default)"      -Value $ProgId
    Set-ItemProperty -Path $inprocKey -Name "(default)"      -Value "mscoree.dll"
    Set-ItemProperty -Path $inprocKey -Name "ThreadingModel" -Value "Both"
    Set-ItemProperty -Path $inprocKey -Name "Class"          -Value $ProgId
    Set-ItemProperty -Path $inprocKey -Name "Assembly"       -Value $asmFullName
    Set-ItemProperty -Path $inprocKey -Name "RuntimeVersion" -Value "v4.0.30319"
    Set-ItemProperty -Path $inprocKey -Name "CodeBase"       -Value $codeBase
}

$addinKey = "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$ProgId"
New-Item -Path $addinKey -Force | Out-Null
Set-ItemProperty -Path $addinKey -Name "FriendlyName"    -Value "图片型PPT导出工具"
Set-ItemProperty -Path $addinKey -Name "Description"     -Value "支持整份或指定页导出为高清图片型PPT (PNG / JPG / TIFF / BMP, 1080P ~ 4K)"
Set-ItemProperty -Path $addinKey -Name "LoadBehavior"    -Value 3 -Type DWord
Set-ItemProperty -Path $addinKey -Name "CommandLineSafe" -Value 0 -Type DWord

if (-not $Silent) {
    Write-Host ""
    Write-Host "==========================================" -ForegroundColor Green
    Write-Host "  图片型 PPT 导出插件安装成功！" -ForegroundColor Green
    Write-Host "==========================================" -ForegroundColor Green
    Write-Host "按钮位置：PowerPoint 顶部菜单栏 -> 【图片型PPT】" -ForegroundColor White
    Write-Host "插件目录：$InstallDir" -ForegroundColor Gray
    Write-Host "请重启 PowerPoint 后即可使用！" -ForegroundColor Yellow
}
