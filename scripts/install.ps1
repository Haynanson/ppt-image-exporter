param(
    [ValidateSet("Auto", "OKPlus", "Standalone")]
    [string]$Mode = "Auto",
    [switch]$Silent
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Xml.Linq

$RepoRoot   = Split-Path -Parent $PSScriptRoot
$InstallDir = Join-Path $env:LOCALAPPDATA "PPTImageExporter"
$TargetDll  = Join-Path $InstallDir "PPTImageExporter.dll"

$Guid       = "{B9E3D721-5A4C-48F2-8D1E-9F2B7C6A3E02}"
$ProgId     = "PPTImageExporter.Connect"
$OldGuid    = "{A7F4C812-3D5E-49B1-9E2A-8C1F4B6D2E01}"
$OldProgId  = "PPT4KImageTools.Connect"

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

# 2. Clean up legacy PPT4KImageTools if present
foreach ($oldKey in @(
    "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$OldProgId",
    "HKCU:\Software\Classes\$OldProgId",
    "HKCU:\Software\Classes\CLSID\$OldGuid",
    "HKCU:\Software\Classes\WOW6432Node\CLSID\$OldGuid"
)) {
    if (Test-Path $oldKey) {
        Remove-Item -Path $oldKey -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# 3. Copy DLL to stable user-local folder
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
try {
    Copy-Item -Path $SourceDll -Destination $TargetDll -Force
} catch {
    throw "无法写入 $TargetDll，请先关闭 PowerPoint 后重试。详细错误：$($_.Exception.Message)"
}

# 4. Register COM Add-in in HKCU (both 64-bit & 32-bit views, no admin required)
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
Set-ItemProperty -Path $addinKey -Name "Description"     -Value "支持整份/指定页无损导出为高清图片型PPT (1080P~4K)"
Set-ItemProperty -Path $addinKey -Name "LoadBehavior"    -Value 3 -Type DWord
Set-ItemProperty -Path $addinKey -Name "CommandLineSafe" -Value 0 -Type DWord

# 5. Detect OKPlus and configure PowerPoint.officeUI dynamically
$hasOKPlus = (Test-Path "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\Slibe.OKPlus") -or
             (Test-Path "HKLM:\Software\Microsoft\Office\PowerPoint\Addins\Slibe.OKPlus")

$useOKPlus = $false
if ($Mode -eq "OKPlus") {
    $useOKPlus = $true
} elseif ($Mode -eq "Standalone") {
    $useOKPlus = $false
} else {
    if ($hasOKPlus) {
        if ($Silent) {
            $useOKPlus = $true
        } else {
            Write-Host ""
            Write-Host "检测到本机已安装 OKPlus (OKP 15) 插件，请选择按钮显示位置：" -ForegroundColor Cyan
            Write-Host "  [1] 融入 OKP 15 工具面板（推荐，直接按回车）"
            Write-Host "  [2] 独立显示为「图片型PPT」选项卡"
            $choice = Read-Host "请输入 1 或 2"
            $useOKPlus = ($choice -ne "2")
        }
    } else {
        $useOKPlus = $false
    }
}

$officeDir = Join-Path $env:LOCALAPPDATA "Microsoft\Office"
New-Item -ItemType Directory -Force -Path $officeDir | Out-Null
$officeUi  = Join-Path $officeDir "PowerPoint.officeUI"
$backupUi  = Join-Path $InstallDir "PowerPoint.officeUI.backup"

if ((Test-Path $officeUi) -and -not (Test-Path $backupUi)) {
    Copy-Item -Path $officeUi -Destination $backupUi -Force
}

$nsMso = [System.Xml.Linq.XNamespace]"http://schemas.microsoft.com/office/2009/07/customui"
if (Test-Path $officeUi) {
    try {
        $doc = [System.Xml.Linq.XDocument]::Load($officeUi)
    } catch {
        $doc = [System.Xml.Linq.XDocument]::Parse('<mso:customUI xmlns:mso="http://schemas.microsoft.com/office/2009/07/customui"><mso:ribbon><mso:qat/><mso:tabs/></mso:ribbon></mso:customUI>')
    }
} else {
    $doc = [System.Xml.Linq.XDocument]::Parse('<mso:customUI xmlns:mso="http://schemas.microsoft.com/office/2009/07/customui"><mso:ribbon><mso:qat/><mso:tabs/></mso:ribbon></mso:customUI>')
}

$root = $doc.Root
$ribbon = $root.Element($nsMso + "ribbon")
if ($null -eq $ribbon) {
    $ribbon = New-Object System.Xml.Linq.XElement ($nsMso + "ribbon")
    $root.Add($ribbon)
}
$tabs = $ribbon.Element($nsMso + "tabs")
if ($null -eq $tabs) {
    $tabs = New-Object System.Xml.Linq.XElement ($nsMso + "tabs")
    $ribbon.Add($tabs)
}

function Get-OrAddXmlnsPrefix([System.Xml.Linq.XElement]$el, [string]$uri, [string]$preferredPrefix) {
    foreach ($attr in $el.Attributes()) {
        if ($attr.IsNamespaceDeclaration -and $attr.Value -eq $uri) {
            return $attr.Name.LocalName
        }
    }
    $prefix = $preferredPrefix
    $n = 1
    while ($null -ne $el.Attribute([System.Xml.Linq.XNamespace]::Xmlns + $prefix)) {
        $prefix = "$preferredPrefix$n"
        $n++
    }
    $el.SetAttributeValue([System.Xml.Linq.XNamespace]::Xmlns + $prefix, $uri)
    return $prefix
}

function Remove-ToolNodes([System.Xml.Linq.XElement]$rootEl, [System.Xml.Linq.XElement]$tabsEl) {
    $nsMap = @{}
    foreach ($attr in $rootEl.Attributes()) {
        if ($attr.IsNamespaceDeclaration) {
            $nsMap[$attr.Name.LocalName] = $attr.Value
        }
    }
    $targetUris = @("PPT4KImageTools.Connect", "PPTImageExporter.Connect")

    # Remove our custom groups inside any tab
    $groupsToRemove = @()
    foreach ($grp in @($tabsEl.Descendants($nsMso + "group"))) {
        $gid = [string]$grp.Attribute("id")
        if ($gid -eq "mso_c1.4KImgPPT" -or $gid -eq "mso_c1.PPTImgExp") {
            $groupsToRemove += $grp
            continue
        }
        $gidQ = [string]$grp.Attribute("idQ")
        if ($gidQ -match "^([^:]+):") {
            $p = $Matches[1]
            if ($nsMap.ContainsKey($p) -and ($targetUris -contains $nsMap[$p])) {
                $groupsToRemove += $grp
            }
        }
    }
    foreach ($g in $groupsToRemove) { $g.Remove() }

    # Remove hidden host tab entries for our add-ins, and any empty Slibe.OKPlus tab we previously added
    $tabsToRemove = @()
    foreach ($tb in @($tabsEl.Elements($nsMso + "tab"))) {
        $tidQ = [string]$tb.Attribute("idQ")
        if ($tidQ -match "^([^:]+):(.+)$") {
            $p = $Matches[1]
            if ($nsMap.ContainsKey($p) -and ($targetUris -contains $nsMap[$p])) {
                $tabsToRemove += $tb
            } elseif ($nsMap.ContainsKey($p) -and $nsMap[$p] -eq "Slibe.OKPlus" -and -not $tb.HasElements -and $null -eq $tb.Attribute("visible")) {
                $tabsToRemove += $tb
            }
        }
    }
    foreach ($t in $tabsToRemove) { $t.Remove() }
}

Remove-ToolNodes $root $tabs

if ($useOKPlus) {
    $pOkp = Get-OrAddXmlnsPrefix $root "Slibe.OKPlus" "xokp"
    $pImg = Get-OrAddXmlnsPrefix $root $ProgId "ximg"

    $okpTab = $null
    foreach ($tb in $tabs.Elements($nsMso + "tab")) {
        if ([string]$tb.Attribute("idQ") -eq "$pOkp`:tab1") {
            $okpTab = $tb
            break
        }
    }
    if ($null -eq $okpTab) {
        $okpTab = New-Object System.Xml.Linq.XElement ($nsMso + "tab")
        $okpTab.SetAttributeValue("idQ", "$pOkp`:tab1")
        $tabs.Add($okpTab)
    }

    $grp = New-Object System.Xml.Linq.XElement ($nsMso + "group")
    $grp.SetAttributeValue("id", "mso_c1.PPTImgExp")
    $grp.SetAttributeValue("label", "输出组")
    $grp.SetAttributeValue("autoScale", "true")

    $ctrl = New-Object System.Xml.Linq.XElement ($nsMso + "control")
    $ctrl.SetAttributeValue("idQ", "$pImg`:splitImgPptExport")
    $ctrl.SetAttributeValue("visible", "true")
    $grp.Add($ctrl)
    $okpTab.Add($grp)

    $hostTab = New-Object System.Xml.Linq.XElement ($nsMso + "tab")
    $hostTab.SetAttributeValue("idQ", "$pImg`:tabImgPptExport")
    $hostTab.SetAttributeValue("visible", "false")
    $tabs.Add($hostTab)
}

# Save PowerPoint.officeUI (UTF-8 without BOM, compact)
$xmlOut = $doc.ToString([System.Xml.Linq.SaveOptions]::DisableFormatting)
[System.IO.File]::WriteAllText($officeUi, $xmlOut, (New-Object System.Text.UTF8Encoding($false)))

Write-Host ""
Write-Host "==========================================" -ForegroundColor Green
Write-Host "  图片型 PPT 导出插件安装成功！" -ForegroundColor Green
Write-Host "==========================================" -ForegroundColor Green
if ($useOKPlus) {
    Write-Host "按钮位置：PowerPoint -> 【OKP 15】最右侧 -> 【输出组】-> 【图片型PPT】" -ForegroundColor White
} else {
    Write-Host "按钮位置：PowerPoint 顶部菜单栏 -> 【图片型PPT】选项卡" -ForegroundColor White
}
Write-Host "插件目录：$InstallDir" -ForegroundColor Gray
Write-Host "请重启 PowerPoint 后即可使用！" -ForegroundColor Yellow
