param(
    [switch]$Silent
)

$ErrorActionPreference = "SilentlyContinue"
Add-Type -AssemblyName System.Xml.Linq

$InstallDir = Join-Path $env:LOCALAPPDATA "PPTImageExporter"
$Guid       = "{B9E3D721-5A4C-48F2-8D1E-9F2B7C6A3E02}"
$ProgId     = "PPTImageExporter.Connect"
$OldGuid    = "{A7F4C812-3D5E-49B1-9E2A-8C1F4B6D2E01}"
$OldProgId  = "PPT4KImageTools.Connect"

foreach ($key in @(
    "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$ProgId",
    "HKCU:\Software\Classes\$ProgId",
    "HKCU:\Software\Classes\CLSID\$Guid",
    "HKCU:\Software\Classes\WOW6432Node\CLSID\$Guid",
    "HKCU:\Software\Microsoft\Office\PowerPoint\Addins\$OldProgId",
    "HKCU:\Software\Classes\$OldProgId",
    "HKCU:\Software\Classes\CLSID\$OldGuid",
    "HKCU:\Software\Classes\WOW6432Node\CLSID\$OldGuid"
)) {
    if (Test-Path $key) {
        Remove-Item -Path $key -Recurse -Force
    }
}

# Cleanly remove only our custom nodes from PowerPoint.officeUI (preserving user's other customizations)
$officeUi = Join-Path $env:LOCALAPPDATA "Microsoft\Office\PowerPoint.officeUI"
if (Test-Path $officeUi) {
    try {
        $nsMso = [System.Xml.Linq.XNamespace]"http://schemas.microsoft.com/office/2009/07/customui"
        $doc = [System.Xml.Linq.XDocument]::Load($officeUi)
        $root = $doc.Root
        $tabs = $root.Element($nsMso + "ribbon").Element($nsMso + "tabs")
        if ($null -ne $tabs) {
            $nsMap = @{}
            foreach ($attr in $root.Attributes()) {
                if ($attr.IsNamespaceDeclaration) { $nsMap[$attr.Name.LocalName] = $attr.Value }
            }
            $targetUris = @($ProgId, $OldProgId)

            foreach ($grp in @($tabs.Descendants($nsMso + "group"))) {
                $gid = [string]$grp.Attribute("id")
                if ($gid -eq "mso_c1.4KImgPPT" -or $gid -eq "mso_c1.PPTImgExp") {
                    $grp.Remove()
                }
            }
            foreach ($tb in @($tabs.Elements($nsMso + "tab"))) {
                $tidQ = [string]$tb.Attribute("idQ")
                if ($tidQ -match "^([^:]+):(.+)$") {
                    $p = $Matches[1]
                    if ($nsMap.ContainsKey($p) -and ($targetUris -contains $nsMap[$p])) {
                        $tb.Remove()
                    } elseif ($nsMap.ContainsKey($p) -and $nsMap[$p] -eq "Slibe.OKPlus" -and -not $tb.HasElements -and $null -eq $tb.Attribute("visible")) {
                        $tb.Remove()
                    }
                }
            }
            $xmlOut = $doc.ToString([System.Xml.Linq.SaveOptions]::DisableFormatting)
            [System.IO.File]::WriteAllText($officeUi, $xmlOut, (New-Object System.Text.UTF8Encoding($false)))
        }
    } catch {}
}

if (Test-Path $InstallDir) {
    Remove-Item -Path $InstallDir -Recurse -Force
}

if (-not $Silent) {
    Write-Host "已干净卸载「图片型 PPT 导出插件」，请重启 PowerPoint。" -ForegroundColor Green
}
