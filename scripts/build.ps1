param(
    [string]$OutDir = ""
)

$ErrorActionPreference = "Stop"
$RepoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($OutDir)) {
    $OutDir = $RepoRoot
}
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null

$csc = "C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
if (-not (Test-Path $csc)) {
    $csc = "C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe"
}
if (-not (Test-Path $csc)) {
    throw "未找到 .NET Framework 4.x 编译器 (csc.exe)。"
}

$srcFile = Join-Path $RepoRoot "src\PPTImageExporter.cs"
$tplFile = Join-Path $RepoRoot "src\template_blank.pptx"
$outDll  = Join-Path $OutDir "PPTImageExporter.dll"

Write-Host "正在编译 PPTImageExporter.dll (AnyCPU · 零 Office PIA 依赖)..." -ForegroundColor Cyan

& $csc /nologo /target:library /platform:anycpu /optimize+ `
    "/out:$outDll" `
    "/resource:$tplFile,PPTImageExporter.template_blank.pptx" `
    "/r:System.dll" `
    "/r:System.Core.dll" `
    "/r:Microsoft.CSharp.dll" `
    "/r:System.Xml.dll" `
    "/r:System.Xml.Linq.dll" `
    "/r:System.Drawing.dll" `
    "/r:System.Windows.Forms.dll" `
    "/r:System.IO.Compression.dll" `
    "/r:System.IO.Compression.FileSystem.dll" `
    "$srcFile"

if ($LASTEXITCODE -ne 0) {
    throw "编译失败，退出码：$LASTEXITCODE"
}

$fi = Get-Item $outDll
Write-Host ("编译成功：{0} ({1:N1} KB)" -f $fi.FullName, ($fi.Length / 1KB)) -ForegroundColor Green
