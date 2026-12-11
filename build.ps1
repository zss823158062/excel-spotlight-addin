# 零依赖构建脚本：直接使用 Windows 自带 .NET Framework 4.8 编译器 (csc.exe) 编译插件 DLL
$ErrorActionPreference = 'Stop'

$root = $PSScriptRoot
$outDir = Join-Path $root 'bin'
$outDll = Join-Path $outDir 'XdExcelSpotlight.dll'

$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path $csc)) {
    $csc = 'C:\Windows\Microsoft.NET\Framework\v4.0.30319\csc.exe'
}
if (-not (Test-Path $csc)) {
    throw '未找到 .NET Framework 4.x 编译器 (csc.exe)'
}

$excelInterop = Get-ChildItem 'C:\Windows\assembly\GAC_MSIL\Microsoft.Office.Interop.Excel' -Recurse -Filter 'Microsoft.Office.Interop.Excel.dll' -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName
$officeDll    = Get-ChildItem 'C:\Windows\assembly\GAC_MSIL\office' -Recurse -Filter 'OFFICE.DLL' -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName
$stdoleDll    = Get-ChildItem 'C:\Windows\assembly\GAC\stdole' -Recurse -Filter 'stdole.dll' -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName

if (-not $excelInterop) { throw '未在 GAC 中找到 Microsoft.Office.Interop.Excel.dll' }
if (-not $officeDll)    { throw '未在 GAC 中找到 OFFICE.DLL' }
if (-not $stdoleDll)    { throw '未在 GAC 中找到 stdole.dll' }

New-Item -ItemType Directory -Force $outDir | Out-Null

$sources = Get-ChildItem (Join-Path $root 'src') -Filter '*.cs' | Select-Object -ExpandProperty FullName

# Use /link (NoPIA / Embed Interop Types) so the compiled DLL has zero dependency
# on a specific Office PIA version (works across Office 2010 / 2013 / 2016 / 2019 / 2021 / 2024 / 365)
$argsList = @(
    '/nologo',
    '/target:library',
    '/platform:anycpu',
    '/optimize+',
    '/utf8output',
    "/out:$outDll",
    '/r:System.dll',
    '/r:System.Drawing.dll',
    '/r:System.Windows.Forms.dll',
    "/l:$excelInterop",
    "/l:$officeDll",
    "/l:$stdoleDll"
) + $sources

Write-Output "Using compiler: $csc"
Write-Output "Output: $outDll"

& $csc @argsList
if ($LASTEXITCODE -ne 0) {
    throw "编译失败，退出码: $LASTEXITCODE"
}

$item = Get-Item $outDll
Write-Output "Build succeeded: $($item.FullName) ($($item.Length) bytes)"
