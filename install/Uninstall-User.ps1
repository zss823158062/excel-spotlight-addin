# 卸载当前用户的「Excel 聚光灯 (中文增强版)」插件（清理 32/64 位全部注册项）
$ErrorActionPreference = 'Stop'

$clsid      = '{9A4F6B21-7D38-4E12-B5C9-3F81A2E4C601}'
$progId     = 'XdExcelSpotlight.Connect'
$installDir = Join-Path $env:LOCALAPPDATA 'Programs\XdExcelSpotlight'

$paths = @(
    "HKCU:\Software\Microsoft\Office\Excel\Addins\$progId",
    "HKCU:\Software\Classes\$progId",
    "HKCU:\Software\Classes\CLSID\$clsid",
    "HKCU:\Software\Classes\WOW6432Node\$progId",
    "HKCU:\Software\Classes\WOW6432Node\CLSID\$clsid"
)

foreach ($p in $paths) {
    if (Test-Path $p) {
        Remove-Item $p -Recurse -Force
        Write-Output "已移除注册表项: $p"
    }
}

if (Test-Path $installDir) {
    Remove-Item $installDir -Recurse -Force -ErrorAction SilentlyContinue
    Write-Output "已移除安装目录: $installDir"
}

Write-Output '卸载完成，请重启 Excel。'
