# 为当前用户安装「Excel 聚光灯 (中文增强版)」COM 加载项（无需管理员权限）
# 自动兼容 Office 2010 ~ 2024 / Microsoft 365 的 32 位与 64 位桌面版 Excel
param(
    [string]$Dll = (Join-Path $PSScriptRoot '..\bin\XdExcelSpotlight.dll')
)
$ErrorActionPreference = 'Stop'

if (-not (Test-Path $Dll)) {
    throw "未找到 DLL 文件: $Dll，请先运行 build.ps1 编译"
}

$installDir = Join-Path $env:LOCALAPPDATA 'Programs\XdExcelSpotlight'
$targetDll  = Join-Path $installDir 'XdExcelSpotlight.dll'
$clsid      = '{9A4F6B21-7D38-4E12-B5C9-3F81A2E4C601}'
$progId     = 'XdExcelSpotlight.Connect'

if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    Write-Output '提示：检测到 Excel 正在运行，请先关闭 Excel 后再重新打开以加载插件。'
}

New-Item -ItemType Directory -Force $installDir | Out-Null

# 清理上一次热升级遗留的旧版备份 DLL（若未被占用）
Get-ChildItem $installDir -Filter 'XdExcelSpotlight.old.*.dll' -ErrorAction SilentlyContinue | ForEach-Object {
    Remove-Item $_.FullName -Force -ErrorAction SilentlyContinue
}

# 若 Excel 正在运行并锁定旧 DLL，Windows 允许同目录重命名旧文件再写入新版，无需强关 Excel
if (Test-Path $targetDll) {
    try {
        Copy-Item $Dll $targetDll -Force -ErrorAction Stop
    } catch [System.IO.IOException] {
        $backupName = "XdExcelSpotlight.old.$([DateTime]::Now.ToString('yyyyMMddHHmmss')).dll"
        Rename-Item $targetDll $backupName -Force
        Copy-Item $Dll $targetDll -Force
        Write-Output "旧版 DLL 正在被运行中的 Excel 使用，已热替换为新版（重启 Excel 后生效）。"
    }
} else {
    Copy-Item $Dll $targetDll -Force
}
Unblock-File $targetDll -ErrorAction SilentlyContinue

$asmFullName = [Reflection.AssemblyName]::GetAssemblyName($targetDll).FullName
$codeBase    = ([Uri]$targetDll).AbsoluteUri

function Register-ComClsid([string]$clsidBasePath) {
    $clsKey = Join-Path $clsidBasePath $clsid
    New-Item "$clsKey\InprocServer32" -Force | Out-Null
    Set-ItemProperty "$clsKey\InprocServer32" '(default)' 'mscoree.dll'
    Set-ItemProperty "$clsKey\InprocServer32" 'ThreadingModel' 'Both'
    Set-ItemProperty "$clsKey\InprocServer32" 'Class' 'XdExcelSpotlight.Connect'
    Set-ItemProperty "$clsKey\InprocServer32" 'Assembly' $asmFullName
    Set-ItemProperty "$clsKey\InprocServer32" 'RuntimeVersion' 'v4.0.30319'
    Set-ItemProperty "$clsKey\InprocServer32" 'CodeBase' $codeBase

    New-Item "$clsKey\ProgId" -Force | Out-Null
    Set-ItemProperty "$clsKey\ProgId" '(default)' $progId
}

# 1. 原生架构 CLSID 注册（64 位系统对应 64 位 Excel；32 位系统对应 32 位 Excel）
Register-ComClsid 'HKCU:\Software\Classes\CLSID'

# 2. 若当前为 64 位 Windows，额外写入 WOW6432Node 以兼容 32 位 Excel（如 Office 2010/2013/2016 32位）
if ([Environment]::Is64BitOperatingSystem) {
    Register-ComClsid 'HKCU:\Software\Classes\WOW6432Node\CLSID'
    New-Item "HKCU:\Software\Classes\WOW6432Node\$progId\CLSID" -Force | Out-Null
    Set-ItemProperty "HKCU:\Software\Classes\WOW6432Node\$progId\CLSID" '(default)' $clsid
}

# 3. ProgID 映射
New-Item "HKCU:\Software\Classes\$progId\CLSID" -Force | Out-Null
Set-ItemProperty "HKCU:\Software\Classes\$progId\CLSID" '(default)' $clsid

# 4. Excel 加载项注册（HKCU\Software\Microsoft\Office 不受 WOW64 重定向，32/64 位 Excel 共用）
$addinKey = "HKCU:\Software\Microsoft\Office\Excel\Addins\$progId"
New-Item $addinKey -Force | Out-Null
Set-ItemProperty $addinKey 'FriendlyName' 'Excel 聚光灯 (中文增强版)'
Set-ItemProperty $addinKey 'Description' '透明浮层聚光灯：支持常亮聚光、搜索聚光、自定义颜色、透明度、高亮方式与焦点边框（兼容 Office 2010~2024 32/64位）'
New-ItemProperty $addinKey 'LoadBehavior' -Value 3 -PropertyType DWord -Force | Out-Null

Write-Output "安装成功: $targetDll"
Write-Output "Assembly: $asmFullName"
Write-Output "32/64位双兼容注册: $([Environment]::Is64BitOperatingSystem)"
Write-Output "LoadBehavior: $((Get-ItemProperty $addinKey).LoadBehavior)"
Write-Output '请重启 Excel，在顶部「视图」选项卡中即可看到「聚光灯」中文菜单！'
