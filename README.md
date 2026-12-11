# Excel 聚光灯 (中文增强版)

基于纯 C# + Win32 透明分层窗口（`UpdateLayeredWindow` + `WS_EX_TRANSPARENT`）实现的 Microsoft Excel 桌面端聚光灯插件。

## 支持范围与环境要求

### 支持环境（全版本 + 32/64 位通吃）
- **Excel 版本**：Windows 桌面版 **Office 2010 / 2013 / 2016 / 2019 / 2021 / LTSC 2024 / Microsoft 365**（**32 位与 64 位均兼容**）。
  - 编译采用 **NoPIA（`/link:` 嵌入互操作类型）**，零外部 Office PIA / GAC 版本依赖，同时适配精简版与 Click-to-Run Office。
  - 同时兼容 **Excel 2010（MDI 多文档子窗口）** 与 **Excel 2013+（SDI 独立窗口）**。
  - 安装脚本在 64 位系统上自动写入标准 `CLSID` 与 `WOW6432Node\CLSID` 双注册表项，32/64 位 Excel 开箱即用。
- **操作系统**：Windows 10 / Windows 11 / Windows Server 2016+（系统自带 .NET Framework 4.8，免装运行库）；Windows 7 / 8 需已安装 .NET Framework 4.5 及以上。
- **运行权限**：默认当前用户级安装，无需管理员权限（若以管理员身份提权运行 Excel，当前用户 COM 注册会被忽略，需改用普通权限打开 Excel 或注册至 `HKLM`）。

### 不支持的环境
- **WPS 表格**（WPS 已内置“阅读模式”，无需本插件）
- **macOS 版 Excel** / **网页版 Excel Online**（依赖 Windows 分层窗口 API）
- **Office 2007 及更早版本**（不支持 `2009/07` Ribbon 菜单规范）

## 功能特点

- **全中文菜单**：直接集成在 Excel 顶部 **「视图」→「聚光灯」** 分组，带动态矢量图标。
- **常亮聚光**：点击任意单元格，实时十字高亮整行与整列（再点关闭）。
- **搜索聚光**：仅在打开「查找和替换」（`Ctrl+F` / `Ctrl+H`）窗口时自动高亮定位查找结果，关闭即隐藏。
- **自定义颜色**：内置 6 种护眼配色（天空蓝、薄荷绿、暖阳黄、淡雅紫、玫瑰粉、商务灰），并支持打开系统调色板任意取色；菜单图标颜色实时联动。
- **精细化调节**：支持 4 档透明度（14% / 22% / 34% / 46%）、高亮方向（十字行列 / 仅行 / 仅列）、焦点单元格边框开关；配置自动记忆。
- **零污染、不丢撤销**：绝不改动单元格背景色或条件格式，不触发文件未保存提示，完整保留 `Ctrl+Z` 撤销历史；完美支持冻结窗格、拆分窗口、合并单元格与多窗口。

## 编译与安装（无需安装 Visual Studio 或 .NET SDK）

```powershell
# 1. 编译 DLL（使用系统自带 .NET 4.8 csc.exe）
powershell.exe -ExecutionPolicy Bypass -File .\build.ps1

# 2. 当前用户级安装（无需管理员权限）
powershell.exe -ExecutionPolicy Bypass -File .\install\Install-User.ps1

# 3. 卸载
powershell.exe -ExecutionPolicy Bypass -File .\install\Uninstall-User.ps1
```

## 配置文件与日志位置
- 配置：`%LOCALAPPDATA%\XdExcelSpotlight\config.ini`
- 日志：`%LOCALAPPDATA%\XdExcelSpotlight\spotlight.log`
