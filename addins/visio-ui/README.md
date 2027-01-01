# OfficeGit Visio 加载项

Windows 桌面 Visio，.NET Framework 4.8，无外部 NuGet 或 Office PIA。顶部 OfficeGit Ribbon 含六组中文命令，通过 Visio 原生 Anchor Bar 在当前绘图窗口右侧打开「OfficeGit 提交图」。

## 编译

在本目录执行 PowerShell 命令：

```powershell
New-Item -ItemType Directory -Force bin | Out-Null
$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
& $csc /nologo /target:library /warnaserror /warn:4 /platform:anycpu /langversion:5 /codepage:65001 /out:bin\OfficeGit.VisioAddin.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Microsoft.CSharp.dll /r:System.Web.Extensions.dll Connect.cs HistoryPaneControl.cs OfficeGitBridge.cs ServeHost.cs
```

## 部署限制

`register.ps1` / `unregister.ps1` 使用 Windows PowerShell 5.1，指定 `-VisioArchitecture x64` 或 `x86`，支持 `-WhatIf`。编译不执行脚本。脚本仅操作以下两个注册表子树：

- `HKCU\Software\Microsoft\Visio\Addins\OfficeGit.VisioAddin`
- `HKCU\Software\Classes\CLSID\{50F7950E-99C1-4C9B-A951-D79443646792}`

这两个子树不包含标准 COM 的 ProgID → CLSID 正向映射，且指定的 Visio 发现键名与类的 ProgID `OfficeGit.VisioAddin.Connect` 不同。脚本因此不是干净系统上的完整安装方案；不能假定 Visio 能自动发现并激活加载项。补齐注册需另行授权。未进行真实宿主注册或联调。

## 嵌入式提交图

- 将支持 `serve` 的 `officegit.exe` 加入 Visio 进程的 `PATH`，或通过 `OFFICEGIT_BIN` 指定绝对路径。后台服务由窗格持有，仅在回环随机端口提供提交图；关闭窗格宿主或卸载加载项时清理。
- 安装 Edge WebView2 Runtime，并将匹配版本的 .NET Framework 版 `Microsoft.Web.WebView2.Core.dll`、`Microsoft.Web.WebView2.WinForms.dll` 和匹配 Visio 位数的 `WebView2Loader.dll` 放在加载项旁。托管程序集通过反射加载，不是编译依赖。
- 缺少 WebView2 或服务不可用时，使用同一窗格内的 WinForms 状态、分支、提交和历史视图；不启动外部浏览器。
- 文档上下文来自 Visio `ActiveDocument.FullName` 与 `Saved`。提交图操作针对磁盘上的文档版本，不调用 Visio 保存；请先保存绘图。WinForms 提交额外检查 `Saved`。
