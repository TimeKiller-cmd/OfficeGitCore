# OfficeGit PowerPoint 加载项

面向 Windows 桌面 PowerPoint，目标为 .NET Framework 4.8（AnyCPU）。构建只引用系统程序集，无 NuGet、Office PIA 或 WebView2 编译引用。

## 编译

在本目录打开 PowerShell：

```powershell
New-Item -ItemType Directory -Force bin | Out-Null
$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
& $csc /nologo /target:library /platform:anycpu /langversion:5 /codepage:65001 /warn:4 /warnaserror /out:bin\OfficeGit.PptAddin.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Microsoft.CSharp.dll /r:System.Web.Extensions.dll Connect.cs HistoryPaneControl.cs OfficeGitBridge.cs ServeHost.cs
if ($LASTEXITCODE -ne 0) { throw "csc failed: $LASTEXITCODE" }
```

## 使用

- 顶部 OfficeGit Ribbon 包含「提交与审阅、分支、历史旧版、项目管理、远程协作、设置」六组。按钮在活动演示窗口右侧打开或复用「OfficeGit 提交图」任务窗格。
- 启动 PowerPoint 前，将 OFFICEGIT_BIN 设为支持 serve 的 officegit.exe 的绝对路径，或将其目录加入 PATH。加载项从演示文稿路径向上查找最近的 .officegit。云端 URL 或未保存的新演示文稿需要先保存到可访问的本地文件系统。
- 将同版 .NET Framework WebView2 Core、WinForms 托管 DLL 及与 PowerPoint 位数匹配的 WebView2Loader.dll 放在加载项旁，并安装 Edge WebView2 Runtime。Office16 目录已有适配程序集时也可复用。缺依赖或桥接失败时退回 WinForms 状态、分支、提交和历史视图。
- ServeHost 托管隐藏的本地 officegit serve 进程，通过 127.0.0.1 随机端口加载 embed=pane 提交图。窗格销毁、切换绑定或加载项卸载时释放进程；不启动外部浏览器。
- WinForms 提交前检查 ActivePresentation.Saved 是否为 msoTrue (-1)，仅读取磁盘版本，不调用 PowerPoint 保存。

## 注册限制

两个脚本均不由构建自动执行。仅在获得注册授权后，关闭 PowerPoint，使用 Windows PowerShell 5.1，按 PowerPoint 位数传入 -PowerPointArchitecture x64 或 x86；可使用 -WhatIf 预览。注册时可用 -DllPath 指定固定部署路径。

脚本只操作当前用户的 HKCU\Software\Microsoft\Office\PowerPoint\Addins\OfficeGit.PptAddin 和 HKCU\Software\Classes\CLSID 下的两个本项目类项，不创建或删除顶层 ProgID 映射。**因此脚本不能单独完成干净机器上的标准 COM 激活。** PowerPoint 发现项名 OfficeGit.PptAddin 需要映射到 Connect 的 CLSID；任务窗格工厂使用的 OfficeGit.PptAddin.HistoryPane 也需要映射到窗格类的 CLSID。声明的 Connect ProgID 为 OfficeGit.PptAddin.Connect。相应的顶层 ProgID → CLSID 映射需要由另行授权的部署流程提供；CLSID 下反向的 ProgId 项不能代替它。未运行注册脚本，未验证真实 PowerPoint 宿主加载。
