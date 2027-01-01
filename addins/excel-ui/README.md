# OfficeGit Excel 中文侧栏

面向 Windows 桌面 Excel（支持自定义任务窗格的版本）。使用 .NET Framework 4.8 和系统程序集，不需要 NuGet、Office PIA 或联网。

## 离线编译

在本目录执行（本机需安装 .NET Framework 4.8）：

~~~powershell
New-Item -ItemType Directory -Force bin | Out-Null
$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
& $csc /nologo /target:library /platform:anycpu /langversion:5 /codepage:65001 /warn:4 /warnaserror+ /out:bin\OfficeGit.ExcelAddin.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Microsoft.CSharp.dll /r:System.Web.Extensions.dll Connect.cs HistoryPaneControl.cs OfficeGitBridge.cs ServeHost.cs
if ($LASTEXITCODE -ne 0) { throw "编译失败：$LASTEXITCODE" }
~~~

也可使用本机 MSBuild 构建项目文件；该方式需要已安装 .NET Framework 4.8 Targeting Pack。

## Excel 右侧嵌入式提交图

从 Excel 顶部 OfficeGit Ribbon 打开右侧停靠窗格。加载项使用支持 `serve` 的 OfficeGit CLI 和 Edge WebView2 Runtime，在 `127.0.0.1` 随机端口提供提交图，使用网页的 `embed=pane` 布局，不启动外部浏览器。窗口销毁、加载项断开或更换工作簿绑定时关闭相应服务。

部署时将匹配版本的 .NET Framework 版 `Microsoft.Web.WebView2.WinForms.dll`、`Microsoft.Web.WebView2.Core.dll` 和匹配 Excel 位数的 `WebView2Loader.dll` 放在加载项 DLL 旁；如果 Office16 目录已提供这些依赖，可复用。程序集在运行时加载，编译不引用它们。缺少依赖、Runtime 或服务时，退回 WinForms 状态、分支、提交和历史面板；远程操作需要嵌入式提交图或 CLI。

## 离线 COM 验证

离线测试对照本机互操作程序集检查 COM IID、方法顺序、参数/返回封送和 DISPID。x86/x64 探针各运行纯模拟 COM 宿主：三条 Ribbon 回调均经 IDispatch::Invoke 调用；独立模拟 COM 子进程反序列化非空工厂的标准 COM stream，使用 PIA RCW 调用 ICTPFactory.CreateCTP，随后 QI 官方 pane IID 并以 PIA RCW 调用 Title、Width、Visible 和 Delete。父 STA 用 CoWaitForMultipleHandles(COM call dispatch) 等待客户端，处理回调到模拟宿主的 COM RPC。

工作簿提交负例与正例则在可见的离线 WinForms 窗体里调用真实提交按钮的 Button.PerformClick；确认未保存状态不增加 fake Core 调用，已保存状态按 status→commit→status→log 传递合成路径、说明和预期 head。窗口复用及隔离仍经三条 Ribbon Invoke 回归核对。以上只验证合成 COM 对象和合成工作簿，不代表 Office 实际 RCW 或 Excel 宿主行为。

在本目录编译加载项后，使用本机的 Microsoft `Extensibility.dll` 和 Office PIA `office.dll` 运行探针。两者只供验证，加载项本身不引用它们。以下路径以本机全局程序集缓存中的 Office PIA 15.0 为例：

~~~powershell
$extensibility = "$env:windir\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll"
$office = "$env:windir\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL"
$csc = "$env:windir\Microsoft.NET\Framework64\v4.0.30319\csc.exe"
$evidence = 'D:\tools\_scratch\2026-12\officegit-closedloop\tmp\e01-offline-callback-ctpfactory-20261231'
New-Item -ItemType Directory -Force -Path $evidence | Out-Null
$env:TEMP = $evidence
$env:TMP = $evidence
$addin = Join-Path $evidence 'OfficeGit.ExcelAddin.dll'
& $csc /nologo /target:library /platform:anycpu /langversion:5 /codepage:65001 /warn:4 /warnaserror+ /out:$addin /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Microsoft.CSharp.dll /r:System.Web.Extensions.dll Connect.cs HistoryPaneControl.cs OfficeGitBridge.cs ServeHost.cs
if ($LASTEXITCODE -ne 0) { throw "加载项编译失败：$LASTEXITCODE" }
foreach ($arch in @('x86', 'x64')) {
    $probe = Join-Path $evidence "Probe-$arch.exe"
    & $csc /nologo /target:exe "/platform:$arch" /langversion:5 /codepage:65001 /warn:4 /warnaserror+ /out:$probe /r:System.Xml.Linq.dll /r:System.Windows.Forms.dll /r:System.Web.Extensions.dll "/r:$addin" tests\Probe.cs
    if ($LASTEXITCODE -ne 0) { throw "$arch 探针编译失败：$LASTEXITCODE" }
    & $probe $extensibility $office $addin
    if ($LASTEXITCODE -ne 0) { throw "$arch COM 验证失败：$LASTEXITCODE" }
}
~~~

探针输出包括每次 IDispatch::Invoke 的 DISPID、参数数和 HRESULT，以及 factory/pane 官方 IID 的成功/拒绝 QI HRESULT。fake Core 每次调用和 OfficeGitBridge 的子进程捕获结果分别写入独立唯一 JSON 记录文件：先完整写临时文件，再原子改名；父进程仅读已完成记录，避免与 fake child 共享追加文件。每次记录包括参数、PID、原始 stdout/stderr 和 exitCode，探针对照两端结果并检查 JSON 协议。x86 连续运行三个独立合成场景，x64 连续运行十个。COM marshal 临时流、调用记录和探针 EXE 均限制在隔离证据目录。

探针不注册加载项、不启动 Excel、不打开真实工作簿。真实 Office 对象传入、真实 Ribbon 点击和 Excel pane 创建仍缺测，不得据此声称 Excel 宿主验收通过。

## 手动注册与注销

**编译和测试不注册插件。** 仅在明确授权后，关闭 Excel，用日常运行 Excel 的用户打开 Windows PowerShell 5.1，在本目录按 Excel 位数执行：

~~~powershell
.\register.ps1 -ExcelArchitecture x64
.\unregister.ps1 -ExcelArchitecture x64
~~~

32 位 Excel 改用 `x86`。脚本仅操作当前用户的 HKCU，不需要管理员权限；支持 `-WhatIf`。只为当前安装的 Excel 位数注册；如果需要切换位数，先用原位数注销。部署 DLL 必须留在注册时的路径；如未使用默认路径，注册时传 `-DllPath`。

## 使用

- 启动 Excel 前，让进程环境中的 OFFICEGIT_BIN 指向 officegit.exe 的绝对路径，或把程序目录加入 PATH。插件从工作簿目录向上查找最近的 .officegit。
- 先用 CLI 初始化工作区并登记工作簿（officegit init --workspace <dir> 和 officegit add <file> --workspace <dir>）。插件不自动初始化或登记。
- 在 OfficeGit 选项卡点击「提交历史」或「状态刷新」打开窗格；点击 Ribbon「提交版本」会打开窗格并定位提交说明，实际提交需点击窗格里的「提交版本」。
- 提交前请先保存工作簿。插件只提交磁盘上的已保存文件，不调用 Excel 保存、不覆盖工作簿。云端 URL 需要先另存为可访问的文件系统路径。
