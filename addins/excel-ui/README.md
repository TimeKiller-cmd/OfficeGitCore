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

## 在浏览器查看完整提交图

在「历史旧版」选择「在浏览器打开完整提交图」，或在已登记工作簿的侧栏点击「完整提交图」。这需要支持 `serve` 的 `officegit.exe`。加载项在当前工作区启动回环服务；切换工作区打开图、卸载加载项或退出 Excel 时，原服务会停止。浏览器地址只传工作簿路径，不传启动令牌。旧版 CLI 不提供分支字段时，侧栏显示「未提供」。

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

**编译不会修改注册表，也不会自动安装插件。** 以下命令会修改注册表，只应由有权限的操作者在关闭 Excel 后手动运行。以 Excel 位数而非 Windows 位数选择 RegAsm；64 位 Excel 使用 Framework64，32 位 Excel 使用 Framework。DLL 必须留在注册时的路径。

在管理员 PowerShell 中运行 RegAsm（下面以 64 位 Excel 为例）：

~~~powershell
$regasm = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\RegAsm.exe'
$dll = (Resolve-Path '.\bin\OfficeGit.ExcelAddin.dll').Path
& $regasm $dll /codebase
if ($LASTEXITCODE -ne 0) { throw "COM 注册失败：$LASTEXITCODE" }
~~~

再以日常运行 Excel 的用户身份登记 Excel 的加载项发现项：

~~~powershell
$key = 'HKCU:\Software\Microsoft\Office\Excel\Addins\OfficeGit.ExcelAddin.Connect'
New-Item -Path $key -Force | Out-Null
New-ItemProperty -Path $key -Name FriendlyName -Value 'OfficeGit' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $key -Name Description -Value 'OfficeGit 工作簿版本管理' -PropertyType String -Force | Out-Null
New-ItemProperty -Path $key -Name LoadBehavior -Value 3 -PropertyType DWord -Force | Out-Null
~~~

注销时先关闭 Excel，用同位数的 RegAsm 在管理员终端执行以下命令，再在 Excel 用户的终端移除上面的发现项：

~~~powershell
& $regasm $dll /unregister
# 以下操作只删除本加载项的 Excel 发现项。
Remove-Item -LiteralPath 'HKCU:\Software\Microsoft\Office\Excel\Addins\OfficeGit.ExcelAddin.Connect'
~~~

## 使用

- 启动 Excel 前，让进程环境中的 OFFICEGIT_BIN 指向 officegit.exe 的绝对路径，或把程序目录加入 PATH。插件从工作簿目录向上查找最近的 .officegit。
- 先用 CLI 初始化工作区并登记工作簿（officegit init --workspace <dir> 和 officegit add <file> --workspace <dir>）。插件不自动初始化或登记。
- 在 OfficeGit 选项卡点击「提交历史」或「状态刷新」打开窗格；点击 Ribbon「提交版本」会打开窗格并定位提交说明，实际提交需点击窗格里的「提交版本」。
- 提交前请先保存工作簿。插件只提交磁盘上的已保存文件，不调用 Excel 保存、不覆盖工作簿。云端 URL 需要先另存为可访问的文件系统路径。
