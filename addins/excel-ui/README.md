# OfficeGit Excel 中文侧栏

面向 Windows 桌面 Excel（支持自定义任务窗格的版本）。使用 .NET Framework 4.8 和系统程序集，不需要 NuGet、Office PIA 或联网。

## 离线编译

在本目录执行（本机需安装 .NET Framework 4.8）：

~~~powershell
New-Item -ItemType Directory -Force bin | Out-Null
$csc = 'C:\Windows\Microsoft.NET\Framework64\v4.0.30319\csc.exe'
& $csc /nologo /target:library /platform:anycpu /langversion:5 /codepage:65001 /warn:4 /warnaserror+ /out:bin\OfficeGit.ExcelAddin.dll /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Microsoft.CSharp.dll /r:System.Web.Extensions.dll Connect.cs HistoryPaneControl.cs OfficeGitBridge.cs
if ($LASTEXITCODE -ne 0) { throw "编译失败：$LASTEXITCODE" }
~~~

也可使用本机 MSBuild 构建项目文件；该方式需要已安装 .NET Framework 4.8 Targeting Pack。

## 离线 COM 验证

深层回归探针对照本机互操作程序集检查 IDTExtensibility2、Ribbon、任务窗格工厂及窗格接口的 IID、方法顺序、参数与返回值封送、可选父窗口和 DISPID；通过进程内 COM 对象调用 OnConnection 和任务窗格工厂通知入口，检查 Ribbon 回调名称及已保存、未保存、无活动工作簿、窗口切换和 COM 异常状态。

测试还会运行真实的历史窗格控件并确认未保存工作簿在调用状态查询或提交服务前被拒绝。真实 Office 的任务窗格工厂实例传入和任务窗格创建仍未验证，须由独立宿主测试补齐。

在本目录编译加载项后，使用本机的 Microsoft `Extensibility.dll` 和 Office PIA `office.dll` 运行探针。两者只供验证，加载项本身不引用它们。以下路径以本机全局程序集缓存中的 Office PIA 15.0 为例：

~~~powershell
$extensibility = "$env:windir\assembly\GAC\Extensibility\7.0.3300.0__b03f5f7f11d50a3a\extensibility.dll"
$office = "$env:windir\assembly\GAC_MSIL\office\15.0.0.0__71e9bce111e9429c\OFFICE.DLL"
& $csc /nologo /target:exe /platform:x64 /langversion:5 /warn:4 /warnaserror+ /r:System.Xml.Linq.dll /r:System.Windows.Forms.dll /out:bin\Probe.exe tests\Probe.cs
if ($LASTEXITCODE -ne 0) { throw "探针编译失败：$LASTEXITCODE" }
& .\bin\Probe.exe $extensibility $office (Resolve-Path '.\bin\OfficeGit.ExcelAddin.dll').Path
if ($LASTEXITCODE -ne 0) { throw "COM 验证失败：$LASTEXITCODE" }
~~~

也可用 `/platform:x86` 编译探针，验证 32 位进程。探针对照本机互操作程序集检查接口 IID、方法顺序、参数封送和 DISPID，再通过进程内 COM 对象检查生命周期、Ribbon、任务窗格消费入口及三个按钮的默认分派解析。它不注册加载项、不启动 Excel，也不替代真实 Excel 中的按钮点击和窗格创建测试。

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
