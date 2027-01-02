# OfficeGit Word 加载项

面向 Windows 桌面 Word，目标为 .NET Framework 4.8（AnyCPU）。在 `Microsoft.Word.Document` 功能区显示中文按钮，任务窗格停靠在文档窗口右侧。WebView2 不可用时，退回 WinForms 状态、分支、历史和提交界面。

## 离线构建

在仓库根目录运行，不需要 NuGet、Office PIA 或 WebView2 编译引用。

```powershell
$build = 'D:/tools/_scratch/2027-01/officegit-stage2/build/word-ui'
New-Item -ItemType Directory -Force -Path $build | Out-Null
$csc = Join-Path $env:WINDIR 'Microsoft.NET/Framework64/v4.0.30319/csc.exe'
$sources = (Get-ChildItem -LiteralPath addins/word-ui -Filter '*.cs').FullName
& $csc /nologo /target:library /platform:anycpu /langversion:5 /codepage:65001 /warn:4 /warnaserror "/out:$build/OfficeGit.WordAddin.dll" /r:System.Windows.Forms.dll /r:System.Drawing.dll /r:Microsoft.CSharp.dll /r:System.Web.Extensions.dll $sources
if ($LASTEXITCODE -ne 0) { throw "csc failed: $LASTEXITCODE" }
```

## 运行与部署

- 将 `OFFICEGIT_BIN` 指向支持 `serve` 的本机 `officegit.exe`，必要时设置 `OFFICEGIT_UI_DIR` 指向匹配的 `ui` 目录。优先使用最近的 `.officegit`；若未找到，以文档所在目录启动 `serve`，由其初始化工作区。新文档或云端 URL 需先保存到本地文件系统。
- 将同版 WebView2 Core、WinForms 托管 DLL 和与 Word 位数匹配的 `WebView2Loader.dll` 放在加载项旁，并安装 Edge WebView2 Runtime。
- 原生提交在执行前重新读取 `ActiveDocument.FullName` 和 `Saved`。嵌入页面在提交和应用恢复前通过 `postMessage` 请求实时检查；窗口或路径不一致、未保存或检查不可用时不放行。加载项不代为保存。
- 窗格按 Word 窗口隔离。关闭窗口后由 UI 线程轮询清除映射；窗格销毁、窗口关闭或加载项卸载时释放对应的 `serve` 进程。
- 仅在另行获得授权后，关闭 Word，用 Windows PowerShell 5.1 运行 `register.ps1 -WordArchitecture x64 -DllPath <绝对路径>`（32 位 Word 使用 `x86`）。卸载用 `unregister.ps1 -WordArchitecture x64`。两者均支持 `-WhatIf`，只操作 HKCU 下的本加载项发现键、两个 CLSID 和对应 ProgID。构建不执行注册脚本。
