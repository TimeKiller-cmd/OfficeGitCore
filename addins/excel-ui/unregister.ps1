[CmdletBinding(SupportsShouldProcess)]
param([Parameter(Mandatory)] [ValidateSet('x86', 'x64')] [string] $ExcelArchitecture)

$ErrorActionPreference = 'Stop'
if ($ExcelArchitecture -eq 'x64' -and -not [Environment]::Is64BitOperatingSystem) {
    throw 'x64 Excel requires 64-bit Windows.'
}
if (-not $PSCmdlet.ShouldProcess("HKCU ($ExcelArchitecture)", 'Unregister OfficeGit Excel add-in')) { return }

$view = if ($ExcelArchitecture -eq 'x64') { [Microsoft.Win32.RegistryView]::Registry64 } else { [Microsoft.Win32.RegistryView]::Registry32 }
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
try {
    foreach ($path in @(
        'Software\Microsoft\Office\Excel\Addins\OfficeGit.ExcelAddin.Connect',
        'Software\Classes\OfficeGit.ExcelAddin.Connect',
        'Software\Classes\OfficeGit.ExcelAddin.HistoryPane',
        'Software\Classes\CLSID\{F16353FF-8A03-4C21-A218-E010166DF78A}',
        'Software\Classes\CLSID\{64ADE92C-2304-466E-8A27-0B6A5954990F}'
    )) { $root.DeleteSubKeyTree($path, $false) }
}
finally { $root.Dispose() }
