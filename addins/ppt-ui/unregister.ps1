[CmdletBinding(SupportsShouldProcess)]
param([Parameter(Mandatory)] [ValidateSet('x86', 'x64')] [string] $PowerPointArchitecture)

$ErrorActionPreference = 'Stop'
if ($PowerPointArchitecture -eq 'x64' -and -not [Environment]::Is64BitOperatingSystem) {
    throw 'x64 PowerPoint requires 64-bit Windows.'
}
if (-not $PSCmdlet.ShouldProcess("HKCU ($PowerPointArchitecture)", 'Unregister OfficeGit PowerPoint add-in')) { return }

$view = if ($PowerPointArchitecture -eq 'x64') { [Microsoft.Win32.RegistryView]::Registry64 } else { [Microsoft.Win32.RegistryView]::Registry32 }
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
try {
    foreach ($path in @(
        'Software\Microsoft\Office\PowerPoint\Addins\OfficeGit.PptAddin',
        'Software\Classes\CLSID\{1AF5F985-BCC6-4C4A-949B-0D031BA5A350}',
        'Software\Classes\CLSID\{C9159074-9E84-462B-A62F-BC30E582EA56}'
    )) { $root.DeleteSubKeyTree($path, $false) }
}
finally { $root.Dispose() }
