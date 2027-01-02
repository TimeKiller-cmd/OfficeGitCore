[CmdletBinding(SupportsShouldProcess)]
param([Parameter(Mandatory)] [ValidateSet('x86', 'x64')] [string] $WordArchitecture)

$ErrorActionPreference = 'Stop'
if ($WordArchitecture -eq 'x64' -and -not [Environment]::Is64BitOperatingSystem) {
    throw 'x64 Word requires 64-bit Windows.'
}
if (-not $PSCmdlet.ShouldProcess("HKCU ($WordArchitecture)", 'Unregister OfficeGit Word add-in')) { return }

$view = if ($WordArchitecture -eq 'x64') { [Microsoft.Win32.RegistryView]::Registry64 } else { [Microsoft.Win32.RegistryView]::Registry32 }
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
try {
    foreach ($path in @(
        'Software\Microsoft\Office\Word\Addins\OfficeGit.WordAddin.Connect',
        'Software\Classes\OfficeGit.WordAddin.Connect',
        'Software\Classes\OfficeGit.WordAddin.HistoryPane',
        'Software\Classes\CLSID\{DFDDDBFB-716E-406D-9796-3E674B3B5052}',
        'Software\Classes\CLSID\{0B17F3F4-502D-48A3-89C1-988F8C7DEDBE}'
    )) { $root.DeleteSubKeyTree($path, $false) }
}
finally { $root.Dispose() }
