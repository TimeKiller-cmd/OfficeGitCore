[CmdletBinding(SupportsShouldProcess)]
param([Parameter(Mandatory)] [ValidateSet('x86', 'x64')] [string] $VisioArchitecture)

$ErrorActionPreference = 'Stop'
if ($VisioArchitecture -eq 'x64' -and -not [Environment]::Is64BitOperatingSystem) {
    throw 'x64 Visio requires 64-bit Windows.'
}
if (-not $PSCmdlet.ShouldProcess("HKCU ($VisioArchitecture)", 'Unregister OfficeGit Visio add-in')) { return }

$view = if ($VisioArchitecture -eq 'x64') { [Microsoft.Win32.RegistryView]::Registry64 } else { [Microsoft.Win32.RegistryView]::Registry32 }
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
try {
    foreach ($path in @(
        'Software\Microsoft\Visio\Addins\OfficeGit.VisioAddin',
        'Software\Classes\CLSID\{50F7950E-99C1-4C9B-A951-D79443646792}'
    )) { $root.DeleteSubKeyTree($path, $false) }
}
finally { $root.Dispose() }
