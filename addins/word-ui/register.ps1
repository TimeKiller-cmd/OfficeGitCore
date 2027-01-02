[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)] [ValidateSet('x86', 'x64')] [string] $WordArchitecture,
    [Parameter(Mandatory)] [string] $DllPath
)

$ErrorActionPreference = 'Stop'
if ($WordArchitecture -eq 'x64' -and -not [Environment]::Is64BitOperatingSystem) {
    throw 'x64 Word requires 64-bit Windows.'
}
$dll = (Resolve-Path -LiteralPath $DllPath).ProviderPath
$assembly = [Reflection.Assembly]::ReflectionOnlyLoadFrom($dll)
$name = $assembly.GetName()
if ($name.Name -ne 'OfficeGit.WordAddin') { throw 'Expected OfficeGit.WordAddin.dll.' }
$classes = @{
    'OfficeGit.WordAddin.Connect' = '{DFDDDBFB-716E-406D-9796-3E674B3B5052}'
    'OfficeGit.WordAddin.HistoryPane' = '{0B17F3F4-502D-48A3-89C1-988F8C7DEDBE}'
}
if (-not $PSCmdlet.ShouldProcess("HKCU ($WordArchitecture)", 'Register OfficeGit Word add-in')) { return }

function Set-RegistryValues($path, $values) {
    $key = $root.CreateSubKey($path)
    try { foreach ($entry in $values.GetEnumerator()) { $key.SetValue($entry.Key, $entry.Value) } }
    finally { $key.Dispose() }
}

$view = if ($WordArchitecture -eq 'x64') { [Microsoft.Win32.RegistryView]::Registry64 } else { [Microsoft.Win32.RegistryView]::Registry32 }
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
try {
    foreach ($entry in $classes.GetEnumerator()) {
        $progId = $entry.Key
        $clsid = $entry.Value
        $class = if ($progId -like '*.HistoryPane') { 'OfficeGit.WordAddin.HistoryPaneControl' } else { $progId }
        $path = "Software\Classes\CLSID\$clsid"
        $server = @{
            Class = $class
            Assembly = $name.FullName
            RuntimeVersion = $assembly.ImageRuntimeVersion
            CodeBase = ([Uri] $dll).AbsoluteUri
        }
        Set-RegistryValues $path @{ '' = $class }
        Set-RegistryValues "$path\ProgId" @{ '' = $progId }
        Set-RegistryValues "$path\InprocServer32\$($name.Version)" $server
        $server[''] = 'mscoree.dll'
        $server.ThreadingModel = 'Both'
        Set-RegistryValues "$path\InprocServer32" $server
        Set-RegistryValues "Software\Classes\$progId" @{ '' = $class }
        Set-RegistryValues "Software\Classes\$progId\CLSID" @{ '' = $clsid }
        if ($progId -like '*.HistoryPane') { Set-RegistryValues "$path\Control" @{} }
    }
    Set-RegistryValues 'Software\Microsoft\Office\Word\Addins\OfficeGit.WordAddin.Connect' @{
        FriendlyName = 'OfficeGit'; Description = 'OfficeGit Word version control'; LoadBehavior = 3
    }
}
finally { $root.Dispose() }
