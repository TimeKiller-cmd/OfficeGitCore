[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)] [ValidateSet('x86', 'x64')] [string] $PowerPointArchitecture,
    [string] $DllPath = (Join-Path $PSScriptRoot 'bin\OfficeGit.PptAddin.dll')
)

$ErrorActionPreference = 'Stop'
if ($PowerPointArchitecture -eq 'x64' -and -not [Environment]::Is64BitOperatingSystem) {
    throw 'x64 PowerPoint requires 64-bit Windows.'
}
$dll = (Resolve-Path -LiteralPath $DllPath).ProviderPath
$assembly = [Reflection.Assembly]::ReflectionOnlyLoadFrom($dll)
$name = $assembly.GetName()
if ($name.Name -ne 'OfficeGit.PptAddin') { throw 'Expected OfficeGit.PptAddin.dll.' }
$classes = @{
    'OfficeGit.PptAddin.Connect' = '{1AF5F985-BCC6-4C4A-949B-0D031BA5A350}'
    'OfficeGit.PptAddin.HistoryPane' = '{C9159074-9E84-462B-A62F-BC30E582EA56}'
}
if (-not $PSCmdlet.ShouldProcess("HKCU ($PowerPointArchitecture)", 'Register OfficeGit PowerPoint add-in')) { return }

function Set-RegistryValues($path, $values) {
    $key = $root.CreateSubKey($path)
    try { foreach ($entry in $values.GetEnumerator()) { $key.SetValue($entry.Key, $entry.Value) } }
    finally { $key.Dispose() }
}

$view = if ($PowerPointArchitecture -eq 'x64') { [Microsoft.Win32.RegistryView]::Registry64 } else { [Microsoft.Win32.RegistryView]::Registry32 }
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
try {
    foreach ($entry in $classes.GetEnumerator()) {
        $progId = $entry.Key
        $clsid = $entry.Value
        $class = if ($progId -like '*.HistoryPane') { 'OfficeGit.PptAddin.HistoryPaneControl' } else { $progId }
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
    Set-RegistryValues 'Software\Microsoft\Office\PowerPoint\Addins\OfficeGit.PptAddin.Connect' @{
        FriendlyName = 'OfficeGit'; Description = 'OfficeGit PowerPoint version control'; LoadBehavior = 3
    }
}
finally { $root.Dispose() }
