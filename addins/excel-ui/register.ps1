[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)] [ValidateSet('x86', 'x64')] [string] $ExcelArchitecture,
    [string] $DllPath = (Join-Path $PSScriptRoot 'bin\OfficeGit.ExcelAddin.dll')
)

$ErrorActionPreference = 'Stop'
if ($ExcelArchitecture -eq 'x64' -and -not [Environment]::Is64BitOperatingSystem) {
    throw 'x64 Excel requires 64-bit Windows.'
}
$dll = (Resolve-Path -LiteralPath $DllPath).ProviderPath
$assembly = [Reflection.Assembly]::ReflectionOnlyLoadFrom($dll)
$name = $assembly.GetName()
if ($name.Name -ne 'OfficeGit.ExcelAddin') { throw 'Expected OfficeGit.ExcelAddin.dll.' }
$classes = @{
    'OfficeGit.ExcelAddin.Connect' = '{F16353FF-8A03-4C21-A218-E010166DF78A}'
    'OfficeGit.ExcelAddin.HistoryPane' = '{64ADE92C-2304-466E-8A27-0B6A5954990F}'
}
if (-not $PSCmdlet.ShouldProcess("HKCU ($ExcelArchitecture)", 'Register OfficeGit Excel add-in')) { return }

function Set-RegistryValues($path, $values) {
    $key = $root.CreateSubKey($path)
    try { foreach ($entry in $values.GetEnumerator()) { $key.SetValue($entry.Key, $entry.Value) } }
    finally { $key.Dispose() }
}

$view = if ($ExcelArchitecture -eq 'x64') { [Microsoft.Win32.RegistryView]::Registry64 } else { [Microsoft.Win32.RegistryView]::Registry32 }
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
try {
    foreach ($entry in $classes.GetEnumerator()) {
        $progId = $entry.Key
        $clsid = $entry.Value
        $class = if ($progId -like '*.HistoryPane') { 'OfficeGit.ExcelAddin.HistoryPaneControl' } else { $progId }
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
    Set-RegistryValues 'Software\Microsoft\Office\Excel\Addins\OfficeGit.ExcelAddin.Connect' @{
        FriendlyName = 'OfficeGit'; Description = 'OfficeGit Excel version control'; LoadBehavior = 3
    }
}
finally { $root.Dispose() }
