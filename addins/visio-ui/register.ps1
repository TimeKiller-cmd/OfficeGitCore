[CmdletBinding(SupportsShouldProcess)]
param(
    [Parameter(Mandatory)] [ValidateSet('x86', 'x64')] [string] $VisioArchitecture,
    [string] $DllPath = (Join-Path $PSScriptRoot 'bin\OfficeGit.VisioAddin.dll')
)

$ErrorActionPreference = 'Stop'
if ($VisioArchitecture -eq 'x64' -and -not [Environment]::Is64BitOperatingSystem) {
    throw 'x64 Visio requires 64-bit Windows.'
}
$dll = (Resolve-Path -LiteralPath $DllPath).ProviderPath
$assembly = [Reflection.Assembly]::ReflectionOnlyLoadFrom($dll)
$name = $assembly.GetName()
if ($name.Name -ne 'OfficeGit.VisioAddin') { throw 'Expected OfficeGit.VisioAddin.dll.' }
$progId = 'OfficeGit.VisioAddin.Connect'
$clsid = '{50F7950E-99C1-4C9B-A951-D79443646792}'
if (-not $PSCmdlet.ShouldProcess("HKCU ($VisioArchitecture)", 'Register OfficeGit Visio add-in')) { return }

function Set-RegistryValues($path, $values) {
    $key = $root.CreateSubKey($path)
    try { foreach ($entry in $values.GetEnumerator()) { $key.SetValue($entry.Key, $entry.Value) } }
    finally { $key.Dispose() }
}

$view = if ($VisioArchitecture -eq 'x64') { [Microsoft.Win32.RegistryView]::Registry64 } else { [Microsoft.Win32.RegistryView]::Registry32 }
$root = [Microsoft.Win32.RegistryKey]::OpenBaseKey([Microsoft.Win32.RegistryHive]::CurrentUser, $view)
try {
    $path = "Software\Classes\CLSID\$clsid"
    $server = @{
        Class = $progId
        Assembly = $name.FullName
        RuntimeVersion = $assembly.ImageRuntimeVersion
        CodeBase = ([Uri] $dll).AbsoluteUri
    }
    Set-RegistryValues $path @{ '' = $progId }
    Set-RegistryValues "$path\ProgId" @{ '' = $progId }
    Set-RegistryValues "$path\InprocServer32\$($name.Version)" $server
    $server[''] = 'mscoree.dll'
    $server.ThreadingModel = 'Both'
    Set-RegistryValues "$path\InprocServer32" $server
    Set-RegistryValues "Software\Classes\$progId" @{ '' = $progId }
    Set-RegistryValues "Software\Classes\$progId\CLSID" @{ '' = $clsid }
    Set-RegistryValues 'Software\Microsoft\Visio\Addins\OfficeGit.VisioAddin.Connect' @{
        FriendlyName = 'OfficeGit'; Description = 'OfficeGit Visio version control'; LoadBehavior = 3
    }
}
finally { $root.Dispose() }
