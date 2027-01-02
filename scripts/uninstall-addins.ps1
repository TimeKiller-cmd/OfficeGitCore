[CmdletBinding()]
param(
    [ValidateSet('excel','ppt','visio','word')] [string[]]$Hosts = @('excel','ppt','visio','word'),
    [switch]$DryRun
)
. "$PSScriptRoot\addins-common.ps1"

Write-Host 'All workspace .officegit history directories are preserved; the shared officegit.exe is retained.'
$views = if ([Environment]::Is64BitOperatingSystem) { 'x64','x86' } else { 'x86' }
$mutex = if (!$DryRun) { Enter-AddinLock }
try {
    foreach ($name in ($Hosts | Select-Object -Unique)) {
        $spec = Get-Spec $name
        Assert-PlainPath $spec.Dll
        Write-Host "REMOVE FILE $($spec.Dll)"
        foreach ($view in $views) {
            $root = Open-Registry $view
            try {
                $trees = Get-Trees $spec $root
                Show-Keys $trees $view $false
                if (!$DryRun) {
                    foreach ($path in $trees.Keys) { $root.DeleteSubKeyTree($path,$false) }
                }
            } finally { $root.Dispose() }
        }
        if (!$DryRun -and (Test-Path -LiteralPath $spec.Dll -PathType Leaf)) { Remove-Item -LiteralPath $spec.Dll -Force }
    }
} finally { if ($mutex) { $mutex.ReleaseMutex(); $mutex.Dispose() } }
