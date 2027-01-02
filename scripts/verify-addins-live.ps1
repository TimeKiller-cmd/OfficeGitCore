[CmdletBinding()]
param(
    [ValidateSet('excel','ppt','visio','word')] [string[]]$Hosts = @('excel','ppt','visio','word'),
    [ValidateRange(5,180)] [int]$StartupTimeoutSeconds = 45,
    [switch]$DryRun
)
. "$PSScriptRoot\addins-common.ps1"

function Assert-NoOffice($Spec) {
    if (Get-Process -Name $Spec.Exe -ErrorAction SilentlyContinue) { throw "Close existing $($Spec.App) instances before verification." }
}
function Save-TestDocument($Spec,$App,$Path) {
    switch ($Spec.Name) {
        excel { $doc = $App.Workbooks.Add(); $doc.SaveAs($Path,51); $doc.Close($false) }
        ppt { $doc = $App.Presentations.Add(-1); $doc.SaveAs($Path,24); $doc.Close() }
        visio { $doc = $App.Documents.Add(''); $doc.SaveAs($Path); $doc.Close() }
        word { $doc = $App.Documents.Add(); $doc.SaveAs2($Path,12); $doc.Close(0) }
    }
}
function Get-OwnedOffice($Spec,$Process) {
    $deadline = [Diagnostics.Stopwatch]::StartNew()
    while ($deadline.Elapsed.TotalSeconds -lt $StartupTimeoutSeconds) {
        if ($Process.HasExited) { throw "Launched $($Spec.App) exited or forwarded startup to another instance." }
        $app = $null
        try {
            $app = [Runtime.InteropServices.Marshal]::GetActiveObject("$($Spec.App).Application")
            $window = switch ($Spec.Name) {
                visio { $app.WindowHandle32 }
                ppt { try { $app.HWND } catch { $app.ActiveWindow.HWND } }
                default { $app.Hwnd }
            }
        } catch { $window = 0 }
        if ($window) {
            $ownerPid = [OfficeGitLiveNative]::WindowProcess([IntPtr][long]$window)
            if ($ownerPid -ne $Process.Id) { throw "COM object belongs to PID $ownerPid, not test PID $($Process.Id)." }
            return $app
        }
        if ($app) { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
        Start-Sleep -Milliseconds 500
    }
    throw "Timed out waiting for $($Spec.App) to expose its automation object and HWND."
}

$run = Join-Path (Join-Path ([IO.Path]::GetTempPath()) 'OfficeGit-live') ([guid]::NewGuid().ToString('N'))
$reportPath = Join-Path $run 'report.json'
$plans = @()
Write-Host "Live output: $reportPath; core: $Core (present: $(Test-Path -LiteralPath $Core -PathType Leaf))"
foreach ($name in ($Hosts | Select-Object -Unique)) {
    $spec = Get-Spec $name
    $office = Get-Office $spec
    $doc = Join-Path $run "officegit-$name.$($spec.Ext)"
    Write-Host "[$name] project ready=$($spec.Ready); ProgID=$($spec.ProgId); DLL=$($spec.Dll) (present: $(Test-Path -LiteralPath $spec.Dll -PathType Leaf))"
    Write-Host "  Office=$($office.Path); view=$($office.Arch); version=$($office.Version); products=$($office.Products); document=$doc"
    $views = if ($office.Arch) { $office.Arch } elseif ([Environment]::Is64BitOperatingSystem) { 'x64','x86' } else { 'x86' }
    foreach ($view in $views) {
        $root = Open-Registry $view
        try {
            $trees = Get-Trees $spec $root
            Show-Keys $trees $view $true
            $existing = @($trees.Keys | Where-Object { Test-Key $root $_ })
            if ($existing.Count) { Write-Warning "Existing registrations block live verification: $($existing -join '; ')" }
        } finally { $root.Dispose() }
    }
    $plans += [pscustomobject]@{ Spec=$spec; Office=$office; Document=$doc }
}
if ($DryRun) { return }
if ($PSVersionTable.PSEdition -eq 'Core') { throw 'Use Windows PowerShell 5.1 (powershell.exe -STA).' }
if (![Environment]::UserInteractive) { throw 'Run live verification from an interactive desktop.' }
Assert-PlainPath $Core
Assert-PlainPath $run
if (!(Test-Path -LiteralPath $Core -PathType Leaf)) { throw 'Build binaries first with install-addins.ps1 -BuildOnly.' }

if (!('OfficeGitLiveNative' -as [type])) {
    Add-Type -TypeDefinition @'
using System;
using System.Runtime.InteropServices;
public static class OfficeGitLiveNative {
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
    public static uint WindowProcess(IntPtr hwnd) {
        uint pid;
        return GetWindowThreadProcessId(hwnd, out pid) == 0 ? 0 : pid;
    }
}
'@
}
$mutex = Enter-AddinLock
$results = [Collections.Generic.List[object]]::new()
$startedUtc = [DateTime]::UtcNow
$runCreated = $false
try {
    if (Test-Path -LiteralPath $run) { throw "Run directory already exists: $run" }
    New-Item -ItemType Directory -Path $run | Out-Null
    $runCreated = $true
    foreach ($plan in $plans) {
        $spec = $plan.Spec
        $office = $plan.Office
        $result = [ordered]@{
            host=$spec.Name; progId=$spec.ProgId; office=$office; document=$plan.Document
            pid=$null; pidValidated=$false; connected=$false; passed=$false; error=$null; cleanupErrors=@()
        }
        $results.Add($result)
        $process = $null
        $application = $null
        $root = $null
        $owned = @()
        $parents = [Collections.Generic.List[string]]::new()
        try {
            if (!$office.Arch -or $office.Products -notmatch '2024') { throw 'Unable to confirm a supported Office 2024 Click-to-Run installation.' }
            if (!$spec.Ready) { throw "Missing project or COM metadata: $($spec.Project)" }
            Assert-PlainPath $spec.Dll
            if (!(Test-Path -LiteralPath $spec.Dll -PathType Leaf)) { throw "Missing $($spec.Dll); use -BuildOnly first." }
            $writes = Get-Writes $spec $spec.Dll $spec.Dll
            Assert-NoOffice $spec
            $root = Open-Registry $office.Arch
            $trees = Get-Trees $spec $root
            foreach ($hive in 'CurrentUser','LocalMachine') {
                $probe = Open-Registry $office.Arch $hive
                try {
                    foreach ($path in $trees.Keys) {
                        if (Test-Key $probe $path) { throw "Existing $hive registration blocks live verification: $path" }
                    }
                } finally { $probe.Dispose() }
            }
            $owned = @($trees.Keys)
            Set-Registration $root $writes $trees $parents
            Assert-NoOffice $spec
            $start = [Diagnostics.ProcessStartInfo]::new($office.Path, $spec.Arg)
            $start.UseShellExecute = $false
            $start.WorkingDirectory = $run
            $start.EnvironmentVariables['OFFICEGIT_BIN'] = $Core
            $process = [Diagnostics.Process]::Start($start)
            $result.pid = $process.Id
            $application = Get-OwnedOffice $spec $process
            $result.pidValidated = $true
            Save-TestDocument $spec $application $plan.Document
            $result.connected = [bool]$application.COMAddIns.Item($spec.ProgId).Connect
            if (!$result.connected) { throw "Office did not auto-connect $($spec.ProgId)." }
            if (!(Test-Path -LiteralPath $plan.Document -PathType Leaf)) { throw 'Test document was not saved.' }
            $result.passed = $true
        } catch { $result.error = $_.Exception.Message }
        finally {
            if ($application) {
                try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($application) }
                catch { $result.cleanupErrors += "Release COM: $($_.Exception.Message)" }
            }
            if ($process) {
                try {
                    if (!$process.HasExited) {
                        if (!$result.pidValidated -or !$process.CloseMainWindow() -or !$process.WaitForExit(5000)) {
                            if (!$process.HasExited) { $process.Kill() }
                            if (!$process.WaitForExit(10000)) { throw 'Test process did not exit.' }
                        }
                    }
                } catch { $result.cleanupErrors += "Process cleanup: $($_.Exception.Message)" }
                finally { $process.Dispose() }
            }
            if ($root) {
                try {
                    foreach ($path in $owned) {
                        try { $root.DeleteSubKeyTree($path,$false) }
                        catch { $result.cleanupErrors += "Registry cleanup $($path): $($_.Exception.Message)" }
                    }
                    foreach ($path in ($parents | Sort-Object Length -Descending)) {
                        try {
                            $key = $root.OpenSubKey($path)
                            if (!$key) { continue }
                            try { $empty = $key.SubKeyCount -eq 0 -and $key.ValueCount -eq 0 } finally { $key.Dispose() }
                            if ($empty) { $root.DeleteSubKey($path,$false) }
                        } catch { $result.cleanupErrors += "Parent cleanup $($path): $($_.Exception.Message)" }
                    }
                } finally { $root.Dispose() }
            }
            if ($result.cleanupErrors.Count) { $result.passed = $false }
        }
        Write-Host "[$($spec.Name)] passed=$($result.passed); connected=$($result.connected); pid=$($result.pid); error=$($result.error)"
        if ($result.cleanupErrors.Count) { break }
    }
} finally {
    try {
        if ($runCreated) {
            [ordered]@{ startedUtc=$startedUtc.ToString('o'); finishedUtc=[DateTime]::UtcNow.ToString('o'); requestedHosts=@($plans.Spec.Name); results=$results.ToArray() } |
                ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $reportPath -Encoding UTF8
        }
    } finally { $mutex.ReleaseMutex(); $mutex.Dispose() }
}
if ($results.Count -ne $plans.Count -or ($results | Where-Object { !$_.passed })) { throw "Live verification failed. See $reportPath" }
