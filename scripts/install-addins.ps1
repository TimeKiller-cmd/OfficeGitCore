[CmdletBinding()]
param(
    [ValidateSet('excel','ppt','visio','word')] [string[]]$Hosts = @('excel','ppt','visio','word'),
    [ValidateSet('Release','Debug')] [string]$Configuration = 'Release',
    [ValidateSet('Auto','x86','x64')] [string]$Architecture = 'Auto',
    [switch]$SkipRustBuild,
    [switch]$BuildOnly,
    [switch]$Sign,
    [switch]$DryRun
)
. "$PSScriptRoot\addins-common.ps1"

$cargo = Get-Command cargo.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (!(Test-Path -LiteralPath $csc -PathType Leaf)) {
    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
}
$stage = Join-Path $Install ('build-' + [guid]::NewGuid().ToString('N'))
$target = Join-Path $stage 'cargo'
$plans = @()
Write-Host "Install: $Install; configuration: $Configuration; stage: $stage"
Write-Host "Cargo: $($cargo.Source); CSC: $csc"
if ($SkipRustBuild) { Write-Host "Reuse $Core (present: $(Test-Path -LiteralPath $Core -PathType Leaf))" }
else { Write-Host "BUILD $target\$($Configuration.ToLowerInvariant())\officegit.exe -> $Core (Cargo --offline --locked)" }
foreach ($name in ($Hosts | Select-Object -Unique)) {
    $spec = Get-Spec $name
    $office = Get-Office $spec
    $arch = if ($Architecture -ne 'Auto') { $Architecture } else { $office.Arch }
    $views = if ($arch) { $arch } elseif ([Environment]::Is64BitOperatingSystem) { 'x64','x86' } else { 'x86' }
    Write-Host "[$name] project ready=$($spec.Ready); Office=$($office.Path); view=$arch"
    Write-Host "BUILD $($spec.Project) -> $stage\$name\bin (obj: $stage\$name\obj) -> $($spec.Dll)"
    if (!(Test-Path -LiteralPath $spec.Project)) { Write-Warning "Missing project: $($spec.Project)" }
    foreach ($view in $views) {
        if ($BuildOnly) { break }
        $root = Open-Registry $view
        try { Show-Keys (Get-Trees $spec $root) $view $true } finally { $root.Dispose() }
    }
    $plans += [pscustomobject]@{ Spec=$spec; Arch=$arch }
}
if ($DryRun) { return }
if ($PSVersionTable.PSEdition -eq 'Core') { throw 'Use Windows PowerShell 5.1 (powershell.exe).' }
if (!(Test-Path -LiteralPath $csc -PathType Leaf)) { throw "C# compiler not found: $csc" }
if (!$SkipRustBuild -and !$cargo) { throw 'Cargo was not found.' }
if ($SkipRustBuild -and !(Test-Path -LiteralPath $Core -PathType Leaf)) { throw "Missing prebuilt $Core" }
foreach ($plan in $plans) {
    if (!$plan.Spec.Ready) { throw "Missing project or COM metadata: $($plan.Spec.Project)" }
    if (!$BuildOnly -and (!$plan.Arch -or ($plan.Arch -eq 'x64' -and ![Environment]::Is64BitOperatingSystem))) { throw "Specify a supported Office architecture for $($plan.Spec.Name)." }
}

$mutex = Enter-AddinLock
$stageCreated = $false
try {
    Assert-PlainPath $Core
    foreach ($plan in $plans) { Assert-PlainPath $plan.Spec.Dll }
    if (Test-Path -LiteralPath $stage) { throw "Build directory already exists: $stage" }
    New-Item -ItemType Directory -Path $stage | Out-Null
    $stageCreated = $true
    if (!$SkipRustBuild) {
        $profile = if ($Configuration -eq 'Release') { '--release' } else { '--profile=dev' }
        Push-Location $Repo
        try { & $cargo.Source build --offline --locked --target-dir $target --bin officegit $profile }
        finally { Pop-Location }
        if ($LASTEXITCODE -ne 0) { throw "Cargo failed: $LASTEXITCODE" }
    }
    foreach ($plan in $plans) {
        $spec = $plan.Spec
        $build = Join-Path $stage "$($spec.Name)\bin"
        New-Item -ItemType Directory -Path $build -Force | Out-Null
        $dll = Join-Path $build "$($spec.Assembly).dll"
        $projDir = Split-Path -Parent $spec.Project
        [xml]$projXml = Get-Content -LiteralPath $spec.Project -Encoding UTF8
        $ns = New-Object System.Xml.XmlNamespaceManager($projXml.NameTable)
        $ns.AddNamespace('msb', 'http://schemas.microsoft.com/developer/msbuild/2003')
        $sources = @($projXml.SelectNodes('//msb:Compile/@Include', $ns) | ForEach-Object { Join-Path $projDir $_.Value })
        $refs = @($projXml.SelectNodes('//msb:Reference/@Include', $ns) | ForEach-Object { "/reference:$($_.Value).dll" })
        $cscArgs = @('/nologo', '/target:library', '/platform:anycpu', '/utf8output', '/warn:4', '/warnaserror', "/out:$dll")
        if ($Configuration -eq 'Release') { $cscArgs += '/optimize+' } else { $cscArgs += '/debug:full' }
        $cscArgs += $refs
        $cscArgs += $sources
        & $csc @cscArgs
        if ($LASTEXITCODE -ne 0) { throw "csc.exe failed for $($spec.Name): $LASTEXITCODE" }
        $plan | Add-Member -NotePropertyName BuiltDll -NotePropertyValue $dll
        $plan | Add-Member -NotePropertyName Writes -NotePropertyValue (Get-Writes $spec $dll $spec.Dll)
    }
    if (!$SkipRustBuild) { Copy-Item -LiteralPath (Join-Path $target "$($Configuration.ToLowerInvariant())\officegit.exe") -Destination $Core -Force }
    $signTargets = @()
    if (!$SkipRustBuild) { $signTargets += $Core }
    foreach ($plan in $plans) {
        if ($BuildOnly) {
            Copy-Item -LiteralPath $plan.BuiltDll -Destination $plan.Spec.Dll -Force
            $signTargets += $plan.Spec.Dll
            Write-Host "Built $($plan.Spec.Dll) without registration."
            continue
        }
        $root = Open-Registry $plan.Arch
        try {
            $trees = Get-Trees $plan.Spec $root
            Copy-Item -LiteralPath $plan.BuiltDll -Destination $plan.Spec.Dll -Force
            $signTargets += $plan.Spec.Dll
            Set-Registration $root $plan.Writes $trees $null
            Write-Host "Installed $($plan.Spec.ProgId) [$($plan.Arch)]"
        } finally { $root.Dispose() }
    }
    if ($Sign -and $signTargets.Count -gt 0) {
        & "$PSScriptRoot\sign-binaries.ps1" -Paths $signTargets -CreateIfMissing
    }
} finally {
    try {
        if ($stageCreated) {
            Assert-PlainPath $stage
            if ((Split-Path -Parent (Resolve-Path -LiteralPath $stage).Path) -ne $Install) { throw "Unsafe build cleanup: $stage" }
            Remove-Item -LiteralPath $stage -Recurse -Force
        }
    } finally { $mutex.ReleaseMutex(); $mutex.Dispose() }
}
