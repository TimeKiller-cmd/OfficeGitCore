[CmdletBinding()]
param(
    [ValidateSet('excel','ppt','visio','word')] [string[]]$Hosts = @('excel','ppt','visio','word'),
    [ValidateSet('Release','Debug')] [string]$Configuration = 'Release',
    [ValidateSet('Auto','x86','x64')] [string]$Architecture = 'Auto',
    [switch]$SkipRustBuild,
    [switch]$BuildOnly,
    [switch]$DryRun
)
. "$PSScriptRoot\addins-common.ps1"

$cargo = Get-Command cargo.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
$msbuild = (Get-Command MSBuild.exe -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1).Source
$vswhere = Join-Path ((Get-Item Env:'ProgramFiles(x86)' -ErrorAction SilentlyContinue).Value + '\Microsoft Visual Studio\Installer') 'vswhere.exe'
if (!$msbuild -and (Test-Path -LiteralPath $vswhere -PathType Leaf)) {
    $msbuild = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe' | Select-Object -First 1
}
$stage = Join-Path $Install ('build-' + [guid]::NewGuid().ToString('N'))
$target = Join-Path $stage 'cargo'
$plans = @()
Write-Host "Install: $Install; configuration: $Configuration; stage: $stage"
Write-Host "Cargo: $($cargo.Source); MSBuild: $msbuild"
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
if (!$msbuild) { throw 'MSBuild with .NET Framework 4.8 targeting pack is required.' }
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
        $build = Join-Path $stage $spec.Name
        & $msbuild $spec.Project /nologo /nr:false /t:Build "/p:Configuration=$Configuration" "/p:OutputPath=$build\bin" "/p:BaseIntermediateOutputPath=$build\obj\" "/p:IntermediateOutputPath=$build\obj" /p:RegisterForComInterop=false
        if ($LASTEXITCODE -ne 0) { throw "MSBuild failed for $($spec.Name): $LASTEXITCODE" }
        $dll = Join-Path $build "bin\$($spec.Assembly).dll"
        $plan | Add-Member -NotePropertyName BuiltDll -NotePropertyValue $dll
        $plan | Add-Member -NotePropertyName Writes -NotePropertyValue (Get-Writes $spec $dll $spec.Dll)
    }
    if (!$SkipRustBuild) { Copy-Item -LiteralPath (Join-Path $target "$($Configuration.ToLowerInvariant())\officegit.exe") -Destination $Core -Force }
    foreach ($plan in $plans) {
        if ($BuildOnly) {
            Copy-Item -LiteralPath $plan.BuiltDll -Destination $plan.Spec.Dll -Force
            Write-Host "Built $($plan.Spec.Dll) without registration."
            continue
        }
        $root = Open-Registry $plan.Arch
        try {
            $trees = Get-Trees $plan.Spec $root
            Copy-Item -LiteralPath $plan.BuiltDll -Destination $plan.Spec.Dll -Force
            Set-Registration $root $plan.Writes $trees $null
            Write-Host "Installed $($plan.Spec.ProgId) [$($plan.Arch)]"
        } finally { $root.Dispose() }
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
