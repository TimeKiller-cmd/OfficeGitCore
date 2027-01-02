$ErrorActionPreference = 'Stop'
$Repo = Split-Path -Parent $PSScriptRoot
$Install = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'OfficeGit'
$Core = Join-Path $Install 'officegit.exe'
function Get-Spec($Name) {
    $prefix,$app,$exe,$ext,$parent,$arg = switch ($Name) {
        excel { 'Excel','Excel','EXCEL','xlsx','Office\Excel','/x' }
        ppt { 'Ppt','PowerPoint','POWERPNT','pptx','Office\PowerPoint','' }
        visio { 'Visio','Visio','VISIO','vsdx','Visio','' }
        word { 'Word','Word','WINWORD','docx','Office\Word','/w' }
    }
    $assembly = 'OfficeGit.{0}Addin' -f $prefix
    $source = Join-Path $Repo "addins\$Name-ui"
    $classes = @{}
    foreach ($file in @(Get-ChildItem -LiteralPath $source -Filter '*.cs' -File -ErrorAction SilentlyContinue)) {
        foreach ($match in [regex]::Matches([IO.File]::ReadAllText($file.FullName), '(?m)(?<attrs>(?:^[ \t]*\[[^\r\n]+\][ \t]*\r?\n)+)[ \t]*public\s+(?:(?:sealed|partial)\s+)*class\s+(?<type>\w+)')) {
            $attrs = $match.Groups['attrs'].Value
            $prog = [regex]::Match($attrs, 'ProgId\("([^"]+)"\)').Groups[1].Value
            if ($prog -notin @("$assembly.Connect", "$assembly.HistoryPane")) { continue }
            $guid = [regex]::Match($attrs, 'Guid\("([^"]+)"\)').Groups[1].Value
            if ($classes.ContainsKey($prog)) { throw "Duplicate COM class: $prog" }
            $classes[$prog] = @{ Clsid=([guid]$guid).ToString('B'); Type="$assembly.$($match.Groups['type'].Value)" }
        }
    }
    [pscustomobject]@{
        Name=$Name; App=$app; Exe=$exe; Ext=$ext; Arg=$arg; Assembly=$assembly; Classes=$classes
        ProgId="$assembly.Connect"; OfficeKey="Software\Microsoft\$parent\Addins\$assembly.Connect"
        Project=(Join-Path $source "$assembly.csproj"); Dll=(Join-Path $Install "$assembly.dll")
        Ready=((Test-Path -LiteralPath (Join-Path $source "$assembly.csproj") -PathType Leaf) -and $classes.ContainsKey("$assembly.Connect"))
    }
}
function Get-Office($Spec) {
    $config = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue
    $bases = @($config.InstallationPath, "$env:ProgramW6432\Microsoft Office", "$env:ProgramFiles\Microsoft Office", ((Get-Item Env:'ProgramFiles(x86)' -ErrorAction SilentlyContinue).Value + '\Microsoft Office'))
    $path = foreach ($base in ($bases | Where-Object { $_ -and [IO.Path]::IsPathRooted($_) })) {
        foreach ($officeDir in 'root\Office16','Office16') {
            $candidate = Join-Path $base "$officeDir\$($Spec.Exe).EXE"
            if (Test-Path -LiteralPath $candidate -PathType Leaf) { $candidate; break }
        }
    }
    $path = $path | Select-Object -First 1
    $arch = $null
    $version = $null
    if ($path) {
        $reader = [IO.BinaryReader]::new([IO.File]::OpenRead($path))
        try {
            $reader.BaseStream.Position = 0x3c
            $reader.BaseStream.Position = $reader.ReadInt32()
            if ($reader.ReadUInt32() -ne 0x4550) { throw "Invalid Office PE: $path" }
            $arch = switch ($reader.ReadUInt16()) { 0x8664 { 'x64' }; 0x14c { 'x86' } }
        } finally { $reader.Dispose() }
        $version = [Diagnostics.FileVersionInfo]::GetVersionInfo($path).FileVersion
    }
    [pscustomobject]@{ Path=$path; Arch=$arch; Version=$version; Products=[string]$config.ProductReleaseIds }
}
function Open-Registry($Arch, $Hive='CurrentUser') {
    $view = if ($Arch -eq 'x64') { 'Registry64' } else { 'Registry32' }
    [Microsoft.Win32.RegistryKey]::OpenBaseKey($Hive,$view)
}
function Test-Key($Root,$Path) {
    $key = $Root.OpenSubKey($Path)
    if (!$key) { return $false }
    $key.Dispose()
    return $true
}
function Get-Default($Root,$Path) {
    $key = $Root.OpenSubKey($Path)
    if ($key) { try { $key.GetValue('') } finally { $key.Dispose() } }
}
function Get-Trees($Spec,$Root) {
    $trees = [ordered]@{}
    $trees[$Spec.OfficeKey] = $Spec.ProgId
    foreach ($prog in @($Spec.ProgId,"$($Spec.Assembly).HistoryPane")) {
        if ($prog -eq 'WordGit.Connect' -or $prog -notmatch '^OfficeGit\.(Excel|Ppt|Visio|Word)Addin\.(Connect|HistoryPane)$') { throw "Forbidden ProgID: $prog" }
        $progKey = "Software\Classes\$prog"
        $linked = Get-Default $Root "$progKey\CLSID"
        $class = $Spec.Classes[$prog]
        if (!$class -and !$linked -and $prog -ne $Spec.ProgId) { continue }
        $trees[$progKey] = $prog
        if (!$class -and !$linked) { continue }
        $id = if ($class) { $class.Clsid } else { ([guid]$linked).ToString('B') }
        if ($linked -and [guid]$linked -ne [guid]$id) { throw "Conflicting CLSID for $prog" }
        $classKey = "Software\Classes\CLSID\$id"
        if ((Test-Key $Root $classKey) -and (Get-Default $Root "$classKey\ProgId") -ne $prog) { throw "Unowned CLSID: $id ($prog)" }
        if ($trees.Contains($classKey)) { throw "Duplicate CLSID: $id" }
        $trees[$classKey] = $prog
    }
    $trees
}
function Get-Writes($Spec,$Dll,$CodeBase) {
    $assembly = [Reflection.Assembly]::ReflectionOnlyLoad([IO.File]::ReadAllBytes($Dll))
    $name = $assembly.GetName()
    if ($name.Name -ne $Spec.Assembly) { throw "Unexpected DLL: $Dll" }
    $writes = [ordered]@{}
    foreach ($prog in $Spec.Classes.Keys) {
        $class = $Spec.Classes[$prog]
        $key = "Software\Classes\CLSID\$($class.Clsid)"
        $progKey = "Software\Classes\$prog"
        $server = @{ Class=$class.Type; Assembly=$name.FullName; RuntimeVersion=$assembly.ImageRuntimeVersion; CodeBase=([uri]$CodeBase).AbsoluteUri }
        $writes[$key] = @{ ''=$class.Type }
        $writes["$key\ProgId"] = @{ ''=$prog }
        $writes["$key\InprocServer32\$($name.Version)"] = $server.Clone()
        $server[''] = 'mscoree.dll'
        $server.ThreadingModel = 'Both'
        $writes["$key\InprocServer32"] = $server
        $writes[$progKey] = @{ ''=$class.Type }
        $writes["$progKey\CLSID"] = @{ ''=$class.Clsid }
        if ($prog -like '*.HistoryPane') { $writes["$key\Control"] = @{} }
    }
    $writes[$Spec.OfficeKey] = @{ FriendlyName='OfficeGit'; Description="OfficeGit $($Spec.App) version control"; LoadBehavior=3 }
    $writes
}
function Set-Registration($Root,$Writes,$Trees,$Parents) {
    foreach ($path in $Writes.Keys) {
        $allowed = @($Trees.Keys | Where-Object { $path -eq $_ -or $path.StartsWith("$_\",[StringComparison]::OrdinalIgnoreCase) })
        if ($path -match '(^|\\)WordGit\.Connect(\\|$)' -or $allowed.Count -ne 1) { throw "Forbidden registry path: $path" }
        if ($null -ne $Parents) {
            $parent = Split-Path -Parent $path
            while ($parent -and !(Test-Key $Root $parent)) {
                if (!$Parents.Contains($parent)) { $Parents.Add($parent) }
                $parent = Split-Path -Parent $parent
            }
        }
        $key = $Root.CreateSubKey($path)
        try { foreach ($value in $Writes[$path].GetEnumerator()) { $key.SetValue($value.Key,$value.Value) } }
        finally { $key.Dispose() }
    }
}
function Show-Keys($Trees,$Arch,$Write) {
    foreach ($path in $Trees.Keys) {
        $verb = if ($Write) { 'WRITE' } else { 'REMOVE TREE' }
        Write-Host "$verb HKCU [$Arch]\$path"
        if ($Write -and $path -like '*\CLSID\{*}') {
            Write-Host '  ProgId; InprocServer32; InprocServer32\<assembly-version>'
            if ($Trees[$path] -like '*.HistoryPane') { Write-Host '  Control' }
        } elseif ($Write -and $path -like 'Software\Classes\*') { Write-Host '  CLSID' }
    }
}
function Assert-PlainPath($Path) {
    while ($Path) {
        $item = Get-Item -LiteralPath $Path -Force -ErrorAction SilentlyContinue
        if ($item -and ($item.Attributes -band [IO.FileAttributes]::ReparsePoint)) { throw "Refusing reparse point: $Path" }
        $Path = Split-Path -Parent $Path
    }
}
function Enter-AddinLock {
    $sid = [Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    $mutex = [Threading.Mutex]::new($false,"Global\OfficeGit.Addins.$sid")
    try {
        try { $locked = $mutex.WaitOne(0) } catch [Threading.AbandonedMutexException] { $locked = $true }
        if (!$locked) { throw 'Another OfficeGit maintenance operation is active.' }
        $mutex
    } catch { $mutex.Dispose(); throw }
}
