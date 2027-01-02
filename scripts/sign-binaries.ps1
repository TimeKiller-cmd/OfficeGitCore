[CmdletBinding()]
param(
    [Parameter(Mandatory)]
    [string[]] $Paths,
    [string] $Subject = 'CN=OfficeGit Local Code Signing',
    [string] $Thumbprint = '',
    [switch] $CreateIfMissing
)

$ErrorActionPreference = 'Stop'

$cert = $null
if ($Thumbprint) {
    $cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object { $_.Thumbprint -eq $Thumbprint } | Select-Object -First 1
} else {
    $cert = Get-ChildItem Cert:\CurrentUser\My -CodeSigningCert | Where-Object { $_.Subject -eq $Subject } | Sort-Object NotAfter -Descending | Select-Object -First 1
}

if (-not $cert) {
    if (-not $CreateIfMissing) {
        throw "Code signing certificate not found ($Subject). Re-run with -CreateIfMissing to generate a per-user self-signed certificate."
    }
    $cert = New-SelfSignedCertificate -Type CodeSigningCert -Subject $Subject -CertStoreLocation 'Cert:\CurrentUser\My' -NotAfter (Get-Date).AddYears(5)
}

$results = @()
foreach ($p in $Paths) {
    $resolved = (Resolve-Path -LiteralPath $p).ProviderPath
    $sig = Set-AuthenticodeSignature -FilePath $resolved -Certificate $cert -HashAlgorithm SHA256
    if ($sig.Status -eq 'NotSigned' -or $sig.Status -eq 'HashMismatch') {
        throw "Signing failed for $resolved`: $($sig.Status) ($($sig.StatusMessage))"
    }
    $results += [pscustomobject]@{
        Path = $resolved
        Status = $sig.Status.ToString()
        Thumbprint = $cert.Thumbprint
    }
}

$results | Format-Table -AutoSize
