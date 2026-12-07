<#
.SYNOPSIS
    Reads the TLS certificate presented by Prism and can trust it on this computer.
.DESCRIPTION
    Replaces NTNX-PRISM-GetSSLCert.ps1 (July 2015). This is not a Prism Central API script.
    The certificate is read with SslStream. Import goes to TrustedPeople.
    -StoreLocation defaults to LocalMachine, as in 2015, and that store needs an elevated session.
    -UpdateHosts adds a hosts line only when -DnsName does not resolve and the line is not already there.
    -WhatIf does not change the store or the hosts file.
.PARAMETER PrismCentral
    Prism address.
.PARAMETER DnsName
    Name to resolve before any hosts-file edit.
.PARAMETER StoreLocation
    CurrentUser or LocalMachine. LocalMachine is the 2015 store and needs elevation.
.EXAMPLE
    .\GetPrismCertificate_2026.ps1 -PrismCentral pc.corp.local
.EXAMPLE
    .\GetPrismCertificate_2026.ps1 -PrismCentral pc.corp.local -DnsName pc.corp.local -ImportTrustedPeople -StoreLocation CurrentUser -UpdateHosts -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $true)][Alias('nxIP', 'ntnxIP')][string] $PrismCentral,
    [Alias('ntnxHostName')][string] $DnsName,
    [ValidateSet('CurrentUser', 'LocalMachine')]
    [string] $StoreLocation = 'LocalMachine',
    [int] $Port = 9440,
    [switch] $ImportTrustedPeople,
    [switch] $UpdateHosts
)
$ErrorActionPreference = 'Stop'

function Write-CertLog {
    param([string] $Message)
    Write-Host ('{0} | INFO | {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
}

if ($ImportTrustedPeople -and $StoreLocation -eq 'LocalMachine') {
    Write-CertLog 'LocalMachine\TrustedPeople needs an elevated session.'
}

$tcp = [System.Net.Sockets.TcpClient]::new()
$tcp.Connect($PrismCentral, $Port)
$ssl = [System.Net.Security.SslStream]::new($tcp.GetStream(), $false, { param($sender, $certificate, $chain, $errors) return $true })
$ssl.AuthenticateAsClient($(if ($DnsName) { $DnsName } else { $PrismCentral }))
$cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($ssl.RemoteCertificate)
$ssl.Dispose()
$tcp.Dispose()
Write-CertLog "Certificate $($cert.Subject) thumbprint $($cert.Thumbprint)"

$imported = 'NotRequested'
if ($ImportTrustedPeople) {
    if ($PSCmdlet.ShouldProcess("$StoreLocation\TrustedPeople", "Import $($cert.Thumbprint)")) {
        $store = [System.Security.Cryptography.X509Certificates.X509Store]::new('TrustedPeople', $StoreLocation)
        $store.Open('ReadWrite')
        $store.Add($cert)
        $store.Close()
        $imported = 'Imported'
        Write-CertLog "Imported into $StoreLocation\TrustedPeople"
    } else {
        $imported = 'WhatIf'
    }
}

$hostsAction = 'NotRequested'
if ($UpdateHosts) {
    if (-not $DnsName) { throw 'DnsName is required with -UpdateHosts.' }
    $resolved = $false
    try {
        $answers = @(Resolve-DnsName -Name $DnsName -ErrorAction Stop | Where-Object { $_.IPAddress })
        $resolved = $answers.Count -gt 0
    } catch {
        $resolved = $false
    }
    if ($resolved) {
        $hostsAction = 'Skipped'
        Write-CertLog "$DnsName already resolves. The hosts file was not changed."
    } else {
        $hostsPath = Join-Path $env:SystemRoot 'System32\drivers\etc\hosts'
        $entry = "$PrismCentral $DnsName"
        $existing = @(Get-Content -LiteralPath $hostsPath -ErrorAction SilentlyContinue)
        $already = @($existing | Where-Object { $_.Trim() -eq $entry })
        if ($already.Count -gt 0) {
            $hostsAction = 'Skipped'
            Write-CertLog "Hosts entry already present for $DnsName"
        } elseif ($PSCmdlet.ShouldProcess($hostsPath, "Add $entry")) {
            Add-Content -LiteralPath $hostsPath -Value $entry
            $hostsAction = 'Updated'
            Write-CertLog "Added hosts entry for $DnsName"
        } else {
            $hostsAction = 'WhatIf'
        }
    }
}

[pscustomobject]@{
    Address    = $PrismCentral
    Subject    = [string] $cert.Subject
    Issuer     = [string] $cert.Issuer
    Thumbprint = [string] $cert.Thumbprint
    NotAfter   = $cert.NotAfter
    Store      = $StoreLocation
    Import     = $imported
    Hosts      = $hostsAction
}
