<#
.SYNOPSIS
    Reads the vCenter TLS certificate and can trust the name on this computer.
.DESCRIPTION
    Replaces the February 2015 XenDesktop script. The post asked for a vCenter address and FQDN,
    checked whether the name resolved, added a hosts entry when it did not, and imported the
    certificate into the computer Trusted People store.
    The certificate is read with SslStream from the FQDN when that name resolves, and from the IP only when it does not.
    Import goes to TrustedPeople. -StoreLocation defaults to LocalMachine, as in 2015, and that store needs an elevated session.
    A hosts line is added only when the name does not resolve and the line is not already in the file.
    -WhatIf does not change the hosts file or the certificate store.
    XenDesktop is not contacted. The old parameter names -vcIP and -vcHostName still work.
.PARAMETER VCenterIP
    Address of vCenter.
.PARAMETER VCenterFqdn
    Name XenDesktop uses for vCenter.
.PARAMETER StoreLocation
    CurrentUser or LocalMachine. LocalMachine is the 2015 store and needs elevation.
.EXAMPLE
    .\Get-vCenterCertificate_2026.ps1 -VCenterIP 10.0.0.1 -VCenterFqdn vc.corp.local
.EXAMPLE
    .\Get-vCenterCertificate_2026.ps1 -VCenterIP 10.0.0.1 -VCenterFqdn vc.corp.local -UpdateHosts -ImportTrustedPeople -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $true)]
    [Alias('vcIP')]
    [string] $VCenterIP,
    [Parameter(Mandatory = $true)]
    [Alias('vcHostName')]
    [string] $VCenterFqdn,
    [ValidateSet('CurrentUser', 'LocalMachine')]
    [string] $StoreLocation = 'LocalMachine',
    [int] $Port = 443,
    [switch] $UpdateHosts,
    [switch] $ImportTrustedPeople
)
$ErrorActionPreference = 'Stop'

function Write-JobLog {
    param([string] $Message)
    Write-Host ('{0} | INFO | {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
}

$nameResolves = $false
try {
    $answers = @(Resolve-DnsName -Name $VCenterFqdn -ErrorAction Stop | Where-Object { $_.IPAddress })
    $nameResolves = $answers.Count -gt 0
} catch {
    $nameResolves = $false
}
Write-JobLog "Name $VCenterFqdn resolves: $nameResolves"

$hostsPath = Join-Path $env:SystemRoot 'System32\drivers\etc\hosts'
$entry = "$VCenterIP $VCenterFqdn"
$hostsHasEntry = @($(if (Test-Path -LiteralPath $hostsPath) { Get-Content -LiteralPath $hostsPath }) | Where-Object { $_.Trim() -eq $entry }).Count -gt 0
$hostsAction = 'NotRequested'
if (-not $nameResolves -and $UpdateHosts) {
    if ($hostsHasEntry) {
        $hostsAction = 'Skipped'
        Write-JobLog "Hosts entry already present for $VCenterFqdn"
    } elseif ($PSCmdlet.ShouldProcess($hostsPath, "Add $entry")) {
        Add-Content -LiteralPath $hostsPath -Value $entry -Encoding ascii
        $hostsHasEntry = $true
        $hostsAction = 'Updated'
        Write-JobLog "Added hosts entry for $VCenterFqdn"
    } else {
        $hostsAction = 'WhatIf'
    }
} elseif (-not $nameResolves) {
    $hostsAction = 'Skipped'
    Write-JobLog 'The name does not resolve. Pass -UpdateHosts to add a hosts entry.'
}

$connectTo = if ($nameResolves -or $hostsHasEntry) { $VCenterFqdn } else { $VCenterIP }
Write-JobLog "Connecting to $connectTo`:$Port"
$tcp = [System.Net.Sockets.TcpClient]::new()
$tcp.Connect($connectTo, $Port)
$ssl = [System.Net.Security.SslStream]::new($tcp.GetStream(), $false, { param($sender, $certificate, $chain, $errors) return $true })
$ssl.AuthenticateAsClient($connectTo)
$cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($ssl.RemoteCertificate)
$ssl.Dispose()
$tcp.Dispose()
Write-JobLog "Certificate $($cert.Subject) thumbprint $($cert.Thumbprint)"

$imported = 'NotRequested'
if ($ImportTrustedPeople) {
    if ($StoreLocation -eq 'LocalMachine') { Write-JobLog 'LocalMachine\TrustedPeople needs an elevated session.' }
    if ($PSCmdlet.ShouldProcess("$StoreLocation\TrustedPeople", "Import $($cert.Thumbprint)")) {
        $store = [System.Security.Cryptography.X509Certificates.X509Store]::new('TrustedPeople', $StoreLocation)
        $store.Open('ReadWrite')
        $store.Add($cert)
        $store.Close()
        $imported = 'Imported'
        Write-JobLog "Imported into $StoreLocation\TrustedPeople"
    } else {
        $imported = 'WhatIf'
    }
}

[pscustomobject]@{
    Address    = $VCenterIP
    Fqdn       = $VCenterFqdn
    Resolves   = $nameResolves
    Subject    = [string] $cert.Subject
    Thumbprint = [string] $cert.Thumbprint
    NotAfter   = $cert.NotAfter
    Connected  = $connectTo
    Store      = $StoreLocation
    Import     = $imported
    Hosts      = $hostsAction
}
