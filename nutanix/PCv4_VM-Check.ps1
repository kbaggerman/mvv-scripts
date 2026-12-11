<#
.SYNOPSIS
    Standalone VM check. Does not load another script.
.DESCRIPTION
    Asks Prism Central v4 for power, guest tools, secure boot, disks, and NICs.
    -GuestCheck also reads the Windows power scheme and the display timeout with powercfg,
    which is the check from the 2019 power-settings post. -PowerOn turns a powered-off VM on
    first and honors -WhatIf. -GuestComputer runs that same powercfg check against one computer,
    including this workstation, without selecting a VM.
.PARAMETER SkipCertificateCheck
    Skip TLS certificate validation for Prism Central. Use this only in a lab with a
    self-signed certificate. Without it, the script validates the certificate.
.EXAMPLE
    .\PCv4_VM-Check.ps1 -PrismCentral pc -UserName svc -Password $secure -GuestComputer $env:COMPUTERNAME
.EXAMPLE
    .\PCv4_VM-Check.ps1 -PrismCentral pc -UserName svc -Password $secure -Name 'Win10*' -GuestCheck -PowerOn -WhatIf
.EXAMPLE
    .\PCv4_VM-Check.ps1 -PrismCentral pc -UserName svc -Password $secure -GuestComputer $env:COMPUTERNAME -SkipCertificateCheck

    Same run against a lab Prism Central with a self-signed certificate.
    The script accepts any certificate and prints a warning.
.NOTES
    Author : Kees Baggerman
    Date   : 2 December 2026
    Email  : k.baggerman@myvirtualvision.com
    Website: https://blog.myvirtualvision.com
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $true)][Alias('nxIP')][string] $PrismCentral,
    [Parameter(Mandatory = $true)][Alias('nxUser')][string] $UserName,
    [Parameter(Mandatory = $true)][Alias('nxPassword')][object] $Password,
    [string] $Name = '*',
    [string] $OutputPath = (Join-Path $env:TEMP 'PCv4-VM-Check'),
    [switch] $GuestCheck,
    [switch] $PowerOn,
    [string] $GuestComputer,
    [int] $Port = 9440,
    [switch] $SkipCertificateCheck
)
$ErrorActionPreference = 'Stop'
# Embedded Prism Central v4 client. This script does not load another file.

function Write-PCv4Log {
    param(
        [string] $Message,
        [ValidateSet('INFO', 'WARN', 'ERROR')]
        [string] $Severity = 'INFO'
    )
    $line = '{0} | {1} | {2}' -f (Get-Date -Format 'HH:mm:ss'), $Severity, $Message
    switch ($Severity) {
        'WARN'  { Write-Host $line -ForegroundColor Yellow }
        'ERROR' { Write-Host $line -ForegroundColor Red }
        default { Write-Host $line }
    }
}

function Initialize-PCv4 {
    param(
        [Parameter(Mandatory = $true)][string] $PrismCentral,
        [Parameter(Mandatory = $true)][string] $UserName,
        [Parameter(Mandatory = $true)][object] $Password,
        [int] $Port = 9440,
        [switch] $SkipCertificateCheck
    )
    $plain = if ($Password -is [securestring]) {
        [System.Net.NetworkCredential]::new('', $Password).Password
    } else {
        [string] $Password
    }
    [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
    $script:PCv4SkipCert = [bool] $SkipCertificateCheck
    if ($script:PCv4SkipCert) {
        Write-Warning 'Certificate validation for Prism Central is off (-SkipCertificateCheck).'
    }
    if ($script:PCv4SkipCert -and -not (Get-Command Invoke-WebRequest -ParameterName SkipCertificateCheck -ErrorAction SilentlyContinue)) {
        try {
            Add-Type -TypeDefinition @"
using System.Net;
using System.Security.Cryptography.X509Certificates;
public class TrustAllCertsPolicyPCv4 : ICertificatePolicy {
    public bool CheckValidationResult(ServicePoint srvPoint, X509Certificate certificate, WebRequest request, int certificateProblem) { return true; }
}
"@
        } catch { }
        [System.Net.ServicePointManager]::CertificatePolicy = New-Object TrustAllCertsPolicyPCv4
    }
    $script:PCv4Auth = 'Basic ' + [Convert]::ToBase64String([Text.Encoding]::ASCII.GetBytes("${UserName}:${plain}"))
    $script:PCv4Base = "https://${PrismCentral}:${Port}"
    $script:PCv4ObjectFv = 'v4.r0'
    $script:PCv4PrismCentral = $PrismCentral
    $script:PCv4Http = $null
}

function Get-PCv4Client {
    if ($script:PCv4Http) { return $script:PCv4Http }
    Add-Type -AssemblyName System.Net.Http
    $handler = [System.Net.Http.HttpClientHandler]::new()
    if ($script:PCv4SkipCert) {
        try {
            $acceptAny = [System.Net.Http.HttpClientHandler]::DangerousAcceptAnyServerCertificateValidator
            if ($acceptAny) { $handler.ServerCertificateCustomValidationCallback = $acceptAny }
        } catch { }
    }
    $client = [System.Net.Http.HttpClient]::new($handler)
    $client.Timeout = [TimeSpan]::FromSeconds(180)
    $script:PCv4Http = $client
    return $client
}

function Format-PCv4Error {
    param([string] $Body)
    if ([string]::IsNullOrWhiteSpace($Body)) { return 'Prism Central returned an empty error body.' }
    try { $parsed = $Body | ConvertFrom-Json } catch { return $Body }
    $messages = [System.Collections.Generic.List[string]]::new()
    $candidates = @()
    if ($parsed.data.error) { $candidates += @($parsed.data.error) }
    foreach ($item in $candidates) {
        if ($item.message) { $messages.Add([string] $item.message) }
        foreach ($validation in @($item.validationErrorMessages)) {
            if ($validation.message) { $messages.Add([string] $validation.message) }
        }
    }
    $unique = @($messages | Select-Object -Unique)
    if ($unique.Count -eq 0) { return $Body }
    return ($unique -join '; ')
}

function Invoke-PCv4 {
    param(
        [Parameter(Mandatory = $true)][string] $Path,
        [ValidateSet('GET', 'POST', 'DELETE')][string] $Method = 'GET',
        [object] $Body = $null,
        [string] $IfMatch,
        [int] $MaxRetries = 4
    )
    $uri = if ($Path.StartsWith('http')) { $Path } else { $script:PCv4Base + $Path }
    $requestId = [guid]::NewGuid().ToString()
    $client = Get-PCv4Client
    $attempt = 0
    while ($true) {
        $request = [System.Net.Http.HttpRequestMessage]::new([System.Net.Http.HttpMethod]::new($Method), $uri)
        [void]$request.Headers.TryAddWithoutValidation('Authorization', $script:PCv4Auth)
        [void]$request.Headers.TryAddWithoutValidation('Accept', 'application/json')
        [void]$request.Headers.TryAddWithoutValidation('NTNX-Request-Id', $requestId)
        if ($IfMatch) { [void]$request.Headers.TryAddWithoutValidation('If-Match', $IfMatch.Trim()) }
        if ($null -ne $Body) {
            $json = if ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 30 -Compress }
            $request.Content = [System.Net.Http.StringContent]::new($json, [Text.Encoding]::UTF8, 'application/json')
        }
        try {
            $response = $client.SendAsync($request).GetAwaiter().GetResult()
            $content = ''
            if ($response.Content) { $content = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult() }
            $status = [int] $response.StatusCode
            $headerMap = @{}
            foreach ($header in $response.Headers) { $headerMap[$header.Key] = ($header.Value -join ',') }
            $etag = $null
            foreach ($key in @($headerMap.Keys)) {
                if ($key -eq 'ETag') { $etag = [string] $headerMap[$key] }
            }
            if (($status -eq 429 -or $status -ge 500) -and $attempt -lt $MaxRetries) {
                $attempt++
                Start-Sleep -Seconds ([Math]::Min(2 * [Math]::Pow(2, $attempt - 1), 30))
                continue
            }
            if ($status -ge 400) { throw "HTTP $status $Method $Path failed: $(Format-PCv4Error $content)" }
            $parsed = $null
            if (-not [string]::IsNullOrWhiteSpace($content)) { $parsed = $content | ConvertFrom-Json }
            return [pscustomobject]@{ StatusCode = $status; Headers = $headerMap; Body = $parsed; ETag = $etag; Content = $content }
        } catch {
            if ($_.Exception.Message -match '^HTTP \d{3} ') { throw }
            $attempt++
            if ($_.Exception.Message -match 'Unable to connect|timed out|SSL connection|Connection refused' -and $attempt -le $MaxRetries) {
                Start-Sleep -Seconds 2
                continue
            }
            throw
        } finally {
            if ($request) { $request.Dispose() }
        }
    }
}

function Get-PCv4List {
    param([Parameter(Mandatory = $true)][string] $Path)
    $items = [System.Collections.Generic.List[object]]::new()
    $page = 0
    do {
        $join = if ($Path.Contains('?')) { '&' } else { '?' }
        $paged = '{0}{1}$page={2}&$limit=100' -f $Path, $join, $page
        $resp = Invoke-PCv4 -Path $paged
        $chunk = @()
        if ($null -ne $resp.Body.data) { $chunk = @($resp.Body.data) }
        foreach ($item in $chunk) { if ($null -ne $item) { $items.Add($item) } }
        $total = $resp.Body.metadata.totalAvailableResults
        $page++
    } while ($chunk.Count -eq 100 -and ($null -eq $total -or $items.Count -lt [int]$total) -and $page -lt 200)
    return $items
}

function Resolve-PCv4Version {
    param(
        [Parameter(Mandatory = $true)][string] $Label,
        [Parameter(Mandatory = $true)][string] $ProbePath,
        [switch] $Optional
    )
    foreach ($version in @('v4.3', 'v4.2', 'v4.1', 'v4.0')) {
        $path = $ProbePath.Replace('{version}', $version)
        try {
            $resp = Invoke-PCv4 -Path $path -MaxRetries 0
            if ($resp.StatusCode -eq 200) {
                Write-PCv4Log "$Label $version"
                return $version
            }
        } catch {
            if ($_.Exception.Message -match 'HTTP 404') { continue }
            if ($Optional) { return $null }
            throw
        }
    }
    if ($Optional) { return $null }
    throw "Prism Central does not expose a supported $Label API."
}

function Initialize-PCv4Apis {
    Write-PCv4Log "Connecting to $($script:PCv4PrismCentral)"
    $script:PCv4Vmm = Resolve-PCv4Version -Label 'vmm' -ProbePath '/api/vmm/{version}/ahv/config/vms?$limit=1'
    $script:PCv4Cluster = Resolve-PCv4Version -Label 'clustermgmt' -ProbePath '/api/clustermgmt/{version}/config/clusters?$limit=1'
    $script:PCv4Net = Resolve-PCv4Version -Label 'networking' -ProbePath '/api/networking/{version}/config/subnets?$limit=1'
    $script:PCv4Prism = Resolve-PCv4Version -Label 'prism tasks' -ProbePath '/api/prism/{version}/config/tasks?$limit=1'
    $script:PCv4Monitoring = Resolve-PCv4Version -Label 'monitoring' -ProbePath '/api/monitoring/{version}/serviceability/alerts?$limit=1' -Optional
    if ($script:PCv4Vmm -match 'v4\.(\d+)') { $script:PCv4ObjectFv = 'v4.r{0}' -f $Matches[1] }
}

function New-PCv4Object {
    param(
        [Parameter(Mandatory = $true)][string] $Type,
        [hashtable] $Properties = @{}
    )
    $obj = [ordered]@{
        '$objectType' = $Type
        '$reserved'   = [ordered]@{ '$fv' = $script:PCv4ObjectFv }
    }
    foreach ($key in $Properties.Keys) { $obj[$key] = $Properties[$key] }
    return $obj
}

function Wait-PCv4Task {
    param(
        [Parameter(Mandatory = $true)][string] $TaskId,
        [string] $Label = 'Task',
        [int] $TimeoutSec = 900
    )
    $encoded = [uri]::EscapeDataString($TaskId)
    $path = "/api/prism/$($script:PCv4Prism)/config/tasks/$encoded"
    $deadline = (Get-Date).AddSeconds($TimeoutSec)
    do {
        $task = (Invoke-PCv4 -Path $path).Body.data
        $status = [string] $task.status
        Write-PCv4Log "$Label $status ($($task.progressPercentage)%)"
        if ($status -eq 'SUCCEEDED') { return $task }
        if ($status -in @('FAILED', 'CANCELED')) {
            $detail = [string] $task.legacyErrorMessage
            foreach ($item in @($task.errorMessages)) { if ($item.message) { $detail = [string] $item.message } }
            if (-not $detail) { $detail = $status }
            throw "$Label failed: $detail"
        }
        if ((Get-Date) -ge $deadline) { throw "$Label did not finish within $TimeoutSec seconds." }
        Start-Sleep -Seconds 3
    } while ($true)
}

function Get-PCv4Clusters {
    return @(Get-PCv4List -Path "/api/clustermgmt/$($script:PCv4Cluster)/config/clusters")
}

function Get-PCv4AhvClusters {
    return @(Get-PCv4Clusters | Where-Object {
            @($_.config.clusterFunction) -notcontains 'PRISM_CENTRAL' -and
            @($_.config.hypervisorTypes) -contains 'AHV'
        })
}

function Get-PCv4Vms {
    param([string] $Filter)
    $path = "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms"
    if ($Filter) { $path += '?$filter=' + [uri]::EscapeDataString($Filter) }
    return @(Get-PCv4List -Path $path)
}

function Add-Finding {
    param($List, $Vm, $Cluster, $Check, $Ok, $Severity, $Detail)
    $List.Add([pscustomobject]@{
        Vm = $Vm; Cluster = $Cluster; Check = $Check
        Result = $(if ($Ok) { 'Pass' } else { 'Fail' })
        Severity = $(if ($Ok) { 'Info' } else { $Severity })
        Detail = $Detail
    }) | Out-Null
}
function Get-GuestPowerReport {
    param([string] $ComputerName)
    $read = {
        $scheme = @(powercfg /getactivescheme) -join ' '
        $display = @(powercfg /query SCHEME_CURRENT SUB_VIDEO VIDEOIDLE) -join "`n"
        $acNever = $display -match 'Current AC Power Setting Index:\s*0x0+\b'
        [pscustomobject]@{ Computer = $env:COMPUTERNAME; Scheme = $scheme.Trim(); DisplayNeverOnAc = [bool] $acNever }
    }
    $localNames = @('.', 'localhost', $env:COMPUTERNAME)
    if ($localNames -contains $ComputerName) {
        Write-PCv4Log "Reading the local power scheme on $env:COMPUTERNAME"
        return (& $read)
    }
    Write-PCv4Log "Reading the power scheme on $ComputerName"
    $remote = Invoke-Command -ComputerName $ComputerName -ScriptBlock $read -ErrorAction Stop
    $remote | Select-Object Computer, Scheme, DisplayNeverOnAc
}

Initialize-PCv4 -PrismCentral $PrismCentral -UserName $UserName -Password $Password -Port $Port -SkipCertificateCheck:$SkipCertificateCheck
Initialize-PCv4Apis
$clusterById = @{}
foreach ($c in @(Get-PCv4Clusters)) { if ($c.extId) { $clusterById[[string] $c.extId] = $c.name } }
$findings = [System.Collections.Generic.List[object]]::new()
$vms = @(Get-PCv4Vms | Where-Object { $_.name -like $Name })
foreach ($vm in $vms) {
    $clusterId = $vm.cluster.extId
    $cluster = if ($clusterId -and $clusterById.ContainsKey([string] $clusterId)) { $clusterById[[string] $clusterId] } else { '' }
    Add-Finding $findings $vm.name $cluster 'Power' ($vm.powerState -eq 'ON') 'Warning' ([string] $vm.powerState)
    $ngt = [bool] ($vm.guestTools.isInstalled -and $vm.guestTools.isEnabled)
    Add-Finding $findings $vm.name $cluster 'Guest tools' $ngt 'Warning' ("installed=$($vm.guestTools.isInstalled) enabled=$($vm.guestTools.isEnabled)")
    $secure = [bool] $vm.bootConfig.isSecureBootEnabled
    Add-Finding $findings $vm.name $cluster 'Secure Boot' $secure 'Warning' ([string] $vm.bootConfig.'$objectType')
    Add-Finding $findings $vm.name $cluster 'Memory overcommit off' (-not [bool] $vm.isMemoryOvercommitEnabled) 'Info' ([string] $vm.isMemoryOvercommitEnabled)
    Add-Finding $findings $vm.name $cluster 'CPU passthrough off' (-not [bool] $vm.isCpuPassthroughEnabled) 'Warning' ([string] $vm.isCpuPassthroughEnabled)
    Add-Finding $findings $vm.name $cluster 'Disk present' (@($vm.disks).Count -gt 0) 'Warning' ("disks=$(@($vm.disks).Count)")
    Add-Finding $findings $vm.name $cluster 'NIC present' (@($vm.nics).Count -gt 0) 'Warning' ("nics=$(@($vm.nics).Count)")
    $cdroms = @($vm.cdRoms | Where-Object { $null -ne $_ }).Count
    Add-Finding $findings $vm.name $cluster 'CD-ROM recorded' $true 'Info' ("cdroms=$cdroms")
    if ($GuestCheck) {
        if ([string] $vm.powerState -ne 'ON' -and $PowerOn) {
            if ($PSCmdlet.ShouldProcess($vm.name, 'Power on before the guest power-scheme check')) {
                $got = Invoke-PCv4 -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)"
                $powered = Invoke-PCv4 -Method POST -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)/`$actions/power-on" -IfMatch $got.ETag
                Wait-PCv4Task -TaskId ([string] $powered.Body.data.extId) -Label "Power on $($vm.name)" | Out-Null
            }
        }
        if ([string] $vm.powerState -eq 'ON' -or $PowerOn) {
            try {
                $guest = Get-GuestPowerReport -ComputerName $vm.name
                $detail = '{0}; display never on AC={1}' -f $guest.Scheme, $guest.DisplayNeverOnAc
                Add-Finding $findings $vm.name $cluster 'Windows power scheme' $true 'Info' $detail
                Write-PCv4Log "$($vm.name) : $detail"
            } catch {
                Add-Finding $findings $vm.name $cluster 'Windows power scheme' $false 'Warning' $_.Exception.Message
                Write-PCv4Log "$($vm.name) : guest power check failed: $($_.Exception.Message)" -Severity WARN
            }
        }
    }
}
if ($GuestComputer) {
    $guest = Get-GuestPowerReport -ComputerName $GuestComputer
    $detail = '{0}; display never on AC={1}' -f $guest.Scheme, $guest.DisplayNeverOnAc
    Add-Finding $findings $guest.Computer 'local' 'Windows power scheme' $true 'Info' $detail
    Write-PCv4Log "$($guest.Computer) : $detail"
}
New-Item -ItemType Directory -Force -Path $OutputPath | Out-Null
$file = Join-Path $OutputPath 'vm-check.csv'
$findings | Export-Csv -Path $file -NoTypeInformation -Encoding utf8
$failed = @($findings | Where-Object { $_.Result -eq 'Fail' }).Count
Write-PCv4Log "Checked $($vms.Count) VMs; $failed findings are not passing"
Write-PCv4Log "Wrote $file"
[pscustomobject]@{ Vms = $vms.Count; Findings = $findings.Count; Failed = $failed; Csv = $file }
