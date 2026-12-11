<#
.SYNOPSIS
    Lists GPU profiles and the AHV VMs that have a GPU assigned.
.DESCRIPTION
    Replaces Find_VMwGPUv2.ps1 (v3 host gpu_list plus snapin VM filter).
    Profiles: clustermgmt virtual-gpu-profiles and physical-gpu-profiles.
    Assigned GPUs: the gpus array on each v4 VM.
.PARAMETER SkipCertificateCheck
    Skip TLS certificate validation for Prism Central. Use this only in a lab with a
    self-signed certificate. Without it, the script validates the certificate.
.EXAMPLE
    .\PCv4_GPU-Inventory.ps1 -PrismCentral pc -UserName svc -Password $secure -OutputPath .\out
.EXAMPLE
    .\PCv4_GPU-Inventory.ps1 -PrismCentral pc -UserName svc -Password $secure -OutputPath .\out -SkipCertificateCheck

    Same run against a lab Prism Central with a self-signed certificate.
    The script accepts any certificate and prints a warning.
.NOTES
    Author : Kees Baggerman
    Date   : 2 December 2026
    Email  : k.baggerman@myvirtualvision.com
    Website: https://blog.myvirtualvision.com
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][Alias('nxIP')][string] $PrismCentral,
    [Parameter(Mandatory = $true)][Alias('nxUser')][string] $UserName,
    [Parameter(Mandatory = $true)][Alias('nxPassword')][object] $Password,
    [string] $OutputPath = (Join-Path $env:TEMP 'PCv4-GPU-Inventory'),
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
Initialize-PCv4 -PrismCentral $PrismCentral -UserName $UserName -Password $Password -Port $Port -SkipCertificateCheck:$SkipCertificateCheck
Initialize-PCv4Apis
$clusterById = @{}
$clusters = @(Get-PCv4AhvClusters)
foreach ($cluster in $clusters) { $clusterById[$cluster.extId] = $cluster.name }

$profileRows = foreach ($cluster in $clusters) {
    foreach ($kind in @('virtual-gpu-profiles', 'physical-gpu-profiles')) {
        $path = "/api/clustermgmt/$($script:PCv4Cluster)/config/clusters/$($cluster.extId)/$kind"
        try {
            foreach ($item in @(Get-PCv4List -Path $path)) {
                $cfg = $item.virtualGpuConfig
                if (-not $cfg) { $cfg = $item.physicalGpuConfig }
                [pscustomobject]@{
                    Cluster = $cluster.name
                    Kind = $kind
                    Name = $(if ($cfg.deviceName) { $cfg.deviceName } else { $item.name })
                    DeviceId = $cfg.deviceId
                    Vendor = $cfg.vendorName
                    FrameBufferBytes = $cfg.frameBufferSizeBytes
                }
            }
        } catch {
            if ($_.Exception.Message -notmatch 'HTTP 404') { throw }
            Write-PCv4Log "$kind is not available on $($cluster.name)" -Severity WARN
        }
    }
}
$vmRows = foreach ($vm in @(Get-PCv4Vms)) {
    foreach ($gpu in @($vm.gpus)) {
        if (-not $gpu) { continue }
        [pscustomobject]@{
            Vm = $vm.name
            Cluster = $clusterById[$vm.cluster.extId]
            Mode = [string] $gpu.mode
            Vendor = [string] $gpu.vendor
            DeviceId = $gpu.deviceId
            Name = [string] $gpu.name
        }
    }
}
$profileRows = @($profileRows | Where-Object { $null -ne $_ })
$vmRows = @($vmRows | Where-Object { $null -ne $_ })
New-Item -ItemType Directory -Force -Path $OutputPath | Out-Null
$profileFile = Join-Path $OutputPath 'gpu-profiles.csv'
$vmFile = Join-Path $OutputPath 'gpu-vms.csv'
$profileRows | Export-Csv -Path $profileFile -NoTypeInformation -Encoding utf8
$vmRows | Export-Csv -Path $vmFile -NoTypeInformation -Encoding utf8
Write-PCv4Log "Profiles $($profileRows.Count); VMs with a GPU $($vmRows.Count)"
Write-PCv4Log "Wrote $profileFile"
[pscustomobject]@{ Profiles = $profileRows.Count; Assigned = $vmRows.Count; ProfileCsv = $profileFile; VmCsv = $vmFile }
