<#
.SYNOPSIS
    Adds a CD-ROM and mounts an ISO on one or more AHV VMs with the Prism Central v4 API.
.DESCRIPTION
    Replaces AddISOToExistingVMwithWildCard.ps1 (Connect-NTNXCluster, Get-NTNXVM, Get-NTNXImage, Add-NTNXVMDisk).
    The ISO is an image of type ISO_IMAGE from GET /api/vmm/v4.x/content/images.
    The drive is created with POST /api/vmm/v4.x/ahv/config/vms/{vmExtId}/cd-roms.
.PARAMETER Name
    VM name wildcard. * and ? are supported.
.PARAMETER IsoName
    Image name of the ISO to mount. The match is exact.
.PARAMETER SkipCertificateCheck
    Skip TLS certificate validation for Prism Central. Use this only in a lab with a
    self-signed certificate. Without it, the script validates the certificate.
.EXAMPLE
    .\PCv4_AddIsoToVM.ps1 -PrismCentral pc.corp.local -UserName svc -Password $secure -Name 'app*' -IsoName virtio.iso
.EXAMPLE
    .\PCv4_AddIsoToVM.ps1 -PrismCentral pc.corp.local -UserName svc -Password $secure -Name 'app*' -IsoName virtio.iso -SkipCertificateCheck

    Same run against a lab Prism Central with a self-signed certificate.
    The script accepts any certificate and prints a warning.
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $true)][Alias('nxIP')][string] $PrismCentral,
    [Parameter(Mandatory = $true)][Alias('nxUser')][string] $UserName,
    [Parameter(Mandatory = $true)][Alias('nxPassword')][object] $Password,
    [Parameter(Mandatory = $true)][string] $Name,
    [Parameter(Mandatory = $true)][string] $IsoName,
    [string] $ClusterName,
    [int] $Port = 9440,
    [switch] $SkipCertificateCheck
)
$ErrorActionPreference = 'Stop'
# Embedded Prism Central v4 client. This script does not load another file.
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
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingUsernameAndPasswordParams', '', Justification = 'Prism Central basic authentication uses both values.')]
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

$clusters = @(Get-PCv4AhvClusters)
if ($ClusterName) {
    $clusters = @($clusters | Where-Object { $_.name -eq $ClusterName })
    if ($clusters.Count -ne 1) { throw "No AHV cluster named '$ClusterName'." }
}
$clusterIds = @($clusters | ForEach-Object { $_.extId })
$images = @(Get-PCv4List -Path "/api/vmm/$($script:PCv4Vmm)/content/images")
$isoMatches = @($images | Where-Object { $_.name -eq $IsoName -and $_.type -eq 'ISO_IMAGE' })
if ($isoMatches.Count -eq 0) { throw "No ISO image named '$IsoName'." }
$iso = $isoMatches | Sort-Object lastUpdateTime -Descending | Select-Object -First 1
Write-PCv4Log "ISO $($iso.name) ($($iso.extId))"

$vms = @(Get-PCv4Vms | Where-Object { $_.name -like $Name -and $clusterIds -contains $_.cluster.extId })
if ($vms.Count -eq 0) { throw "No VM matching '$Name'." }
Write-PCv4Log "Matched $($vms.Count) VM(s)"

$results = foreach ($vm in $vms) {
    $cdRoms = @($vm.cdRoms)
    $used = @($cdRoms | ForEach-Object { $_.diskAddress.index })
    $index = 0
    while ($used -contains $index) { $index++ }
    $size = 1
    if ($iso.sizeBytes) { $size = [int64] $iso.sizeBytes }
    if ($size -lt 1) { $size = 1 }
    $body = New-PCv4Object -Type 'vmm.v4.ahv.config.CdRom' -Properties @{
        diskAddress = New-PCv4Object -Type 'vmm.v4.ahv.config.CdRomAddress' -Properties @{
            busType = 'SATA'
            index   = $index
        }
        backingInfo = New-PCv4Object -Type 'vmm.v4.ahv.config.VmDisk' -Properties @{
            diskSizeBytes = $size
            dataSource    = @{
                reference = New-PCv4Object -Type 'vmm.v4.ahv.config.ImageReference' -Properties @{
                    imageExtId = [string] $iso.extId
                }
            }
        }
    }
    if (-not $PSCmdlet.ShouldProcess($vm.name, "Mount $($iso.name) on SATA CD-ROM $index")) {
        [pscustomobject]@{ Vm = $vm.name; ExtId = $vm.extId; Iso = $iso.name; CdRomIndex = $index; Action = 'WhatIf' }
        continue
    }
    $path = "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)/cd-roms"
    $created = Invoke-PCv4 -Method POST -Path $path -Body $body
    $taskId = [string] $created.Body.data.extId
    if (-not $taskId) { throw "Prism Central did not return a task for $($vm.name)." }
    Wait-PCv4Task -TaskId $taskId -Label "ISO $($vm.name)" | Out-Null
    $after = (Invoke-PCv4 -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)").Body.data
    $count = if ($null -eq $after.cdRoms) { 0 } else { @($after.cdRoms).Count }
    Write-PCv4Log "Mounted $($iso.name) on $($vm.name) (cdroms=$count)"
    [pscustomobject]@{ Vm = $vm.name; ExtId = $vm.extId; Iso = $iso.name; CdRomIndex = $index; CdRomCount = $count; Action = 'Mounted' }
}
$results
