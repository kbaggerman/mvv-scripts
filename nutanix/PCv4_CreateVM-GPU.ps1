<#
.SYNOPSIS
    Creates an AHV VM with a GPU profile, or lists the profiles Prism Central is offering.
.DESCRIPTION
    Replaces CreateVM_InclGPU.ps1 (snapin create plus a v3 host gpu_list update).
    Profiles come from:
      GET /api/clustermgmt/v4.x/config/clusters/{extId}/virtual-gpu-profiles
      GET /api/clustermgmt/v4.x/config/clusters/{extId}/physical-gpu-profiles
    The VM is created with POST /api/vmm/v4.x/ahv/config/vms and a gpus entry
    (mode, deviceId, vendor).
.PARAMETER ListProfiles
    Print the GPU profiles and do not create a VM.
.PARAMETER GpuProfile
    Profile name to assign, matched against deviceName or name.
.PARAMETER SkipCertificateCheck
    Skip TLS certificate validation for Prism Central. Use this only in a lab with a
    self-signed certificate. Without it, the script validates the certificate.
.EXAMPLE
    .\PCv4_CreateVM-GPU.ps1 -PrismCentral pc -UserName svc -Password $secure -ListProfiles
.EXAMPLE
    .\PCv4_CreateVM-GPU.ps1 -PrismCentral pc -UserName svc -Password $secure -ListProfiles -SkipCertificateCheck

    Same run against a lab Prism Central with a self-signed certificate.
    The script accepts any certificate and prints a warning.
.NOTES
    Author : Kees Baggerman
    Date   : 2 December 2026
    Email  : k.baggerman@myvirtualvision.com
    Website: https://blog.myvirtualvision.com
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $true)][Alias('nxIP')][string] $PrismCentral,
    [Parameter(Mandatory = $true)][Alias('nxUser')][string] $UserName,
    [Parameter(Mandatory = $true)][Alias('nxPassword')][object] $Password,
    [string] $Name,
    [int] $MemoryGB = 4,
    [int] $NumSockets = 2,
    [string] $ClusterName,
    [string] $SubnetName,
    [string] $ContainerName,
    [int] $DiskSizeGB = 20,
    [string] $GpuProfile,
    [switch] $ListProfiles,
    [switch] $NoPowerOn,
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
function Get-ProfileRows {
    param($Cluster, [string] $Kind)
    $path = "/api/clustermgmt/$($script:PCv4Cluster)/config/clusters/$($Cluster.extId)/$Kind"
    try {
        return @(Get-PCv4List -Path $path | ForEach-Object {
            $cfg = $_.virtualGpuConfig
            if (-not $cfg) { $cfg = $_.physicalGpuConfig }
            [pscustomobject]@{
                Cluster    = $Cluster.name
                Kind       = $Kind
                Name       = $(if ($cfg.deviceName) { $cfg.deviceName } elseif ($_.name) { $_.name } else { $cfg.type })
                DeviceId   = $cfg.deviceId
                Vendor     = $cfg.vendorName
                Mode       = $(if ($Kind -eq 'virtual-gpu-profiles') { 'VIRTUAL' } else { 'PASSTHROUGH_GRAPHICS' })
                FrameBytes = $cfg.frameBufferSizeBytes
            }
        })
    } catch {
        if ($_.Exception.Message -match 'HTTP 404') {
            Write-PCv4Log "No $Kind on $($Cluster.name)" -Severity WARN
            return @()
        }
        throw
    }
}

Initialize-PCv4 -PrismCentral $PrismCentral -UserName $UserName -Password $Password -Port $Port -SkipCertificateCheck:$SkipCertificateCheck
Initialize-PCv4Apis
$clusters = @(Get-PCv4AhvClusters)
if ($ClusterName) { $clusters = @($clusters | Where-Object { $_.name -eq $ClusterName }) }
if ($clusters.Count -eq 0) { throw 'No matching AHV cluster.' }

$profiles = foreach ($cluster in $clusters) {
    Get-ProfileRows -Cluster $cluster -Kind 'virtual-gpu-profiles'
    Get-ProfileRows -Cluster $cluster -Kind 'physical-gpu-profiles'
}
$profiles = @($profiles | Where-Object { $null -ne $_ })
Write-PCv4Log "Found $($profiles.Count) GPU profile(s)"
if ($ListProfiles -or -not $GpuProfile) {
    if ($profiles.Count -eq 0) { Write-PCv4Log 'This Prism Central has no GPU profiles.' }
    $profiles
    if (-not $GpuProfile) { return }
}

$vmProfile = @($profiles | Where-Object { $_.Name -eq $GpuProfile }) | Select-Object -First 1
if (-not $vmProfile) { throw "No GPU profile named '$GpuProfile'." }
if (-not $Name -or -not $SubnetName) { throw 'Pass -Name and -SubnetName to create a GPU VM.' }
$cluster = @($clusters | Where-Object { $_.name -eq $vmProfile.Cluster }) | Select-Object -First 1
$vendor = switch -Regex ([string] $vmProfile.Vendor) {
    'NVIDIA' { 'NVIDIA' }
    'AMD' { 'AMD' }
    'INTEL' { 'INTEL' }
    default { 'NVIDIA' }
}
$containers = @(Get-PCv4List "/api/clustermgmt/$($script:PCv4Cluster)/config/storage-containers" | Where-Object { $_.clusterExtId -eq $cluster.extId -and -not $_.isInternal })
$container = if ($ContainerName) { @($containers | Where-Object { $_.name -eq $ContainerName }) | Select-Object -First 1 } else { $containers | Select-Object -First 1 }
if (-not $container) { throw "No storage container on $($cluster.name)." }
$containerId = if ($container.containerExtId) { [string] $container.containerExtId } else { [string] $container.extId }
$subnet = @(Get-PCv4List "/api/networking/$($script:PCv4Net)/config/subnets" | Where-Object { $_.name -eq $SubnetName -and $_.clusterReference -eq $cluster.extId }) | Select-Object -First 1
if (-not $subnet) { throw "Subnet '$SubnetName' was not found on $($cluster.name)." }

$vmBody = New-PCv4Object -Type 'vmm.v4.ahv.config.Vm' -Properties @{
    name = $Name
    numSockets = $NumSockets
    numCoresPerSocket = 1
    memorySizeBytes = [int64] $MemoryGB * 1GB
    cluster = New-PCv4Object -Type 'vmm.v4.ahv.config.ClusterReference' -Properties @{ extId = $cluster.extId }
    disks = @(New-PCv4Object -Type 'vmm.v4.ahv.config.Disk' -Properties @{
        diskAddress = New-PCv4Object -Type 'vmm.v4.ahv.config.DiskAddress' -Properties @{ busType = 'SCSI'; index = 0 }
        backingInfo = New-PCv4Object -Type 'vmm.v4.ahv.config.VmDisk' -Properties @{
            diskSizeBytes = [int64] $DiskSizeGB * 1GB
            storageContainer = New-PCv4Object -Type 'vmm.v4.ahv.config.VmDiskContainerReference' -Properties @{ extId = $containerId }
        }
    })
    nics = @(New-PCv4Object -Type 'vmm.v4.ahv.config.Nic' -Properties @{
        nicNetworkInfo = New-PCv4Object -Type 'vmm.v4.ahv.config.VirtualEthernetNicNetworkInfo' -Properties @{
            nicType = 'NORMAL_NIC'
            vlanMode = 'ACCESS'
            subnet = New-PCv4Object -Type 'vmm.v4.ahv.config.SubnetReference' -Properties @{ extId = $subnet.extId }
        }
    })
    gpus = @(New-PCv4Object -Type 'vmm.v4.ahv.config.Gpu' -Properties @{
        mode = [string] $vmProfile.Mode
        deviceId = [int] $vmProfile.DeviceId
        vendor = $vendor
    })
}
if (-not $PSCmdlet.ShouldProcess($Name, "Create GPU VM with $($vmProfile.Name)")) { return }
Write-PCv4Log "Creating $Name with GPU $($vmProfile.Name)"
$created = Invoke-PCv4 -Method POST -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms" -Body $vmBody
Wait-PCv4Task -TaskId ([string] $created.Body.data.extId) -Label "Create $Name" | Out-Null
$vm = @(Get-PCv4Vms -Filter ("name eq '{0}'" -f ($Name -replace "'", "''"))) | Where-Object { $_.name -eq $Name } | Select-Object -First 1
if (-not $NoPowerOn -and $vm) {
    $got = Invoke-PCv4 -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)"
    $powered = Invoke-PCv4 -Method POST -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)/`$actions/power-on" -IfMatch $got.ETag
    Wait-PCv4Task -TaskId ([string] $powered.Body.data.extId) -Label "Power on $Name" | Out-Null
    $vm = (Invoke-PCv4 -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)").Body.data
}
[pscustomobject]@{
    Name = $vm.name; ExtId = $vm.extId; Cluster = $cluster.name
    PowerState = [string] $vm.powerState; GpuCount = @($vm.gpus).Count; GpuProfile = $vmProfile.Name
}
