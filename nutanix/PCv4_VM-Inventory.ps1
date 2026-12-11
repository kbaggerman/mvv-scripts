<#
.SYNOPSIS
    Standalone AHV inventory from Prism Central v4. Does not load another script.
.DESCRIPTION
    Writes the same VM, host, and storage-container reports as Nutanix_VM_Inventory_v9.ps1:
    CSV, and an HTML file. When PSWriteHTML is installed, a second multi-tab HTML file is written too.
    VM columns include CD-ROM, GPU profile, Nutanix Guest Tools, protection, CPU ready, and used bytes.
    CPU ready and used bytes come from one v4 stats list, not one call per VM.
.PARAMETER SkipCertificateCheck
    Skip TLS certificate validation for Prism Central. Use this only in a lab with a
    self-signed certificate. Without it, the script validates the certificate.
.EXAMPLE
    .\PCv4_VM-Inventory.ps1 -PrismCentral pc -UserName svc -Password $secure -OutputPath .\out
.EXAMPLE
    .\PCv4_VM-Inventory.ps1 -PrismCentral pc -UserName svc -Password $secure -OutputPath .\out -SkipCertificateCheck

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
    [string] $OutputPath = (Join-Path $env:TEMP 'PCv4-VM-Inventory'),
    [switch] $IncludeControllerVMs,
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

function Get-PCv4Path {
    param($Object, [string[]] $Path)
    $cur = $Object
    foreach ($key in $Path) {
        if ($null -eq $cur) { return $null }
        $prop = $cur.PSObject.Properties[$key]
        if (-not $prop) { return $null }
        $cur = $prop.Value
    }
    return $cur
}
function Get-PCv4Name {
    param($Map, $Id)
    if ($Id -and $Map.ContainsKey([string] $Id)) { return $Map[[string] $Id] }
    return ''
}
function ConvertTo-PCv4Html {
    param($Title, $Sections)
    $parts = foreach ($section in $Sections) {
        $rows = @($section.Rows)
        if ($rows.Count -eq 0 -or $null -eq $rows[0]) { "<h2>$($section.Title)</h2><p>None.</p>"; continue }
        $names = @($rows[0].PSObject.Properties.Name)
        $head = ($names | ForEach-Object { '<th>' + [System.Net.WebUtility]::HtmlEncode([string] $_) + '</th>' }) -join ''
        $body = foreach ($row in $rows) {
            $cells = foreach ($name in $names) { '<td>' + [System.Net.WebUtility]::HtmlEncode([string] $row.$name) + '</td>' }
            '<tr>' + ($cells -join '') + '</tr>'
        }
        "<h2>$($section.Title) ($($rows.Count))</h2><table><thead><tr>$head</tr></thead><tbody>$($body -join '')</tbody></table>"
    }
    @"
<!DOCTYPE html><html><head><meta charset="utf-8"><title>$Title</title>
<style>body{font-family:Segoe UI,sans-serif;margin:24px}table{border-collapse:collapse;margin:12px 0}td,th{border:1px solid #ccc;padding:4px 8px;font-size:12px}th{background:#024DA1;color:#fff}</style>
</head><body><h1>$Title</h1>$($parts -join '')</body></html>
"@
}

Initialize-PCv4 -PrismCentral $PrismCentral -UserName $UserName -Password $Password -Port $Port -SkipCertificateCheck:$SkipCertificateCheck
Initialize-PCv4Apis
$clusterById = @{}; foreach ($c in @(Get-PCv4Clusters)) { if ($c.extId) { $clusterById[[string] $c.extId] = $c.name } }
$subnetById = @{}; $containerById = @{}
foreach ($s in @(Get-PCv4List "/api/networking/$($script:PCv4Net)/config/subnets")) { if ($s.extId) { $subnetById[[string] $s.extId] = $s.name } }

$hostRows = foreach ($h in @(Get-PCv4List "/api/clustermgmt/$($script:PCv4Cluster)/config/hosts")) {
    $cpu = $h.cpuModel
    $gpuNames = @($h.gpuList + $h.gpus) | Where-Object { $_ } | ForEach-Object { if ($_.name) { $_.name } elseif ($_.deviceName) { $_.deviceName } }
    [pscustomobject]@{
        'Host Name' = $h.name
        'Host UUID' = $h.extId
        'Cluster Name' = Get-PCv4Name $clusterById $(if ($h.cluster.extId) { $h.cluster.extId } else { $h.clusterExtId })
        'Hypervisor Full Name' = $(if ($h.hypervisor.fullName) { $h.hypervisor.fullName } else { [string] $h.hypervisorType })
        'CPU Model' = $(if ($cpu.name) { $cpu.name } else { [string] $cpu })
        'CPU Sockets' = $(if ($cpu.socketCount) { $cpu.socketCount } else { $h.numberOfCpuSockets })
        'CPU Cores' = $(if ($cpu.coreCount) { $cpu.coreCount } else { $h.numberOfCpuCores })
        'CPU Capacity (GHz)' = $(if ($h.cpuCapacityHz) { [math]::Round($h.cpuCapacityHz / 1e9, 2) } else { $null })
        'Memory Capacity (GB)' = $(if ($h.memorySizeBytes) { [math]::Round($h.memorySizeBytes / 1GB, 0) } else { $null })
        'GPU(s)' = (($gpuNames | Select-Object -Unique) -join ', ')
        'Block Model' = $(if ($h.block.model) { $h.block.model } else { $h.blockModel })
        'Block Serial' = $(if ($h.block.serial) { $h.block.serial } else { $h.blockSerial })
        'Serial Number' = $(if ($h.serialNumber) { $h.serialNumber } else { $h.nodeSerial })
        'Monitoring State' = [string] $h.hostStatus
    }
}

$containerRows = foreach ($c in @(Get-PCv4List "/api/clustermgmt/$($script:PCv4Cluster)/config/storage-containers")) {
    $id = if ($c.containerExtId) { [string] $c.containerExtId } else { [string] $c.extId }
    if ($id) { $containerById[$id] = $c.name }
    $cap = $c.logicalCapacityBytes; if (-not $cap) { $cap = $c.maxCapacityBytes }
    $used = $c.logicalUsageBytes; if (-not $used) { $used = $c.usedBytes }
    [pscustomobject]@{
        'Container Name' = $c.name
        'Container UUID' = $id
        'Cluster Name' = Get-PCv4Name $clusterById $c.clusterExtId
        'Replication Factor' = $(if ($c.replicationFactor) { $c.replicationFactor } else { $c.storagePolicy.replicationFactor })
        'Max Capacity (GB)' = $(if ($cap) { [math]::Round([int64] $cap / 1GB, 0) } else { $null })
        'Used Capacity (GB)' = $(if ($used) { [math]::Round([int64] $used / 1GB, 0) } else { $null })
    }
}

$statByVm = @{}
try {
    $statEnd = [datetimeoffset]::UtcNow.ToString('yyyy-MM-ddTHH:mm:ss.fffzzz')
    $statStart = [datetimeoffset]::UtcNow.AddHours(-1).ToString('yyyy-MM-ddTHH:mm:ss.fffzzz')
    $statSelect = [uri]::EscapeDataString('stats/hypervisorCpuReadyTimePpm,stats/controllerUserBytes,stats/memoryUsageBytes')
    $statPath = '/api/vmm/{0}/ahv/stats/vms?$startTime={1}&$endTime={2}&$select={3}&$statType=AVG&$samplingInterval=300' -f $script:PCv4Vmm, [uri]::EscapeDataString($statStart), [uri]::EscapeDataString($statEnd), $statSelect
    foreach ($item in @(Get-PCv4List $statPath)) {
        $id = if ($item.vmExtId) { [string] $item.vmExtId } else { [string] $item.extId }
        $stat = $item
        if ($item.stats) { $stat = @($item.stats | Where-Object { $_ }) | Select-Object -First 1 }
        if ($id -and $stat) { $statByVm[$id] = $stat }
    }
    Write-PCv4Log "VM stats rows $($statByVm.Count)"
} catch {
    Write-PCv4Log "VM stats were not collected: $($_.Exception.Message)" -Severity WARN
}

$vmRows = foreach ($vm in @(Get-PCv4Vms)) {
    if (-not $IncludeControllerVMs -and $vm.name -like 'NTNX-*') { continue }
    $diskCount = 0; $diskBytes = [int64] 0
    $containerName = ''
    foreach ($disk in @($vm.disks)) {
        if (-not $disk) { continue }
        $diskCount++
        $size = Get-PCv4Path $disk @('backingInfo', 'diskSizeBytes')
        if ($size) { $diskBytes += [int64] $size }
        if (-not $containerName) {
            $cid = Get-PCv4Path $disk @('backingInfo', 'storageContainer', 'extId')
            $containerName = Get-PCv4Name $containerById $cid
        }
    }
    $macs = @(); $ips = @(); $nets = @()
    foreach ($nic in @($vm.nics)) {
        if (-not $nic) { continue }
        $mac = Get-PCv4Path $nic @('nicBackingInfo', 'macAddress')
        if (-not $mac) { $mac = Get-PCv4Path $nic @('backingInfo', 'macAddress') }
        if ($mac) { $macs += $mac }
        $ip = Get-PCv4Path $nic @('nicNetworkInfo', 'ipv4Config', 'ipAddress', 'value')
        if (-not $ip) { $ip = Get-PCv4Path $nic @('nicNetworkInfo', 'ipv4Info', 'learnedIpAddresses') }
        if ($ip) { $ips += @($ip) }
        $sid = Get-PCv4Path $nic @('nicNetworkInfo', 'subnet', 'extId')
        $nets += (Get-PCv4Name $subnetById $sid)
    }
    $gpuNames = foreach ($gpu in @($vm.gpus)) {
        if (-not $gpu) { continue }
        if ($gpu.name) { $gpu.name } else { '{0} {1}' -f $gpu.vendor, $gpu.deviceId }
    }
    $threads = if ($vm.numThreadsPerCore) { [int] $vm.numThreadsPerCore } else { 1 }
    $sockets = if ($vm.numSockets) { [int] $vm.numSockets } else { 0 }
    $cores = if ($vm.numCoresPerSocket) { [int] $vm.numCoresPerSocket } else { 0 }
    $stat = $statByVm[[string] $vm.extId]
    $ready = Get-PCv4Path $stat @('hypervisorCpuReadyTimePpm')
    $usedBytes = Get-PCv4Path $stat @('controllerUserBytes')
    $cats = @()
    if ($vm.categories) {
        $cats = @($vm.categories | ForEach-Object { if ($_.key) { '{0}:{1}' -f $_.key, $_.value } else { [string] $_ } })
    }
    [pscustomobject]@{
        'VM Name' = $vm.name
        'VM UUID' = $vm.extId
        'Cluster Name' = Get-PCv4Name $clusterById $(Get-PCv4Path $vm @('cluster', 'extId'))
        'Description' = $vm.description
        'Power State' = [string] $vm.powerState
        'Host Placement' = $(if ($vm.host) { Get-PCv4Path $vm @('host', 'extId') } else { '' })
        'Container' = $containerName
        'Network Name(s)' = (($nets | Where-Object { $_ } | Select-Object -Unique) -join ', ')
        'Network Adapters' = @($vm.nics | Where-Object { $null -ne $_ }).Count
        'MAC Address(es)' = (($macs | Select-Object -Unique) -join ', ')
        'IP Address(es)' = (($ips | ForEach-Object { [string] $_ } | Select-Object -Unique) -join ',')
        'Number of Sockets' = $sockets
        'vCPUs per Socket' = $cores
        'Threads per Core' = $threads
        'vCPUs (Total)' = ($sockets * $cores * $threads)
        'vRAM (GB)' = $(if ($vm.memorySizeBytes) { [math]::Round($vm.memorySizeBytes / 1GB, 0) } else { $null })
        'Disk Count' = $diskCount
        'CD-ROM Count' = @($vm.cdRoms | Where-Object { $null -ne $_ }).Count
        'Provisioned Space (GB)' = $(if ($diskBytes -gt 0) { [math]::Round($diskBytes / 1GB, 0) } else { $null })
        'Used Space (GB)' = $(if ($usedBytes) { [math]::Round([double] $usedBytes / 1GB, 1) } else { $null })
        'CPU RDY %' = $(if ($null -ne $ready) { [math]::Round([double] $ready / 10000, 2) } else { $null })
        'GPU Profile' = (($gpuNames | Select-Object -Unique) -join ', ')
        'Boot Type' = [string] (Get-PCv4Path $vm @('bootConfig', '$objectType'))
        'Machine Type' = [string] $vm.machineType
        'Is Agent VM' = [bool] $vm.isAgentVm
        'Guest Operating System' = $(if ($vm.guestTools.guestInfo.guestOsFullName) { $vm.guestTools.guestInfo.guestOsFullName } else { $vm.guestTools.guestInfo.guestOsName })
        'Nutanix Guest Tools State' = $(if ($vm.guestTools.isEnabled) { 'Enabled' } elseif ($vm.guestTools.isInstalled) { 'Installed' } else { 'Not installed' })
        'Nutanix Guest Tools Version' = $(if ($vm.guestTools.version) { $vm.guestTools.version } else { $vm.guestTools.availableVersion })
        'VM Time Zone' = $vm.hardwareClockTimezone
        'Categories' = ($cats -join ', ')
        'Project' = $(if ($vm.project.name) { $vm.project.name } else { Get-PCv4Path $vm @('project', 'extId') })
        'Protection Policy' = $(if ($vm.protectionPolicy.name) { $vm.protectionPolicy.name } else { Get-PCv4Path $vm @('protectionPolicyState', 'policyReference', 'name') })
        'Protection Compliance' = [string] (Get-PCv4Path $vm @('protectionPolicyState', 'complianceStatus'))
    }
}
$vmRows = @($vmRows | Where-Object { $null -ne $_ })
$hostRows = @($hostRows | Where-Object { $null -ne $_ })
$containerRows = @($containerRows | Where-Object { $null -ne $_ })
New-Item -ItemType Directory -Force -Path $OutputPath | Out-Null
$vmCsv = Join-Path $OutputPath 'NutanixVMInventory.csv'
$hostCsv = Join-Path $OutputPath 'NutanixHostInventory.csv'
$containerCsv = Join-Path $OutputPath 'NutanixStorageContainerInventory.csv'
$htmlPath = Join-Path $OutputPath 'NutanixInventory.html'
$vmRows | Export-Csv -Path $vmCsv -NoTypeInformation -Encoding utf8
$hostRows | Export-Csv -Path $hostCsv -NoTypeInformation -Encoding utf8
$containerRows | Export-Csv -Path $containerCsv -NoTypeInformation -Encoding utf8
$html = ConvertTo-PCv4Html -Title "Nutanix inventory $PrismCentral" -Sections @(
    @{ Title = 'Virtual Machines'; Rows = $vmRows }
    @{ Title = 'Hosts'; Rows = $hostRows }
    @{ Title = 'Storage Containers'; Rows = $containerRows }
)
Set-Content -Path $htmlPath -Value $html -Encoding utf8
if (Get-Module -ListAvailable -Name PSWriteHTML) {
    Import-Module PSWriteHTML
    $tabbed = Join-Path $OutputPath 'NutanixInventory-PSWriteHTML.html'
    New-HTML -TitleText 'Nutanix Inventory' -FilePath $tabbed {
        New-HTMLTab -Name "Virtual Machines ($($vmRows.Count))" { New-HTMLTable -DataTable $vmRows -ScrollX }
        New-HTMLTab -Name "Hosts ($($hostRows.Count))" { New-HTMLTable -DataTable $hostRows -ScrollX }
        New-HTMLTab -Name "Storage Containers ($($containerRows.Count))" { New-HTMLTable -DataTable $containerRows -ScrollX }
    }
    Write-PCv4Log "Wrote $tabbed"
}
Write-PCv4Log "Inventory complete. $($vmRows.Count) VMs, $($hostRows.Count) hosts, $($containerRows.Count) storage containers."
Write-PCv4Log "Wrote $vmCsv"
[pscustomobject]@{ Vms = $vmRows.Count; Hosts = $hostRows.Count; Containers = $containerRows.Count; Csv = $vmCsv; Html = $htmlPath }
