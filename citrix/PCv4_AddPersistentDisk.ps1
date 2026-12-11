<#
.SYNOPSIS
    Adds a persistent SCSI disk to AHV VMs, and can initialize that disk inside Windows.
.DESCRIPTION
    Replaces the March 2019 and November 2019 persistent-disk posts
    (Connect-NTNXCluster, Get-NTNXVM, Add-NTNXVMDisk, and the in-guest Initialize-Disk script).
    The disk is created with POST /api/vmm/v4.x/ahv/config/vms/{vmExtId}/disks.
    The container is resolved by name from GET /api/clustermgmt/v4.x/config/storage-containers.
    -InitializeGuest is the Windows half: it initializes raw disks, formats NTFS, and creates a Logs folder.
.PARAMETER Name
    VM name wildcard. * and ? are supported.
.PARAMETER DiskSizeGB
    Size of the new SCSI disk. The 2019 script used 12400 MB, about 12 GB.
.PARAMETER InitializeGuest
    Run the in-guest disk setup on this computer instead of calling Prism Central.
.PARAMETER SkipCertificateCheck
    Skip TLS certificate validation for Prism Central. Use this only in a lab with a
    self-signed certificate. Without it, the script validates the certificate.
.EXAMPLE
    .\PCv4_AddPersistentDisk.ps1 -PrismCentral pc.corp.local -UserName svc -Password $secure -Name 'mcs*' -DiskSizeGB 12 -ContainerName SelfServiceContainer -ClusterName NTNXKBG8-A
.EXAMPLE
    .\PCv4_AddPersistentDisk.ps1 -InitializeGuest -VolumeLabel Logs -WhatIf
.EXAMPLE
    .\PCv4_AddPersistentDisk.ps1 -PrismCentral pc.corp.local -UserName svc -Password $secure -Name 'mcs*' -DiskSizeGB 12 -ContainerName SelfServiceContainer -ClusterName NTNXKBG8-A -SkipCertificateCheck

    Same run against a lab Prism Central with a self-signed certificate.
    The script accepts any certificate and prints a warning.
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium', DefaultParameterSetName = 'Hypervisor')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Hypervisor')][Alias('nxIP')][string] $PrismCentral,
    [Parameter(Mandatory = $true, ParameterSetName = 'Hypervisor')][Alias('nxUser')][string] $UserName,
    [Parameter(Mandatory = $true, ParameterSetName = 'Hypervisor')][Alias('nxPassword')][object] $Password,
    [Parameter(Mandatory = $true, ParameterSetName = 'Hypervisor')][string] $Name,
    [Parameter(ParameterSetName = 'Hypervisor')][int] $DiskSizeGB = 12,
    [Parameter(Mandatory = $true, ParameterSetName = 'Hypervisor')][string] $ContainerName,
    [Parameter(ParameterSetName = 'Hypervisor')][string] $ClusterName,
    [Parameter(ParameterSetName = 'Hypervisor')][int] $Port = 9440,
    [Parameter(Mandatory = $true, ParameterSetName = 'Guest')][switch] $InitializeGuest,
    [Parameter(ParameterSetName = 'Guest')][string] $VolumeLabel = 'Logs',
    [Parameter(ParameterSetName = 'Hypervisor')][switch] $SkipCertificateCheck
)
$ErrorActionPreference = 'Stop'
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


if ($PSCmdlet.ParameterSetName -eq 'Guest') {
    $raw = @(Get-Disk | Where-Object { $_.PartitionStyle -eq 'Raw' })
    Write-PCv4Log "Raw disks on this computer: $($raw.Count)"
    if ($raw.Count -eq 0) {
        [pscustomobject]@{ Computer = $env:COMPUTERNAME; RawDisks = 0; Action = 'None' }
        return
    }
    foreach ($disk in $raw) {
        if (-not $PSCmdlet.ShouldProcess("Disk $($disk.Number)", "Initialize GPT, format $VolumeLabel, create \Logs")) {
            [pscustomobject]@{ Computer = $env:COMPUTERNAME; DiskNumber = $disk.Number; Label = $VolumeLabel; Action = 'WhatIf' }
            continue
        }
        $partition = $disk | Initialize-Disk -PartitionStyle GPT -PassThru | New-Partition -AssignDriveLetter -UseMaximumSize
        Format-Volume -DriveLetter $partition.DriveLetter -FileSystem NTFS -NewFileSystemLabel $VolumeLabel -Confirm:$false | Out-Null
        New-Item -ItemType Directory -Path "$($partition.DriveLetter):\Logs" -Force | Out-Null
        Write-PCv4Log "Formatted disk $($disk.Number) as $($partition.DriveLetter): $VolumeLabel"
        [pscustomobject]@{ Computer = $env:COMPUTERNAME; DiskNumber = $disk.Number; DriveLetter = [string]$partition.DriveLetter; Label = $VolumeLabel; Action = 'Formatted' }
    }
    return
}

Initialize-PCv4 -PrismCentral $PrismCentral -UserName $UserName -Password $Password -Port $Port -SkipCertificateCheck:$SkipCertificateCheck
Initialize-PCv4Apis

$clusters = @(Get-PCv4AhvClusters)
if ($ClusterName) {
    $clusters = @($clusters | Where-Object { $_.name -eq $ClusterName })
    if ($clusters.Count -ne 1) { throw "No AHV cluster named '$ClusterName'." }
}
$clusterIds = @($clusters | ForEach-Object { $_.extId })
$containers = @(Get-PCv4List -Path "/api/clustermgmt/$($script:PCv4Cluster)/config/storage-containers" | Where-Object { $_.name -eq $ContainerName })
if ($containers.Count -eq 0) { throw "No storage container named '$ContainerName'." }

$vms = @(Get-PCv4Vms | Where-Object { $_.name -like $Name -and $clusterIds -contains $_.cluster.extId })
if ($vms.Count -eq 0) { throw "No VM matching '$Name'." }
Write-PCv4Log "Matched $($vms.Count) VM(s)"
$bytes = [int64] $DiskSizeGB * 1GB

foreach ($vm in $vms) {
    $vmCluster = [string] $vm.cluster.extId
    $container = $containers | Where-Object { [string] $_.clusterExtId -eq $vmCluster } | Select-Object -First 1
    if (-not $container) { throw "No container '$ContainerName' on the cluster that hosts $($vm.name)." }
    $containerId = [string] $container.containerExtId
    if (-not $containerId) { $containerId = [string] $container.extId }
    Write-PCv4Log "Container $($container.name) ($containerId) on $($vm.name)"
    $used = @($vm.disks | ForEach-Object { $_.diskAddress.index })
    $index = 0
    while ($used -contains $index) { $index++ }
    $body = New-PCv4Object -Type 'vmm.v4.ahv.config.Disk' -Properties @{
        diskAddress = New-PCv4Object -Type 'vmm.v4.ahv.config.DiskAddress' -Properties @{
            busType = 'SCSI'
            index   = $index
        }
        backingInfo = New-PCv4Object -Type 'vmm.v4.ahv.config.VmDisk' -Properties @{
            diskSizeBytes    = $bytes
            storageContainer = New-PCv4Object -Type 'vmm.v4.ahv.config.VmDiskContainerReference' -Properties @{
                extId = $containerId
            }
        }
    }
    if (-not $PSCmdlet.ShouldProcess($vm.name, "Add ${DiskSizeGB} GiB SCSI disk $index on $($container.name)")) {
        [pscustomobject]@{ Vm = $vm.name; ExtId = $vm.extId; DiskIndex = $index; SizeGB = $DiskSizeGB; Action = 'WhatIf' }
        continue
    }
    $created = Invoke-PCv4 -Method POST -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)/disks" -Body $body
    $taskId = [string] $created.Body.data.extId
    if (-not $taskId) { throw "Prism Central did not return a task for $($vm.name)." }
    Wait-PCv4Task -TaskId $taskId -Label "Disk $($vm.name)" | Out-Null
    $after = (Invoke-PCv4 -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)").Body.data
    $count = if ($null -eq $after.disks) { 0 } else { @($after.disks).Count }
    Write-PCv4Log "Added disk $index to $($vm.name) (disks=$count)"
    [pscustomobject]@{ Vm = $vm.name; ExtId = $vm.extId; DiskIndex = $index; SizeGB = $DiskSizeGB; DiskCount = $count; Container = $container.name; Action = 'Added' }
}
