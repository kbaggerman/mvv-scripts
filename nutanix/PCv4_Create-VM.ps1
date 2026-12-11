<#
.SYNOPSIS
    PCv4_Create-VM.ps1. Creates an AHV virtual machine on Prism Central with the Nutanix v4 REST API.
.DESCRIPTION
    Replaces the Prism snapin script (New-NTNXVirtualMachine, Add-NTNXVMNic, Add-NTNXVMDisk,
    Set-NTNXVMPowerOn) with v4 calls. No credentials, addresses, or UUIDs are stored in this file.

    API map (highest version the target Prism Central actually serves is selected at runtime):
      POST /api/vmm/v4.x/ahv/config/vms                         create the VM, disks, CD-ROM, and NIC
      GET  /api/vmm/v4.x/ahv/config/vms                         find an existing VM or a clone source
      GET  /api/vmm/v4.x/ahv/config/vms/{vmExtId}/disks         read the source disk to clone
      GET  /api/vmm/v4.x/content/images                         resolve a disk image or ISO by name
      POST /api/vmm/v4.x/ahv/config/vms/{extId}/$actions/power-on
      GET  /api/clustermgmt/v4.x/config/clusters                resolve the AHV cluster
      GET  /api/clustermgmt/v4.x/config/storage-containers      resolve the disk container
      GET  /api/networking/v4.x/config/subnets                  resolve the NIC subnet
      GET  /api/prism/v4.x/config/tasks/{extId}                 wait for the create and power-on tasks

    Specs used: swagger-vmm-v4.2, swagger-clustermgmt-v4.2, swagger-networking-v4.2
    (v4.3 networking/prism are not served by every Prism Central; those are probed and skipped).
.PARAMETER PrismCentral
    Prism Central IP address or FQDN.
.PARAMETER UserName
    Prism Central user. A service account is preferable to the built-in admin account.
.PARAMETER Password
    Password as a string or a SecureString.
.PARAMETER Name
    VM name. Must be unique. Maximum 80 characters.
.PARAMETER MemoryGB
    Memory in gibibytes. Sent as memorySizeBytes.
.PARAMETER NumSockets
    vCPU sockets (the old NumVcpus / VMVcpus value).
.PARAMETER CoresPerSocket
    Cores per socket (the old NumCoresPerVcpu value).
.PARAMETER ClusterName
    AHV cluster name. Required when Prism Central manages more than one AHV cluster.
.PARAMETER SubnetName
    Subnet name for the NIC. Use this when several subnets share a VLAN id.
.PARAMETER VlanId
    VLAN id (subnet networkId). Ignored unless you pass the parameter, so VLAN 0 can be selected on purpose.
.PARAMETER IpAddress
    Optional IPv4 address to assign on the NIC. The subnet must have IPAM.
.PARAMETER ImageName
    Disk image name to clone as the boot disk.
.PARAMETER SourceVmName
    Existing VM whose first disk is cloned as the boot disk.
.PARAMETER DiskSizeGB
    Empty boot-disk size in gibibytes. Used only for a blank disk. Default 20.
.PARAMETER ContainerName
    Storage container name on the target cluster. When omitted, a default-container* or
    SelfServiceContainer on that cluster is used.
.PARAMETER IsoName
    ISO image name to insert in a SATA CD-ROM. Boot order becomes CD-ROM, disk, network.
.PARAMETER AdditionalDiskGB
    Extra empty SCSI disk sizes in gibibytes, in addition to the boot disk.
.PARAMETER Description
    VM description.
.PARAMETER NoPowerOn
    Leave the VM powered off. By default the VM is powered on after create succeeds.
.PARAMETER SkipCertificateCheck
    Skip TLS certificate validation for Prism Central. Use this only in a lab with a
    self-signed certificate. Without it, the script validates the certificate.
.EXAMPLE
    $secure = Read-Host -AsSecureString
    .\PCv4_Create-VM.ps1 -PrismCentral pc.corp.local -UserName svc-vm -Password $secure `
        -Name app01 -MemoryGB 4 -NumSockets 2 -ClusterName PROD-AHV `
        -SubnetName VLAN68 -DiskSizeGB 40
.EXAMPLE
    .\PCv4_Create-VM.ps1 -PrismCentral pc.corp.local -UserName svc-vm -Password $secure `
        -Name app02 -MemoryGB 4 -ClusterName PROD-AHV -SubnetName VLAN68 `
        -ImageName ubuntu-22.04-server-cloudimg-amd64.img -IsoName Nutanix-VirtIO-1.2.4.iso
.EXAMPLE
    .\PCv4_Create-VM.ps1 -PrismCentral pc.corp.local -UserName svc-vm -Password $secure `
        -Name app01 -MemoryGB 4 -NumSockets 2 -ClusterName PROD-AHV `
        -SubnetName VLAN68 -DiskSizeGB 40 -SkipCertificateCheck

    Same run against a lab Prism Central with a self-signed certificate.
    The script accepts any certificate and prints a warning.
.NOTES
    Mutating calls send a new NTNX-Request-Id and retry 429/5xx with that same id.
    Power-on sends the VM ETag in If-Match.

    Author : Kees Baggerman
    Date   : 2 December 2026
    Email  : k.baggerman@myvirtualvision.com
    Website: https://blog.myvirtualvision.com
#>
[CmdletBinding(DefaultParameterSetName = 'BlankDisk', SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $true)]
    [Alias('nxIP', 'IP')]
    [string] $PrismCentral,

    [Parameter(Mandatory = $true)]
    [Alias('nxUser', 'User')]
    [string] $UserName,

    [Parameter(Mandatory = $true)]
    [Alias('nxPassword')]
    [object] $Password,

    [Parameter(Mandatory = $true)]
    [Alias('VMName')]
    [ValidateLength(1, 80)]
    [string] $Name,

    [Parameter(Mandatory = $true)]
    [Alias('VMRAMGB')]
    [ValidateRange(1, 10240)]
    [int] $MemoryGB,

    [Alias('VMVcpus')]
    [ValidateRange(1, 256)]
    [int] $NumSockets = 1,

    [Alias('VMCoresPerVcpu')]
    [ValidateRange(1, 256)]
    [int] $CoresPerSocket = 1,

    [string] $ClusterName,

    [string] $SubnetName,

    [Alias('VMVLANID')]
    [ValidateRange(0, 4095)]
    [int] $VlanId,

    [Alias('VMIP')]
    [ValidatePattern('^(?:(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)\.){3}(?:25[0-5]|2[0-4][0-9]|[01]?[0-9][0-9]?)$')]
    [string] $IpAddress,

    [Parameter(ParameterSetName = 'Image', Mandatory = $true)]
    [string] $ImageName,

    [Parameter(ParameterSetName = 'CloneDisk', Mandatory = $true)]
    [Alias('ExistingVMName')]
    [string] $SourceVmName,

    [Parameter(ParameterSetName = 'BlankDisk')]
    [ValidateRange(1, 65536)]
    [int] $DiskSizeGB = 20,

    [string] $ContainerName,

    [string] $IsoName,

    [ValidateRange(1, 65536)]
    [int[]] $AdditionalDiskGB,

    [string] $Description,

    [switch] $NoPowerOn,

    [ValidateRange(1, 65535)]
    [int] $Port = 9440,

    [ValidateRange(30, 3600)]
    [int] $TaskTimeoutSec = 900,

    [switch] $SkipCertificateCheck
)

$ErrorActionPreference = 'Stop'

if (-not $PSBoundParameters.ContainsKey('SubnetName') -and -not $PSBoundParameters.ContainsKey('VlanId')) {
    throw 'Pass -SubnetName or -VlanId so the VM NIC has a subnet.'
}

$script:PasswordPlain = if ($Password -is [securestring]) {
    [System.Net.NetworkCredential]::new('', $Password).Password
} else {
    [string] $Password
}

[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
if ($SkipCertificateCheck) {
    Write-Warning 'Certificate validation for Prism Central is off (-SkipCertificateCheck).'
}
$script:SkipCertSupported = [bool](Get-Command Invoke-WebRequest -ParameterName SkipCertificateCheck -ErrorAction SilentlyContinue)
if ($SkipCertificateCheck -and -not $script:SkipCertSupported) {
    try {
        Add-Type -TypeDefinition @"
using System.Net;
using System.Security.Cryptography.X509Certificates;
public class TrustAllCertsPolicyV4 : ICertificatePolicy {
    public bool CheckValidationResult(ServicePoint srvPoint, X509Certificate certificate, WebRequest request, int certificateProblem) { return true; }
}
"@
    } catch {
        # The type is already loaded in this session.
    }
    [System.Net.ServicePointManager]::CertificatePolicy = New-Object TrustAllCertsPolicyV4
}

$script:AuthHeader = 'Basic ' + [Convert]::ToBase64String(
    [Text.Encoding]::ASCII.GetBytes("${UserName}:$($script:PasswordPlain)")
)
$script:BaseUrl = "https://${PrismCentral}:${Port}"
$script:ObjectFv = 'v4.r0'

function Write-Log {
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

function Get-HeaderValue {
    param($Headers, [string] $Name)
    if (-not $Headers) { return $null }
    foreach ($key in @($Headers.Keys)) {
        if ($key -eq $Name) {
            $value = $Headers[$key]
            if ($value -is [System.Array]) { return [string] $value[0] }
            return [string] $value
        }
    }
    return $null
}

function Format-ApiError {
    param([string] $Body)
    if ([string]::IsNullOrWhiteSpace($Body)) { return 'Prism Central returned an empty error body.' }
    try {
        $parsed = $Body | ConvertFrom-Json
    } catch {
        return $Body
    }
    $messages = [System.Collections.Generic.List[string]]::new()
    $candidates = @()
    if ($parsed.data.error) { $candidates += @($parsed.data.error) }
    if ($parsed.error) { $candidates += @($parsed.error) }
    foreach ($item in $candidates) {
        if ($item.message) { $messages.Add([string] $item.message) }
        foreach ($validation in @($item.validationErrorMessages)) {
            if ($validation.message) { $messages.Add([string] $validation.message) }
        }
        foreach ($nested in @($item.error)) {
            if ($nested.message) { $messages.Add([string] $nested.message) }
        }
    }
    $unique = @($messages | Select-Object -Unique)
    if ($unique.Count -eq 0) { return $Body }
    return ($unique -join '; ')
}

function Get-NutanixHttpClient {
    if ($script:HttpClient) { return $script:HttpClient }
    Add-Type -AssemblyName System.Net.Http
    $handler = [System.Net.Http.HttpClientHandler]::new()
    # Nutanix ETags are not quoted entity-tags. Invoke-WebRequest rejects If-Match
    # for that shape, so requests go through HttpClient.
    if ($SkipCertificateCheck) {
        try {
            $acceptAny = [System.Net.Http.HttpClientHandler]::DangerousAcceptAnyServerCertificateValidator
            if ($acceptAny) { $handler.ServerCertificateCustomValidationCallback = $acceptAny }
        } catch {
            # Windows PowerShell uses the certificate policy installed above.
        }
    }
    $client = [System.Net.Http.HttpClient]::new($handler)
    $client.Timeout = [TimeSpan]::FromSeconds(180)
    $script:HttpHandler = $handler
    $script:HttpClient = $client
    return $client
}

function Invoke-NutanixApi {
    param(
        [Parameter(Mandatory = $true)]
        [string] $Path,
        [ValidateSet('GET', 'POST', 'DELETE')]
        [string] $Method = 'GET',
        [object] $Body = $null,
        [string] $IfMatch,
        [int] $MaxRetries = 4
    )

    $uri = if ($Path.StartsWith('http')) { $Path } else { $script:BaseUrl + $Path }
    $requestId = [guid]::NewGuid().ToString()
    $client = Get-NutanixHttpClient
    $attempt = 0
    while ($true) {
        $request = [System.Net.Http.HttpRequestMessage]::new(
            [System.Net.Http.HttpMethod]::new($Method),
            $uri
        )
        [void]$request.Headers.TryAddWithoutValidation('Authorization', $script:AuthHeader)
        [void]$request.Headers.TryAddWithoutValidation('Accept', 'application/json')
        [void]$request.Headers.TryAddWithoutValidation('NTNX-Request-Id', $requestId)
        if ($IfMatch) {
            [void]$request.Headers.TryAddWithoutValidation('If-Match', $IfMatch.Trim())
        }
        if ($null -ne $Body) {
            $json = if ($Body -is [string]) { $Body } else { $Body | ConvertTo-Json -Depth 30 -Compress }
            $request.Content = [System.Net.Http.StringContent]::new($json, [Text.Encoding]::UTF8, 'application/json')
        }
        try {
            $response = $client.SendAsync($request).GetAwaiter().GetResult()
            $content = ''
            if ($response.Content) {
                $content = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
            }
            $status = [int] $response.StatusCode
            $headerMap = @{}
            foreach ($header in $response.Headers) {
                $headerMap[$header.Key] = ($header.Value -join ',')
            }
            if ($response.Content) {
                foreach ($header in $response.Content.Headers) {
                    $headerMap[$header.Key] = ($header.Value -join ',')
                }
            }
            if ($status -eq 429 -or $status -ge 500) {
                $attempt++
                if ($attempt -le $MaxRetries) {
                    $delay = [Math]::Min(2 * [Math]::Pow(2, $attempt - 1), 30)
                    Write-Log -Message "Retry $attempt after ${delay}s for $Method $Path (HTTP $status)" -Severity WARN
                    Start-Sleep -Seconds $delay
                    continue
                }
            }
            if ($status -ge 400) {
                $detail = Format-ApiError -Body $content
                throw "HTTP $status $Method $Path failed: $detail"
            }
            $parsed = $null
            if (-not [string]::IsNullOrWhiteSpace($content)) {
                $parsed = $content | ConvertFrom-Json
            }
            return [pscustomobject]@{
                StatusCode = $status
                Headers    = $headerMap
                Body       = $parsed
                ETag       = Get-HeaderValue -Headers $headerMap -Name 'ETag'
                Content    = $content
            }
        } catch {
            if ($_.Exception.Message -match '^HTTP \d{3} ') { throw }
            $attempt++
            $connection = $_.Exception.Message -match 'Unable to connect|timed out|connection was closed|Connection refused|No such host|SSL connection'
            if ($connection -and $attempt -le $MaxRetries) {
                $delay = [Math]::Min(2 * [Math]::Pow(2, $attempt - 1), 30)
                Write-Log -Message "Retry $attempt after ${delay}s for $Method $Path" -Severity WARN
                Start-Sleep -Seconds $delay
                continue
            }
            throw
        } finally {
            if ($request) { $request.Dispose() }
        }
    }
}

function Get-NutanixCollection {
    param([Parameter(Mandatory = $true)][string] $Path)
    $items = [System.Collections.Generic.List[object]]::new()
    $page = 0
    do {
        $join = if ($Path.Contains('?')) { '&' } else { '?' }
        $paged = '{0}{1}$page={2}&$limit=100' -f $Path, $join, $page
        $resp = Invoke-NutanixApi -Method GET -Path $paged
        $chunk = @()
        if ($null -ne $resp.Body.data) { $chunk = @($resp.Body.data) }
        foreach ($item in $chunk) {
            if ($null -ne $item) { $items.Add($item) }
        }
        $total = $resp.Body.metadata.totalAvailableResults
        $page++
    } while ($chunk.Count -eq 100 -and ($null -eq $total -or $items.Count -lt [int] $total))
    return $items
}

function Resolve-ApiVersion {
    param(
        [Parameter(Mandatory = $true)][string] $Label,
        [Parameter(Mandatory = $true)][string] $ProbePath,
        [Parameter(Mandatory = $true)][string[]] $Versions
    )
    foreach ($version in $Versions) {
        $path = $ProbePath.Replace('{version}', $version)
        try {
            $resp = Invoke-NutanixApi -Method GET -Path $path -MaxRetries 0
            if ($resp.StatusCode -eq 200) {
                Write-Log -Message "$Label $version"
                return $version
            }
        } catch {
            if ($_.Exception.Message -match 'HTTP 404') { continue }
            throw
        }
    }
    throw "Prism Central does not expose a supported $Label API ($($Versions -join ', '))."
}

function ConvertTo-ODataString {
    param([string] $Value)
    return "'" + ($Value -replace "'", "''") + "'"
}

function New-Typed {
    param(
        [Parameter(Mandatory = $true)][string] $Type,
        [hashtable] $Properties = @{}
    )
    $obj = [ordered]@{
        '$objectType' = $Type
        '$reserved'   = [ordered]@{ '$fv' = $script:ObjectFv }
    }
    foreach ($key in $Properties.Keys) { $obj[$key] = $Properties[$key] }
    return $obj
}

function Resolve-Single {
    param(
        [object[]] $Items,
        [string] $Label,
        [string] $Requested
    )
    $items = @($Items | Where-Object { $null -ne $_ })
    if ($items.Count -eq 0) { throw "No $Label matching '$Requested'." }
    if ($items.Count -gt 1) {
        $names = ($items | ForEach-Object { $_.name }) -join ', '
        throw "Multiple $Label entries match '$Requested': $names."
    }
    return $items[0]
}

function Wait-NutanixTask {
    param(
        [Parameter(Mandatory = $true)][string] $TaskId,
        [string] $Label
    )
    $deadline = (Get-Date).AddSeconds($TaskTimeoutSec)
    $encoded = [uri]::EscapeDataString($TaskId)
    $path = "/api/prism/$($script:PrismVersion)/config/tasks/$encoded"
    do {
        $resp = Invoke-NutanixApi -Method GET -Path $path
        $task = $resp.Body.data
        $status = [string] $task.status
        Write-Log -Message "$Label task $status ($($task.progressPercentage)%)"
        if ($status -eq 'SUCCEEDED') { return $task }
        if ($status -in @('FAILED', 'CANCELED')) {
            $messages = [System.Collections.Generic.List[string]]::new()
            if ($task.legacyErrorMessage) { $messages.Add([string] $task.legacyErrorMessage) }
            foreach ($item in @($task.errorMessages)) {
                if ($item.message) { $messages.Add([string] $item.message) }
            }
            $detail = if ($messages.Count) { $messages -join '; ' } else { $status }
            throw "$Label failed: $detail"
        }
        if ((Get-Date) -ge $deadline) {
            throw "$Label did not finish within $TaskTimeoutSec seconds (last status $status)."
        }
        Start-Sleep -Seconds 3
    } while ($true)
}

function Get-VmByName {
    param([Parameter(Mandatory = $true)][string] $VmName)
    $filter = [uri]::EscapeDataString('name eq {0}' -f (ConvertTo-ODataString -Value $VmName))
    $found = Get-NutanixCollection -Path "/api/vmm/$($script:VmmVersion)/ahv/config/vms?`$filter=$filter"
    return @($found | Where-Object { $_.name -eq $VmName })
}

Write-Log -Message "Connecting to $PrismCentral"
$versionCandidates = @('v4.3', 'v4.2', 'v4.1', 'v4.0')
$script:VmmVersion = Resolve-ApiVersion -Label 'vmm' -ProbePath '/api/vmm/{version}/ahv/config/vms?$limit=1' -Versions $versionCandidates
$script:ClusterVersion = Resolve-ApiVersion -Label 'clustermgmt' -ProbePath '/api/clustermgmt/{version}/config/clusters?$limit=1' -Versions $versionCandidates
$script:NetworkingVersion = Resolve-ApiVersion -Label 'networking' -ProbePath '/api/networking/{version}/config/subnets?$limit=1' -Versions $versionCandidates
$script:PrismVersion = Resolve-ApiVersion -Label 'prism tasks' -ProbePath '/api/prism/{version}/config/tasks?$limit=1' -Versions $versionCandidates
if ($script:VmmVersion -match 'v4\.(\d+)') { $script:ObjectFv = 'v4.r{0}' -f $Matches[1] }

$clusters = @(Get-NutanixCollection -Path "/api/clustermgmt/$($script:ClusterVersion)/config/clusters")
$ahvClusters = @($clusters | Where-Object {
        @($_.config.clusterFunction) -notcontains 'PRISM_CENTRAL' -and
        @($_.config.hypervisorTypes) -contains 'AHV'
    })
if ($ClusterName) {
    $cluster = Resolve-Single -Items @($clusters | Where-Object { $_.name -eq $ClusterName }) -Label 'cluster' -Requested $ClusterName
    if (@($cluster.config.clusterFunction) -contains 'PRISM_CENTRAL') {
        throw "Cluster '$ClusterName' is Prism Central. Pass an AHV cluster name."
    }
} elseif ($ahvClusters.Count -eq 1) {
    $cluster = $ahvClusters[0]
    Write-Log -Message "Using the only AHV cluster $($cluster.name)"
} else {
    $names = ($ahvClusters | ForEach-Object { $_.name }) -join ', '
    throw "Prism Central has $($ahvClusters.Count) AHV clusters ($names). Pass -ClusterName."
}
Write-Log -Message "Cluster $($cluster.name) ($($cluster.extId))"

$existing = @(Get-VmByName -VmName $Name)
if ($existing.Count -gt 0) {
    throw "VM '$Name' already exists ($($existing[0].extId))."
}

$subnets = @(Get-NutanixCollection -Path "/api/networking/$($script:NetworkingVersion)/config/subnets")
$subnetCandidates = $subnets
if ($PSBoundParameters.ContainsKey('SubnetName')) {
    $subnetCandidates = @($subnetCandidates | Where-Object { $_.name -eq $SubnetName })
}
if ($PSBoundParameters.ContainsKey('VlanId')) {
    $subnetCandidates = @($subnetCandidates | Where-Object { $_.subnetType -eq 'VLAN' -and $_.networkId -eq $VlanId })
}
$onCluster = @($subnetCandidates | Where-Object { $_.clusterReference -eq $cluster.extId })
if ($onCluster.Count -ge 1) { $subnetCandidates = $onCluster }
$subnetLabel = if ($SubnetName) { $SubnetName } else { "VLAN $VlanId" }
if ($subnetCandidates.Count -gt 1) {
    $choices = ($subnetCandidates | ForEach-Object { '{0} (vlan {1})' -f $_.name, $_.networkId }) -join ', '
    throw "Multiple subnets match '$subnetLabel' on $($cluster.name): $choices. Pass -SubnetName."
}
$subnet = Resolve-Single -Items $subnetCandidates -Label 'subnet' -Requested $subnetLabel
Write-Log -Message "Subnet $($subnet.name) vlan=$($subnet.networkId) ($($subnet.extId))"

$containers = @(Get-NutanixCollection -Path "/api/clustermgmt/$($script:ClusterVersion)/config/storage-containers")
$clusterContainers = @($containers | Where-Object {
        $_.clusterExtId -eq $cluster.extId -and -not $_.isInternal -and -not $_.isMarkedForRemoval
    })
if ($ContainerName) {
    $container = Resolve-Single -Items @($clusterContainers | Where-Object { $_.name -eq $ContainerName }) -Label 'storage container' -Requested $ContainerName
} else {
    $container = $clusterContainers | Where-Object { $_.name -like 'default-container*' -or $_.name -eq 'default' } | Select-Object -First 1
    if (-not $container) {
        $container = $clusterContainers | Where-Object { $_.name -eq 'SelfServiceContainer' } | Select-Object -First 1
    }
    if (-not $container) { $container = $clusterContainers | Select-Object -First 1 }
    if (-not $container) { throw "No storage container on cluster $($cluster.name). Pass -ContainerName." }
    Write-Log -Message "Using storage container $($container.name)"
}
$containerId = if ($container.containerExtId) { [string] $container.containerExtId } else { [string] $container.extId }
if (-not $containerId) { throw "Storage container $($container.name) has no containerExtId." }
Write-Log -Message "Container $($container.name) ($containerId)"

function New-BlankDisk {
    param([int] $Index, [int] $SizeGB)
    $bytes = [int64] $SizeGB * 1GB
    return New-Typed -Type 'vmm.v4.ahv.config.Disk' -Properties @{
        diskAddress = New-Typed -Type 'vmm.v4.ahv.config.DiskAddress' -Properties @{
            busType = 'SCSI'
            index   = $Index
        }
        backingInfo = New-Typed -Type 'vmm.v4.ahv.config.VmDisk' -Properties @{
            diskSizeBytes    = $bytes
            storageContainer = New-Typed -Type 'vmm.v4.ahv.config.VmDiskContainerReference' -Properties @{
                extId = $containerId
            }
        }
    }
}

function New-ImageDisk {
    param([string] $ImageExtId, [int64] $SizeBytes, [int] $Index)
    return New-Typed -Type 'vmm.v4.ahv.config.Disk' -Properties @{
        diskAddress = New-Typed -Type 'vmm.v4.ahv.config.DiskAddress' -Properties @{
            busType = 'SCSI'
            index   = $Index
        }
        backingInfo = New-Typed -Type 'vmm.v4.ahv.config.VmDisk' -Properties @{
            diskSizeBytes = $SizeBytes
            storageContainer = New-Typed -Type 'vmm.v4.ahv.config.VmDiskContainerReference' -Properties @{
                extId = $containerId
            }
            dataSource = @{
                reference = New-Typed -Type 'vmm.v4.ahv.config.ImageReference' -Properties @{
                    imageExtId     = $ImageExtId
                    storageCluster = New-Typed -Type 'vmm.v4.ahv.config.ClusterReference' -Properties @{
                        extId = $cluster.extId
                    }
                }
            }
        }
    }
}

function New-CloneDisk {
    param([string] $DiskExtId, [string] $VmExtId, [int64] $SizeBytes, [int] $Index)
    return New-Typed -Type 'vmm.v4.ahv.config.Disk' -Properties @{
        diskAddress = New-Typed -Type 'vmm.v4.ahv.config.DiskAddress' -Properties @{
            busType = 'SCSI'
            index   = $Index
        }
        backingInfo = New-Typed -Type 'vmm.v4.ahv.config.VmDisk' -Properties @{
            diskSizeBytes = $SizeBytes
            storageContainer = New-Typed -Type 'vmm.v4.ahv.config.VmDiskContainerReference' -Properties @{
                extId = $containerId
            }
            dataSource = @{
                reference = New-Typed -Type 'vmm.v4.ahv.config.VmDiskReference' -Properties @{
                    diskExtId   = $DiskExtId
                    vmReference = New-Typed -Type 'vmm.v4.ahv.config.VmReference' -Properties @{
                        extId = $VmExtId
                    }
                }
            }
        }
    }
}

$diskIndex = 0
$disks = [System.Collections.Generic.List[object]]::new()
switch ($PSCmdlet.ParameterSetName) {
    'BlankDisk' {
        $disks.Add((New-BlankDisk -Index $diskIndex -SizeGB $DiskSizeGB))
        $diskIndex++
    }
    'Image' {
        $images = @(Get-NutanixCollection -Path "/api/vmm/$($script:VmmVersion)/content/images")
        $imageMatches = @($images | Where-Object { $_.name -eq $ImageName -and $_.type -eq 'DISK_IMAGE' })
        if ($imageMatches.Count -eq 0) {
            $other = @($images | Where-Object { $_.name -eq $ImageName })
            if ($other.Count -gt 0) {
                throw "Image '$ImageName' is type $($other[0].type). Pass a DISK_IMAGE to -ImageName, or use -IsoName for an ISO."
            }
            throw "No disk image named '$ImageName'."
        }
        $localImages = @($imageMatches | Where-Object { @($_.clusterLocationExtIds) -contains $cluster.extId })
        $pool = if ($localImages.Count -gt 0) { $localImages } else { $imageMatches }
        $image = $pool | Sort-Object lastUpdateTime -Descending | Select-Object -First 1
        $imageBytes = [int64] $image.sizeBytes
        if ($imageBytes -lt 1) { throw "Disk image '$ImageName' has no size." }
        Write-Log -Message "Disk image $($image.name) ($($image.extId))"
        $disks.Add((New-ImageDisk -ImageExtId $image.extId -SizeBytes $imageBytes -Index $diskIndex))
        $diskIndex++
    }
    'CloneDisk' {
        $sources = @(Get-VmByName -VmName $SourceVmName)
        $source = Resolve-Single -Items $sources -Label 'source VM' -Requested $SourceVmName
        if ($source.cluster.extId -ne $cluster.extId) {
            throw "Source VM '$SourceVmName' is not on cluster $($cluster.name)."
        }
        $sourceDisks = @(Get-NutanixCollection -Path "/api/vmm/$($script:VmmVersion)/ahv/config/vms/$($source.extId)/disks")
        $scsi = $sourceDisks | Where-Object { $_.diskAddress.busType -eq 'SCSI' } | Sort-Object { $_.diskAddress.index } | Select-Object -First 1
        if (-not $scsi) { $scsi = $sourceDisks | Select-Object -First 1 }
        $sourceDiskId = [string] $scsi.backingInfo.diskExtId
        $sourceBytes = [int64] $scsi.backingInfo.diskSizeBytes
        if (-not $sourceDiskId -or $sourceBytes -lt 1) { throw "Source VM '$SourceVmName' has no disk to clone." }
        Write-Log -Message "Cloning disk $sourceDiskId from $SourceVmName"
        $disks.Add((New-CloneDisk -DiskExtId $sourceDiskId -VmExtId $source.extId -SizeBytes $sourceBytes -Index $diskIndex))
        $diskIndex++
    }
}

if ($AdditionalDiskGB) {
    foreach ($extra in $AdditionalDiskGB) {
        $disks.Add((New-BlankDisk -Index $diskIndex -SizeGB $extra))
        $diskIndex++
    }
}

$cdRoms = @()
if ($IsoName) {
    if (-not $images) {
        $images = @(Get-NutanixCollection -Path "/api/vmm/$($script:VmmVersion)/content/images")
    }
    $isoMatches = @($images | Where-Object { $_.name -eq $IsoName -and $_.type -eq 'ISO_IMAGE' })
    if ($isoMatches.Count -eq 0) {
        $other = @($images | Where-Object { $_.name -eq $IsoName })
        if ($other.Count -gt 0) {
            throw "Image '$IsoName' is type $($other[0].type). -IsoName needs an ISO_IMAGE."
        }
        throw "No ISO image named '$IsoName'."
    }
    $iso = $isoMatches | Sort-Object lastUpdateTime -Descending | Select-Object -First 1
    Write-Log -Message "ISO $($iso.name) ($($iso.extId))"
    $cdRoms = @(
        New-Typed -Type 'vmm.v4.ahv.config.CdRom' -Properties @{
            diskAddress = New-Typed -Type 'vmm.v4.ahv.config.CdRomAddress' -Properties @{
                busType = 'SATA'
                index   = 0
            }
            backingInfo = New-Typed -Type 'vmm.v4.ahv.config.VmDisk' -Properties @{
                diskSizeBytes = [int64] $iso.sizeBytes
                dataSource = @{
                    reference = New-Typed -Type 'vmm.v4.ahv.config.ImageReference' -Properties @{
                        imageExtId     = $iso.extId
                        storageCluster = New-Typed -Type 'vmm.v4.ahv.config.ClusterReference' -Properties @{
                            extId = $cluster.extId
                        }
                    }
                }
            }
        }
    )
}

$nicNetwork = @{
    nicType = 'NORMAL_NIC'
    subnet  = New-Typed -Type 'vmm.v4.ahv.config.SubnetReference' -Properties @{ extId = $subnet.extId }
    vlanMode = 'ACCESS'
}
if ($IpAddress) {
    $nicNetwork['ipv4Config'] = New-Typed -Type 'vmm.v4.ahv.config.Ipv4Config' -Properties @{
        shouldAssignIp = $true
        ipAddress      = New-Typed -Type 'common.v1.config.IPv4Address' -Properties @{
            value        = $IpAddress
            prefixLength = 32
        }
    }
    # IPv4 address objects use the common v1 contract, not the vmm object version.
    $nicNetwork['ipv4Config'].ipAddress['$reserved'] = [ordered]@{ '$fv' = 'v1.r0' }
}

$nics = @(
    New-Typed -Type 'vmm.v4.ahv.config.Nic' -Properties @{
        nicBackingInfo = New-Typed -Type 'vmm.v4.ahv.config.VirtualEthernetNic' -Properties @{
            model       = 'VIRTIO'
            isConnected = $true
        }
        nicNetworkInfo = New-Typed -Type 'vmm.v4.ahv.config.VirtualEthernetNicNetworkInfo' -Properties $nicNetwork
    }
)

$vmBody = New-Typed -Type 'vmm.v4.ahv.config.Vm' -Properties @{
    name              = $Name
    numSockets        = $NumSockets
    numCoresPerSocket = $CoresPerSocket
    memorySizeBytes   = [int64] $MemoryGB * 1GB
    cluster           = New-Typed -Type 'vmm.v4.ahv.config.ClusterReference' -Properties @{ extId = $cluster.extId }
    disks             = @($disks)
    nics              = $nics
}
if ($Description) { $vmBody['description'] = $Description }
if ($cdRoms.Count -gt 0) {
    $vmBody['cdRoms'] = $cdRoms
    $vmBody['bootConfig'] = New-Typed -Type 'vmm.v4.ahv.config.LegacyBoot' -Properties @{
        bootOrder = @('CDROM', 'DISK', 'NETWORK')
    }
}

$action = if ($NoPowerOn) { 'Create AHV VM (powered off)' } else { 'Create AHV VM and power it on' }
if (-not $PSCmdlet.ShouldProcess("$Name on $($cluster.name)", $action)) {
    Write-Log -Message "WhatIf body for $Name"
    Write-Host ($vmBody | ConvertTo-Json -Depth 30)
    return
}

Write-Log -Message "Creating $Name"
$created = Invoke-NutanixApi -Method POST -Path "/api/vmm/$($script:VmmVersion)/ahv/config/vms" -Body $vmBody
$taskId = [string] $created.Body.data.extId
if (-not $taskId) {
    $location = Get-HeaderValue -Headers $created.Headers -Name 'Location'
    if ($location -match 'tasks/([^/?]+)') { $taskId = [uri]::UnescapeDataString($Matches[1]) }
}
if (-not $taskId) { throw 'Create VM was accepted but Prism Central did not return a task id.' }
$createTask = Wait-NutanixTask -TaskId $taskId -Label "Create $Name"

$vmId = $null
$affected = @($createTask.entitiesAffected) | Where-Object { $_.name -eq $Name -and $_.rel -match 'vm' } | Select-Object -First 1
if (-not $affected) {
    $affected = @($createTask.entitiesAffected) | Where-Object { $_.rel -match 'vmm:ahv:config:vm' } | Select-Object -First 1
}
if ($affected.extId) { $vmId = [string] $affected.extId }
if (-not $vmId) {
    $vmId = (Get-VmByName -VmName $Name | Select-Object -First 1).extId
}
if (-not $vmId) { throw "Create task succeeded but VM '$Name' was not found." }

if (-not $NoPowerOn) {
    $vmGet = Invoke-NutanixApi -Method GET -Path "/api/vmm/$($script:VmmVersion)/ahv/config/vms/$vmId"
    if (-not $vmGet.ETag) { throw "VM '$Name' did not return an ETag, so it cannot be powered on." }
    Write-Log -Message "Powering on $Name"
    # Power-on rejects a request body. If-Match must be the raw ETag; HttpClient
    # sends it without treating the value as a quoted entity-tag.
    $powered = Invoke-NutanixApi -Method POST -Path "/api/vmm/$($script:VmmVersion)/ahv/config/vms/$vmId/`$actions/power-on" -IfMatch $vmGet.ETag
    $powerTaskId = [string] $powered.Body.data.extId
    if (-not $powerTaskId) { throw 'Power-on was accepted but Prism Central did not return a task id.' }
    Wait-NutanixTask -TaskId $powerTaskId -Label "Power on $Name" | Out-Null
}

$final = $null
for ($try = 0; $try -lt 5; $try++) {
    $final = (Invoke-NutanixApi -Method GET -Path "/api/vmm/$($script:VmmVersion)/ahv/config/vms/$vmId").Body.data
    if ($NoPowerOn -or $final.powerState -eq 'ON') { break }
    Start-Sleep -Seconds 2
}
if (-not $NoPowerOn -and $final.powerState -ne 'ON') {
    throw "Power-on task succeeded but VM '$Name' powerState is $($final.powerState)."
}

$result = [pscustomobject]@{
    Name         = $final.name
    ExtId        = $final.extId
    Cluster      = $cluster.name
    PowerState   = [string] $final.powerState
    MemoryBytes  = [int64] $final.memorySizeBytes
    Sockets      = [int] $final.numSockets
    Cores        = [int] $final.numCoresPerSocket
    DiskCount    = $(if ($null -eq $final.disks) { 0 } else { @($final.disks).Count })
    CdRomCount   = $(if ($null -eq $final.cdRoms) { 0 } else { @($final.cdRoms).Count })
    Subnet       = $subnet.name
    SubnetExtId  = $subnet.extId
    Container    = $container.name
    CreateTaskId = $taskId
}
Write-Log -Message "Created $($result.Name) $($result.ExtId) power=$($result.PowerState) disks=$($result.DiskCount) cdroms=$($result.CdRomCount)"
$result
