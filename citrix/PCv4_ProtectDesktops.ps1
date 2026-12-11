<#
.SYNOPSIS
    Protects named AHV VMs with a local Prism Central protection policy.
.DESCRIPTION
    Replaces the August 2017 script (Get-BrokerCatalog, Get-BrokerMachine,
    Get-NTNXProtectionDomain, Add-NTNXProtectionDomain, Add-NTNXProtectionDomainVM).
    Prism Central v4 has no protection-domain list. This script uses a local protection policy:
    POST /api/prism/v4.x/config/categories,
    POST /api/vmm/v4.x/ahv/config/vms/{vmExtId}/$actions/associate-categories,
    POST /api/datapolicies/v4.x/config/protection-policies.
    The policy keeps crash-consistent recovery points on one AHV cluster. It does not
    replicate to another site and it does not change an existing policy.
    The policy protects every VM that carries the category, now and later, not only the VMs matched in this run.
    -CatalogName is the Citrix half. When it is set, the VM list is the catalog's HostedMachineName values.
    If the Citrix broker snap-in is not installed, the script stops. It does not fall back to -Name.
.PARAMETER Name
    VM name wildcard. * and ? are supported. Required when -CatalogName is not set.
.PARAMETER PolicyName
    Name of the protection policy to create. An existing policy with this name is left alone.
.PARAMETER CategoryKey
    Category key applied to the VMs and referenced by the policy.
.PARAMETER CategoryValue
    Category value applied to the VMs and referenced by the policy.
.PARAMETER CatalogName
    Citrix broker catalog. The protected VMs are that catalog's HostedMachineName values.
.PARAMETER SkipCertificateCheck
    Skip TLS certificate validation for Prism Central. Use this only in a lab with a
    self-signed certificate. Without it, the script validates the certificate.
.EXAMPLE
    .\PCv4_ProtectDesktops.ps1 -PrismCentral pc.corp.local -UserName svc -Password $secure -Name 'desktop*' -ClusterName AHV-01 -PolicyName LocalDesktops -CategoryKey AppTier -CategoryValue Desktop
.EXAMPLE
    .\PCv4_ProtectDesktops.ps1 -PrismCentral pc.corp.local -UserName svc -Password $secure -Name 'desktop*' -ClusterName AHV-01 -PolicyName LocalDesktops -CategoryKey AppTier -CategoryValue Desktop -SkipCertificateCheck

    Same run against a lab Prism Central with a self-signed certificate.
    The script accepts any certificate and prints a warning.
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $true)][Alias('nxIP')][string] $PrismCentral,
    [Parameter(Mandatory = $true)][Alias('nxUser')][string] $UserName,
    [Parameter(Mandatory = $true)][Alias('nxPassword')][object] $Password,
    [string] $Name,
    [Parameter(Mandatory = $true)][string] $PolicyName,
    [Parameter(Mandatory = $true)][string] $CategoryKey,
    [Parameter(Mandatory = $true)][string] $CategoryValue,
    [Parameter(Mandatory = $true)][string] $ClusterName,
    [string] $CatalogName,
    [int] $Retention = 1,
    [int] $RpoSeconds = 3600,
    [int] $Port = 9440,
    [switch] $SkipCertificateCheck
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
            # associate-categories rejects Content-Type charset=utf-8 as an invalid ETag.
            if ($IfMatch) {
                $request.Content = [System.Net.Http.ByteArrayContent]::new([Text.Encoding]::UTF8.GetBytes($json))
                [void]$request.Content.Headers.TryAddWithoutValidation('Content-Type', 'application/json')
            } else {
                $request.Content = [System.Net.Http.StringContent]::new($json, [Text.Encoding]::UTF8, 'application/json')
            }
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

$catalogNames = $null
if ($CatalogName) {
    if (-not (Get-Command Get-BrokerMachine -ErrorAction SilentlyContinue)) {
        try { Add-PSSnapin Citrix.Broker.Admin.V2 -ErrorAction Stop } catch { }
    }
    if (-not (Get-Command Get-BrokerMachine -ErrorAction SilentlyContinue)) {
        throw "Citrix broker snap-in is not installed. Catalog '$CatalogName' was not read, and -Name was not used instead."
    }
    $machines = @(Get-BrokerMachine -CatalogName $CatalogName -MaxRecordCount 5000)
    $catalogNames = @($machines | ForEach-Object {
            $hosted = [string] $_.HostedMachineName
            if ($hosted -match '\\') { $hosted.Split('\')[-1] } else { $hosted }
        } | Where-Object { $_ })
    if ($catalogNames.Count -eq 0) { throw "Catalog '$CatalogName' has no hosted machine names." }
    Write-PCv4Log "Broker catalog ${CatalogName}: $($catalogNames.Count) machine(s)"
} elseif (-not $Name) {
    throw 'Pass -Name, or pass -CatalogName when the Citrix broker snap-in is installed.'
}

Initialize-PCv4 -PrismCentral $PrismCentral -UserName $UserName -Password $Password -Port $Port -SkipCertificateCheck:$SkipCertificateCheck
Initialize-PCv4Apis
$script:PCv4DataPolicies = Resolve-PCv4Version -Label 'datapolicies' -ProbePath '/api/datapolicies/{version}/config/protection-policies?$limit=1'
$categoryVersion = Resolve-PCv4Version -Label 'categories' -ProbePath '/api/prism/{version}/config/categories?$limit=1'

$policies = @(Get-PCv4List -Path "/api/datapolicies/$($script:PCv4DataPolicies)/config/protection-policies")
Write-PCv4Log ("Protection policies: " + ($(if ($policies.Count) { ($policies.name -join ', ') } else { 'none' })))
$existingPolicy = $policies | Where-Object { $_.name -eq $PolicyName } | Select-Object -First 1
if ($existingPolicy) { throw "Protection policy '$PolicyName' already exists. This script does not change an existing policy." }

$clusters = @(Get-PCv4AhvClusters | Where-Object { $_.name -eq $ClusterName })
if ($clusters.Count -ne 1) { throw "No AHV cluster named '$ClusterName'." }
$clusterId = [string] $clusters[0].extId

$domainManagers = @(Get-PCv4List -Path "/api/prism/$($script:PCv4Prism)/config/domain-managers")
if ($domainManagers.Count -lt 1 -or -not $domainManagers[0].extId) { throw 'Prism Central did not return a domain manager.' }
$domainManagerId = [string] $domainManagers[0].extId

$vms = @(Get-PCv4Vms | Where-Object { [string] $_.cluster.extId -eq $clusterId })
if ($catalogNames) {
    $vms = @($vms | Where-Object { $catalogNames -contains $_.name })
} else {
    $vms = @($vms | Where-Object { $_.name -like $Name })
}
if ($vms.Count -eq 0) { throw "No VM on $ClusterName matches '$Name'." }
Write-PCv4Log "Matched $($vms.Count) VM(s)"

$target = "policy $PolicyName for $($vms.name -join ', ') with ${CategoryKey}:${CategoryValue}"
if (-not $PSCmdlet.ShouldProcess($target, 'Create a local protection policy')) {
    [pscustomobject]@{
        Policy    = $PolicyName
        Category  = "${CategoryKey}:${CategoryValue}"
        Vms       = ($vms.name -join ', ')
        Cluster   = $ClusterName
        Retention = $Retention
        Action    = 'WhatIf'
    }
    return
}

$filter = "key eq '$CategoryKey' and value eq '$CategoryValue'"
$found = @(Get-PCv4List -Path ("/api/prism/$categoryVersion/config/categories?`$filter=" + [uri]::EscapeDataString($filter)))
$category = $found | Select-Object -First 1
if (-not $category) {
    $created = Invoke-PCv4 -Method POST -Path "/api/prism/$categoryVersion/config/categories" -Body (New-PCv4Object 'prism.v4.config.Category' @{
            key   = $CategoryKey
            value = $CategoryValue
        })
    if ($created.Body.data.extId -and $created.Body.data.extId -notlike 'ZXJnb24=*') {
        $categoryId = [string] $created.Body.data.extId
    } else {
        $task = Wait-PCv4Task -TaskId ([string] $created.Body.data.extId) -Label "Category ${CategoryKey}:${CategoryValue}"
        $categoryId = [string] $task.completionDetails.value
        if (-not $categoryId) {
            $again = @(Get-PCv4List -Path ("/api/prism/$categoryVersion/config/categories?`$filter=" + [uri]::EscapeDataString($filter)))
            $categoryId = [string] $again[0].extId
        }
    }
    Write-PCv4Log "Category ${CategoryKey}:${CategoryValue} ($categoryId)"
} else {
    $categoryId = [string] $category.extId
    Write-PCv4Log "Category ${CategoryKey}:${CategoryValue} already exists ($categoryId)"
}

foreach ($vm in $vms) {
    $current = Invoke-PCv4 -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)"
    $already = @($current.Body.data.categories) | Where-Object { [string] $_.extId -eq $categoryId }
    if ($already) {
        Write-PCv4Log "$($vm.name) already has ${CategoryKey}:${CategoryValue}"
        continue
    }
    $assoc = Invoke-PCv4 -Method POST -Path "/api/vmm/$($script:PCv4Vmm)/ahv/config/vms/$($vm.extId)/`$actions/associate-categories" -IfMatch $current.ETag -Body (New-PCv4Object 'vmm.v4.ahv.config.AssociateVmCategoriesParams' @{
            categories = @((New-PCv4Object 'vmm.v4.ahv.config.CategoryReference' @{ extId = $categoryId }))
        })
    Wait-PCv4Task -TaskId ([string] $assoc.Body.data.extId) -Label "Category on $($vm.name)" | Out-Null
}

$policyBody = New-PCv4Object 'datapolicies.v4.config.ProtectionPolicy' @{
    name                     = $PolicyName
    categoryIds              = @($categoryId)
    replicationLocations     = @(
        (New-PCv4Object 'datapolicies.v4.config.ReplicationLocation' @{
                label                 = 'local'
                domainManagerExtId    = $domainManagerId
                isPrimary             = $true
                replicationSubLocation = (New-PCv4Object 'datapolicies.v4.config.NutanixCluster' @{
                        clusterExtIds = @($clusterId)
                    })
            })
    )
    replicationConfigurations = @(
        (New-PCv4Object 'datapolicies.v4.config.ReplicationConfiguration' @{
                sourceLocationLabel = 'local'
                schedule            = (New-PCv4Object 'datapolicies.v4.config.Schedule' @{
                        recoveryPointType                 = 'CRASH_CONSISTENT'
                        recoveryPointObjectiveTimeSeconds = $RpoSeconds
                        retention                         = (New-PCv4Object 'datapolicies.v4.config.LinearRetention' @{
                                local = $Retention
                            })
                    })
            })
    )
}
$posted = Invoke-PCv4 -Method POST -Path "/api/datapolicies/$($script:PCv4DataPolicies)/config/protection-policies" -Body $policyBody
$policyTask = Wait-PCv4Task -TaskId ([string] $posted.Body.data.extId) -Label "Policy $PolicyName"
$policyId = [string] $policyTask.completionDetails.value
if (-not $policyId) {
    $listed = @(Get-PCv4List -Path "/api/datapolicies/$($script:PCv4DataPolicies)/config/protection-policies")
    $policyId = [string](($listed | Where-Object { $_.name -eq $PolicyName } | Select-Object -First 1).extId)
}
Write-PCv4Log "Local protection policy $PolicyName ($policyId)"
[pscustomobject]@{
    Policy    = $PolicyName
    PolicyId  = $policyId
    Category  = "${CategoryKey}:${CategoryValue}"
    CategoryId = $categoryId
    Vms       = ($vms.name -join ', ')
    Cluster   = $ClusterName
    Retention = $Retention
    Action    = 'Protected'
}

