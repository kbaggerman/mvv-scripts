<#
.SYNOPSIS
    Standalone idle-desktop script. Does not load another script.
.DESCRIPTION
    Keeps both behaviors from the earlier posts.
    Pass -DDC to use Citrix. Only assigned (private) desktops with a user are considered; pooled
    and shared desktops are never touched. Each run moves an idle desktop one step, and only after
    -GraceDays have passed since the previous step:
      1. Warn: mail the assigned user (when -From is given) and record the date.
      2. Maintenance: still idle -GraceDays after the warning, so maintenance mode is enabled.
      3. Remove: only with -RemoveMachines, still idle -GraceDays after step 2, so the machine is
         removed from the catalog (Remove-BrokerMachine; the VM itself is not deleted).
    A desktop whose user connects again is taken out of the process (and out of maintenance mode
    if this script put it there). Machines that were already in maintenance mode for another
    reason are skipped. Progress is kept in idle-state.json in -OutputPath, so run the script from
    the same place each time. Every change honors -WhatIf.
    Mail is sent with Microsoft Graph (Send-MgUserMail, module Microsoft.Graph.Users.Actions) from
    the -From mailbox. For scheduled runs, use an app registration with the Mail.Send application
    permission and a certificate (-TenantId, -ClientId, -CertificateThumbprint), and limit that app
    to the sending mailbox in Exchange Online. Without those three, the script signs in
    interactively with the delegated Mail.Send scope. -WhatIf does not connect to Graph.
    Pass -PrismCentral to write an AHV idle report from the v4 VM list. A VM is idle when it is
    powered off, or when guest tools report a last boot older than -IdleDays.
    The Citrix path runs only in Windows PowerShell 5.1 because it uses the Citrix snap-in.
.PARAMETER SkipCertificateCheck
    Skip TLS certificate validation for Prism Central. Use this only in a lab with a
    self-signed certificate. Without it, the script validates the certificate.
.EXAMPLE
    .\PCv4_DesktopUtilization.ps1 -DDC ddc.corp.local -From xd-admin@corp.com -Bcc ops@corp.com -WhatIf
.EXAMPLE
    .\PCv4_DesktopUtilization.ps1 -DDC ddc.corp.local -From xd-admin@corp.com -TenantId $tenant -ClientId $appId `
        -CertificateThumbprint $thumb -IdleDays 30 -GraceDays 3 -RemoveMachines -Confirm:$false
.EXAMPLE
    .\PCv4_DesktopUtilization.ps1 -PrismCentral pc -UserName svc -Password $secure -IdleDays 30
.EXAMPLE
    .\PCv4_DesktopUtilization.ps1 -PrismCentral pc -UserName svc -Password $secure -IdleDays 30 -SkipCertificateCheck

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
    [Alias('nxIP')][string] $PrismCentral,
    [Alias('nxUser')][string] $UserName,
    [Alias('nxPassword')][object] $Password,
    [string] $DDC,
    [string] $From,
    [string] $Bcc,
    [string] $TenantId,
    [string] $ClientId,
    [string] $CertificateThumbprint,
    [int] $IdleDays = 30,
    [ValidateRange(1, 365)][int] $GraceDays = 3,
    [switch] $RemoveMachines,
    [string] $OutputPath = (Join-Path $env:TEMP 'PCv4-DesktopUtilization'),
    [int] $Port = 9440,
    [switch] $SkipCertificateCheck
)
$ErrorActionPreference = 'Stop'
if (-not $PrismCentral -and -not $DDC) { throw 'Pass -PrismCentral, -DDC, or both.' }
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

$cutoff = (Get-Date).AddDays(-1 * $IdleDays)
$citrixResult = $null
if ($DDC) {
    if ($PSVersionTable.PSVersion.Major -ge 6) {
        throw 'The Citrix path uses the Citrix PowerShell snap-in. Run PCv4_DesktopUtilization.ps1 in Windows PowerShell 5.1.'
    }
    if (-not (Get-PSSnapin -Registered -Name 'Citrix*' -ErrorAction SilentlyContinue)) {
        throw 'The Citrix snap-in is not installed on this computer.'
    }
    Add-PSSnapin Citrix* -ErrorAction Stop
    Import-Module ActiveDirectory -ErrorAction Stop
    $today = (Get-Date).Date
    New-Item -ItemType Directory -Force -Path $OutputPath | Out-Null
    $stateFile = Join-Path $OutputPath 'idle-state.json'
    # machine name -> @{ Stage = 'Warned' | 'Maintenance'; Since = 'yyyy-MM-dd' }
    $state = @{}
    if (Test-Path $stateFile) {
        $saved = Get-Content -Path $stateFile -Raw | ConvertFrom-Json
        foreach ($p in @($saved.PSObject.Properties)) { $state[$p.Name] = @{ Stage = [string] $p.Value.Stage; Since = [string] $p.Value.Since } }
    }
    $stateChanged = $false
    Write-PCv4Log "Citrix idle check on $DDC, last connection before $($cutoff.ToString('yyyy-MM-dd')), $GraceDays grace day(s) per step"
    $graph = $false
    if (-not $From) {
        Write-PCv4Log 'No -From: users are not mailed, the grace periods still apply.' -Severity WARN
    } elseif ($WhatIfPreference) {
        Write-PCv4Log 'WhatIf: not connecting to Microsoft Graph, no mail is sent.'
    } else {
        if (-not (Get-Module -ListAvailable -Name Microsoft.Graph.Users.Actions)) {
            throw 'Mail needs the Microsoft.Graph.Users.Actions module: Install-Module Microsoft.Graph.Users.Actions -Scope CurrentUser'
        }
        Import-Module Microsoft.Graph.Authentication, Microsoft.Graph.Users.Actions -ErrorAction Stop
        if ($TenantId -and $ClientId -and $CertificateThumbprint) {
            Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -NoWelcome -ErrorAction Stop
        } elseif ($TenantId -or $ClientId -or $CertificateThumbprint) {
            throw 'App-only mail needs all three of -TenantId, -ClientId and -CertificateThumbprint.'
        } else {
            Connect-MgGraph -Scopes 'Mail.Send' -NoWelcome -ErrorAction Stop
        }
        $graph = $true
        Write-PCv4Log "Connected to Microsoft Graph, mail is sent as $From"
    }

    # Assigned (private) desktops with a user only. Pooled and shared desktops are never touched.
    $desktops = @(Get-BrokerDesktop -MaxRecordCount 100000 -AdminAddress $DDC | Where-Object {
            [string] $_.DesktopKind -eq 'Private' -and @($_.AssociatedUserNames).Count -gt 0
        })
    Write-PCv4Log "Assigned desktops $($desktops.Count)"

    $actions = foreach ($desktop in $desktops) {
        $machineName = if ($desktop.MachineName) { [string] $desktop.MachineName } else { [string] $desktop.HostedMachineName }
        $display = if ($desktop.HostedMachineName) { [string] $desktop.HostedMachineName } else { $machineName }
        $idle = $desktop.LastConnectionTime -and $desktop.LastConnectionTime -le $cutoff
        $entry = $state[$machineName]
        $broker = Get-BrokerMachine -MachineName $machineName -AdminAddress $DDC -ErrorAction SilentlyContinue
        $inMaintenance = [bool] ($broker -and $broker.InMaintenanceMode)
        $account = [string] (@($desktop.AssociatedUserNames) | Select-Object -First 1)
        $sam = if ($account -match '\\') { $account.Split('\')[-1] } else { $account }
        $action = $null

        if (-not $idle) {
            if ($entry) {
                # the user came back: undo what this script did
                if ($entry.Stage -eq 'Maintenance' -and $inMaintenance) {
                    if ($PSCmdlet.ShouldProcess($machineName, 'Disable maintenance mode (user connected again)')) {
                        Set-BrokerMachineMaintenanceMode -InputObject $machineName -MaintenanceMode $false -AdminAddress $DDC
                        $state.Remove($machineName); $stateChanged = $true
                    }
                } elseif ($PSCmdlet.ShouldProcess($machineName, 'Clear idle warning (user connected again)')) {
                    $state.Remove($machineName); $stateChanged = $true
                }
                $action = 'Reset'
            }
        } elseif (-not $entry) {
            if ($inMaintenance) {
                $action = 'Skipped: already in maintenance mode'
            } else {
                $mail = $null
                if ($sam) {
                    $user = Get-ADUser -Identity $sam -Properties EmailAddress -ErrorAction SilentlyContinue
                    $mail = $user.EmailAddress
                }
                $deadline = $today.AddDays($GraceDays).ToString('yyyy-MM-dd')
                $then = if ($RemoveMachines) { 'put in maintenance mode and later removed' } else { 'put in maintenance mode' }
                $mailFailed = $false
                if ($PSCmdlet.ShouldProcess($machineName, "Warn $sam (log on before $deadline)")) {
                    if ($graph -and $mail) {
                        $message = @{
                            subject = 'Your virtual desktop has not been used for a while'
                            body = @{
                                contentType = 'Text'
                                content = "Your virtual desktop ($display) has not been used since $($desktop.LastConnectionTime.ToString('yyyy-MM-dd')). " +
                                          "Log on before $deadline to keep it. After that date it will be $then."
                            }
                            toRecipients = @(@{ emailAddress = @{ address = $mail } })
                        }
                        if ($Bcc) { $message.bccRecipients = @(@{ emailAddress = @{ address = $Bcc } }) }
                        try {
                            Send-MgUserMail -UserId $From -BodyParameter @{ message = $message; saveToSentItems = $true } -ErrorAction Stop
                        } catch {
                            # not recorded as warned, so the next run tries again
                            Write-PCv4Log "$display : mail to $mail failed: $($_.Exception.Message)" -Severity WARN
                            $mailFailed = $true
                        }
                    } elseif (-not $mail) {
                        Write-PCv4Log "$display : no mail address for '$sam', not mailed" -Severity WARN
                    }
                    if (-not $mailFailed) {
                        $state[$machineName] = @{ Stage = 'Warned'; Since = $today.ToString('yyyy-MM-dd') }; $stateChanged = $true
                    }
                }
                $action = if ($mailFailed) { 'Mail failed, retried next run' } else { 'Warned' }
            }
        } else {
            $age = ($today - [datetime]::ParseExact($entry.Since, 'yyyy-MM-dd', $null)).Days
            if ($entry.Stage -eq 'Warned') {
                if ($age -lt $GraceDays) {
                    $action = "Waiting: maintenance mode from $(([datetime]::ParseExact($entry.Since, 'yyyy-MM-dd', $null)).AddDays($GraceDays).ToString('yyyy-MM-dd'))"
                } elseif ($inMaintenance) {
                    $action = 'Skipped: put in maintenance mode by someone else'
                } else {
                    if ($PSCmdlet.ShouldProcess($machineName, 'Enable maintenance mode')) {
                        Set-BrokerMachineMaintenanceMode -InputObject $machineName -MaintenanceMode $true -AdminAddress $DDC
                        $state[$machineName] = @{ Stage = 'Maintenance'; Since = $today.ToString('yyyy-MM-dd') }; $stateChanged = $true
                    }
                    $action = 'MaintenanceMode'
                }
            } elseif ($entry.Stage -eq 'Maintenance') {
                if (-not $inMaintenance) {
                    # an admin took it out of maintenance mode: stop here
                    if ($PSCmdlet.ShouldProcess($machineName, 'Clear idle state (maintenance mode was turned off by someone else)')) {
                        $state.Remove($machineName); $stateChanged = $true
                    }
                    $action = 'Reset: maintenance mode turned off by someone else'
                } elseif (-not $RemoveMachines) {
                    $action = 'In maintenance mode (pass -RemoveMachines to remove)'
                } elseif ($age -lt $GraceDays) {
                    $action = "Waiting: removal from $(([datetime]::ParseExact($entry.Since, 'yyyy-MM-dd', $null)).AddDays($GraceDays).ToString('yyyy-MM-dd'))"
                } else {
                    if ($PSCmdlet.ShouldProcess($machineName, 'Remove from the machine catalog')) {
                        Remove-BrokerMachine -MachineName $machineName -AdminAddress $DDC -Force
                        $state.Remove($machineName); $stateChanged = $true
                    }
                    $action = 'Removed'
                }
            }
        }
        if ($action) {
            Write-PCv4Log "$display ($sam, last connection $($desktop.LastConnectionTime)): $action"
            [pscustomobject]@{ Desktop = $display; User = $sam; LastConnection = $desktop.LastConnectionTime; Action = $action }
        }
    }
    if ($stateChanged) {
        $out = [ordered]@{}
        foreach ($k in ($state.Keys | Sort-Object)) { $out[$k] = [ordered]@{ Stage = $state[$k].Stage; Since = $state[$k].Since } }
        ([pscustomobject] $out) | ConvertTo-Json -Depth 3 | Set-Content -Path $stateFile -Encoding utf8
        Write-PCv4Log "Wrote $stateFile"
    }
    if ($graph) { Disconnect-MgGraph | Out-Null }
    $citrixResult = @($actions)
}

$ahvResult = $null
if ($PrismCentral) {
    if (-not $UserName -or $null -eq $Password) { throw 'Pass -UserName and -Password with -PrismCentral.' }
    Initialize-PCv4 -PrismCentral $PrismCentral -UserName $UserName -Password $Password -Port $Port -SkipCertificateCheck:$SkipCertificateCheck
    Initialize-PCv4Apis
    $clusterById = @{}
    foreach ($cluster in @(Get-PCv4Clusters)) { if ($cluster.extId) { $clusterById[[string] $cluster.extId] = $cluster.name } }
    $utcCutoff = $cutoff.ToUniversalTime()
    $rows = foreach ($vm in @(Get-PCv4Vms)) {
        $boot = $null
        if ($vm.guestTools.guestInfo.lastBootUpTime) {
            try { $boot = [datetime] $vm.guestTools.guestInfo.lastBootUpTime } catch { $boot = $null }
        }
        $status = 'Unknown'
        if ([string] $vm.powerState -eq 'OFF') { $status = 'Idle' }
        elseif ($boot -and $boot.ToUniversalTime() -le $utcCutoff) { $status = 'Idle' }
        elseif ($boot) { $status = 'Active' }
        $clusterId = $vm.cluster.extId
        [pscustomobject]@{
            Name = $vm.name
            Cluster = $(if ($clusterId -and $clusterById.ContainsKey([string] $clusterId)) { $clusterById[[string] $clusterId] } else { '' })
            PowerState = [string] $vm.powerState
            LastBoot = $(if ($boot) { $boot.ToString('yyyy-MM-dd HH:mm') } else { '' })
            Status = $status
        }
    }
    $rows = @($rows | Where-Object { $null -ne $_ })
    New-Item -ItemType Directory -Force -Path $OutputPath | Out-Null
    $file = Join-Path $OutputPath 'desktop-utilization.csv'
    $rows | Export-Csv -Path $file -NoTypeInformation -Encoding utf8
    $idle = @($rows | Where-Object { $_.Status -eq 'Idle' }).Count
    $active = @($rows | Where-Object { $_.Status -eq 'Active' }).Count
    $unknown = @($rows | Where-Object { $_.Status -eq 'Unknown' }).Count
    Write-PCv4Log "VMs $($rows.Count); idle $idle; active $active; unknown $unknown"
    Write-PCv4Log "Wrote $file"
    $ahvResult = [pscustomobject]@{ Total = $rows.Count; Idle = $idle; Active = $active; Unknown = $unknown; Csv = $file }
}
[pscustomobject]@{ Citrix = $citrixResult; Ahv = $ahvResult }
