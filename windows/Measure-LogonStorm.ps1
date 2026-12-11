<#
.SYNOPSIS
    Measures the logon storm at your profile share: steady-state IOPS, peak IOPS, the ratio between
    them, I/O size and latency.
.DESCRIPTION
    Companion to "The logon storm: what your FSLogix storage is actually sized for" on
    blog.myvirtualvision.com. Microsoft's sample puts the sign-in peak at 3.75 times steady state.
    This script measures your own ratio.

    The script has two modes.

    Collect (the default) samples the SMB Client Shares performance counters on one or more
    session hosts and appends one CSV row per host, share and sample. It measures what the hosts
    ask of the share, so it works the same way for Azure Files, Azure NetApp Files, FSx for
    Windows, Nutanix Files or a Windows file server. Run it from one computer with -ComputerName
    listing your session hosts, so every sample uses the same clock.

    The counters are read as raw CIM classes and the rates are calculated here. The class names
    are not localized, so the script also works on a Dutch or German Windows install.

    Analyze (-Analyze) reads one or more of those CSV files, adds up all hosts per sample and
    reports:
      - steady state: the median IOPS in a window you name with -SteadyFrom and -SteadyTo
      - the sign-in peak and the sign-out peak: the busiest -PeakWindowMinutes before and after
        -SplitAt
      - the peak-to-steady ratio, next to Microsoft's sample of 3.75
      - IOPS per session, next to Microsoft's sample of 10 and 37.5
      - average I/O size and MiB/s at the peak, which is what Azure NetApp Files and FSx size on
      - metadata requests per second at the peak (opens and closes), which Azure Files caps
        separately from IOPS
      - latency at the peak and in steady state

    IOPS in this script means data requests: reads plus writes, as in Microsoft's sizing example.
    Metadata requests are reported separately.

    Read-only. The script changes nothing on the hosts or the share.

    What it does not see: I/O that FSLogix Cloud Cache serves from the local cache, and I/O
    that does not go over SMB. Storage-side metrics (Azure Monitor, CloudWatch, Prism) count
    the same storm from the other end and are a good cross-check.
.PARAMETER ComputerName
    Session hosts to sample. The default is this computer. Remote hosts are reached over
    WinRM (WS-Management), as with any CIM session.
.PARAMETER Credential
    Optional credential for the remote hosts.
.PARAMETER Share
    Which SMB share instances to keep, as a wildcard against the counter instance name, which
    looks like \\server\share. The default keeps every share. Example: '*\profiles*'.
.PARAMETER IntervalSeconds
    Seconds between samples. The default is 15.
.PARAMETER Until
    Stop collecting at this time, for example '18:30'. Overrides -DurationMinutes.
.PARAMETER DurationMinutes
    Minutes to collect when -Until is not given. The default is 60.
.PARAMETER Path
    Collect: the CSV file to append to. Analyze: one or more CSV files; wildcards work.
.PARAMETER Analyze
    Read the CSV files in -Path and report the storm.
.PARAMETER SteadyFrom
    Start of the steady-state window, as a time of day, for example '10:30'.
.PARAMETER SteadyTo
    End of the steady-state window, for example '11:30'. Without -SteadyFrom and -SteadyTo,
    steady state is the median of the whole capture, which understates the ratio when you
    only captured the storm.
.PARAMETER PeakWindowMinutes
    The peak is the busiest average over this many minutes, not one sample. The default is 5.
.PARAMETER SplitAt
    Time of day that separates the sign-in peak from the sign-out peak. The default is 12:00.
.PARAMETER ReportPath
    Optional CSV with one row per sample, all hosts added up, for a chart.
.EXAMPLE
    .\Measure-LogonStorm.ps1 -ComputerName avd-0, avd-1, avd-2 -Share '*\profiles*' -Until 18:30 -Path .\storm.csv

    Samples three session hosts every 15 seconds until 18:30. Start it before the first users
    arrive.
.EXAMPLE
    .\Measure-LogonStorm.ps1 -Analyze -Path .\storm.csv -SteadyFrom 10:30 -SteadyTo 11:30 -ReportPath .\storm-totals.csv

    Reports the steady state from 10:30 to 11:30, the sign-in and sign-out peaks and the ratio.
.EXAMPLE
    .\Measure-LogonStorm.ps1 -Analyze -Path .\storm-*.csv

    Analyzes several days of captures together. Samples are aligned on the interval.
.NOTES
    Author: Kees Baggerman, blog.myvirtualvision.com
    Collect needs Windows PowerShell 5.1 or PowerShell 7 on Windows. Analyze also runs on
    PowerShell 7 on macOS or Linux.
#>
[CmdletBinding(DefaultParameterSetName = 'Collect')]
param(
    [Parameter(ParameterSetName = 'Collect')]
    [string[]] $ComputerName = @($env:COMPUTERNAME),

    [Parameter(ParameterSetName = 'Collect')]
    [pscredential] $Credential,

    [Parameter(ParameterSetName = 'Collect')]
    [string] $Share = '*',

    [Parameter(ParameterSetName = 'Collect')]
    [ValidateRange(5, 300)]
    [int] $IntervalSeconds = 15,

    [Parameter(ParameterSetName = 'Collect')]
    [datetime] $Until,

    [Parameter(ParameterSetName = 'Collect')]
    [ValidateRange(1, 1440)]
    [int] $DurationMinutes = 60,

    [Parameter(Mandatory, ParameterSetName = 'Collect')]
    [Parameter(Mandatory, ParameterSetName = 'Analyze')]
    [string[]] $Path,

    [Parameter(Mandatory, ParameterSetName = 'Analyze')]
    [switch] $Analyze,

    [Parameter(ParameterSetName = 'Analyze')]
    [timespan] $SteadyFrom,

    [Parameter(ParameterSetName = 'Analyze')]
    [timespan] $SteadyTo,

    [Parameter(ParameterSetName = 'Analyze')]
    [ValidateRange(1, 120)]
    [int] $PeakWindowMinutes = 5,

    [Parameter(ParameterSetName = 'Analyze')]
    [timespan] $SplitAt = '12:00',

    [Parameter(ParameterSetName = 'Analyze')]
    [string] $ReportPath
)
$ErrorActionPreference = 'Stop'
$invariant = [System.Globalization.CultureInfo]::InvariantCulture
$timeFormat = 'yyyy-MM-ddTHH:mm:ss'

# Microsoft's worked example for 2,000 users (Azure Files guidance for virtual desktops).
$sampleSteadyPerUser = 10
$samplePeakPerUser = 37.5

$smbClass = 'Win32_PerfRawData_Counters_SMBClientShares'
$smbProperties = @(
    'DataRequestsPersec', 'ReadRequestsPersec', 'WriteRequestsPersec', 'MetadataRequestsPersec', 'DataBytesPersec',
    'AvgsecPerDataRequest', 'AvgsecPerDataRequest_Base', 'Timestamp_PerfTime', 'Frequency_PerfTime'
)

function Write-JobLog {
    param([string] $Message, [string] $Level = 'INFO')
    Write-Host ('{0} | {1} | {2}' -f (Get-Date -Format 'HH:mm:ss'), $Level, $Message)
}

function Format-Number {
    # Numbers in the CSV always use a dot, whatever the regional settings, so Analyze reads them back.
    param([double] $Value, [int] $Decimals = 1)
    [math]::Round($Value, $Decimals).ToString($invariant)
}

function Get-Median {
    param([double[]] $Values)
    $sorted = @($Values | Sort-Object)
    $n = $sorted.Count
    if ($n -eq 0) { return $null }
    if ($n % 2 -eq 1) { return $sorted[[int][math]::Floor($n / 2)] }
    return ($sorted[$n / 2 - 1] + $sorted[$n / 2]) / 2
}

function Get-Delta {
    param($Previous, $Current, [string] $Name)
    [double] $Current.$Name - [double] $Previous.$Name
}

function Get-SmbRate {
    # Turns two raw samples of one SMB Client Shares instance into rates.
    # Request and byte counters are PERF_COUNTER_COUNTER / BULK_COUNT: delta / seconds.
    # Avg. sec/Data Request is PERF_AVERAGE_TIMER: (delta ticks / frequency) / delta base.
    param($Previous, $Current)
    $frequency = [double] $Current.Frequency_PerfTime
    if ($frequency -le 0) { return $null }
    $seconds = (Get-Delta $Previous $Current 'Timestamp_PerfTime') / $frequency
    if ($seconds -le 0) { return $null }

    $requests = Get-Delta $Previous $Current 'DataRequestsPersec'
    $reads = Get-Delta $Previous $Current 'ReadRequestsPersec'
    $writes = Get-Delta $Previous $Current 'WriteRequestsPersec'
    $bytes = Get-Delta $Previous $Current 'DataBytesPersec'
    $metadata = Get-Delta $Previous $Current 'MetadataRequestsPersec'
    $latencyBase = Get-Delta $Previous $Current 'AvgsecPerDataRequest_Base'
    # A negative delta means the counter restarted, for example after the share reconnected.
    if ($requests -lt 0 -or $reads -lt 0 -or $writes -lt 0 -or $bytes -lt 0 -or $metadata -lt 0 -or $latencyBase -lt 0) { return $null }

    $latencyMs = 0
    if ($latencyBase -gt 0) {
        $latencyMs = ((Get-Delta $Previous $Current 'AvgsecPerDataRequest') / $frequency) / $latencyBase * 1000
    }
    [pscustomobject]@{
        Iops      = $requests / $seconds
        ReadIops  = $reads / $seconds
        WriteIops = $writes / $seconds
        MetadataIops = $metadata / $seconds
        MiBps     = $bytes / $seconds / 1MB
        LatencyMs = $latencyMs
    }
}

function Get-CpuPercent {
    # PERF_100NSEC_TIMER_INV: 100 * (1 - delta idle-inverse / delta 100ns time).
    param($Previous, $Current)
    $elapsed = Get-Delta $Previous $Current 'Timestamp_Sys100NS'
    if ($elapsed -le 0) { return $null }
    $busy = 100 * (1 - (Get-Delta $Previous $Current 'PercentProcessorTime') / $elapsed)
    [math]::Max(0, [math]::Min(100, $busy))
}

function Get-RawInstance {
    param($Target, [string] $ClassName, [string] $Filter)
    $cimArgs = @{ ClassName = $ClassName }
    if ($Filter) { $cimArgs.Filter = $Filter }
    if ($Target.Session) { $cimArgs.CimSession = $Target.Session }
    @(Get-CimInstance @cimArgs)
}

function Invoke-Collect {
    $outFile = $Path[0]
    $end = (Get-Date).AddMinutes($DurationMinutes)
    if ($script:UntilGiven) {
        $end = $Until
        if ($end -le (Get-Date)) { throw "-Until $($Until.ToString('HH:mm')) is not in the future." }
    }

    $localNames = @('.', 'localhost', $env:COMPUTERNAME)
    $targets = foreach ($name in $ComputerName) {
        $session = $null
        if ($localNames -notcontains $name) {
            $sessionArgs = @{ ComputerName = $name }
            if ($Credential) { $sessionArgs.Credential = $Credential }
            $session = New-CimSession @sessionArgs
        }
        [pscustomobject]@{ Name = $name; Session = $session; Warned = $false }
    }

    try {
        # Check the counter set once, so a missing class fails here and not every 15 seconds.
        foreach ($target in $targets) {
            $first = Get-RawInstance $target $smbClass
            if ($first.Count -gt 0) {
                $missing = @($smbProperties | Where-Object { $first[0].CimInstanceProperties.Name -notcontains $_ })
                if ($missing.Count -gt 0) {
                    throw "$($target.Name): $smbClass has no $($missing -join ', '). Properties found: $($first[0].CimInstanceProperties.Name -join ', ')"
                }
            }
            $shares = @($first | Where-Object { $_.Name -ne '_Total' -and $_.Name -like $Share } | ForEach-Object Name)
            Write-JobLog "$($target.Name): $($shares.Count) share(s) match '$Share' now: $($shares -join ', ')"
            if ($shares.Count -eq 0) { Write-JobLog "$($target.Name): no match yet. A profile share shows up when the first user signs in." }
        }

        Write-JobLog "Sampling $($targets.Count) host(s) every $IntervalSeconds s until $($end.ToString('HH:mm')), appending to $outFile"
        $previous = @{}
        while ((Get-Date) -lt $end) {
            $passStart = Get-Date
            $stamp = $passStart.ToString($timeFormat, $invariant)
            $rows = New-Object System.Collections.Generic.List[object]

            foreach ($target in $targets) {
                try {
                    $smb = Get-RawInstance $target $smbClass |
                        Where-Object { $_.Name -ne '_Total' -and $_.Name -like $Share }
                    $cpuNow = Get-RawInstance $target 'Win32_PerfRawData_PerfOS_Processor' "Name='_Total'" | Select-Object -First 1
                    $sessions = ''
                    try {
                        $ts = Get-RawInstance $target 'Win32_PerfRawData_LocalSessionManager_TerminalServices' | Select-Object -First 1
                        if ($ts) { $sessions = [string] $ts.ActiveSessions }
                    } catch {
                        $sessions = ''
                    }

                    $cpuKey = "$($target.Name)|cpu"
                    $cpu = ''
                    if ($previous.ContainsKey($cpuKey)) {
                        $cpuValue = Get-CpuPercent $previous[$cpuKey] $cpuNow
                        if ($null -ne $cpuValue) { $cpu = Format-Number $cpuValue }
                    }
                    $previous[$cpuKey] = $cpuNow

                    foreach ($instance in $smb) {
                        $key = "$($target.Name)|$($instance.Name)"
                        if ($previous.ContainsKey($key)) {
                            $rate = Get-SmbRate $previous[$key] $instance
                            if ($rate) {
                                $rows.Add([pscustomobject]@{
                                    Time      = $stamp
                                    Computer  = $target.Name
                                    Share     = $instance.Name
                                    Iops      = Format-Number $rate.Iops
                                    ReadIops  = Format-Number $rate.ReadIops
                                    WriteIops = Format-Number $rate.WriteIops
                                    MetadataIops = Format-Number $rate.MetadataIops
                                    MiBps     = Format-Number $rate.MiBps 2
                                    LatencyMs = Format-Number $rate.LatencyMs 2
                                    CpuPct    = $cpu
                                    Sessions  = $sessions
                                })
                            }
                        }
                        $previous[$key] = $instance
                    }
                    $target.Warned = $false
                } catch {
                    if (-not $target.Warned) {
                        Write-JobLog "$($target.Name): $($_.Exception.Message). Skipping it until it answers again." 'WARN'
                        $target.Warned = $true
                    }
                    # Start a fresh baseline for this host once it answers again.
                    foreach ($k in @($previous.Keys | Where-Object { $_ -like "$($target.Name)|*" })) { $previous.Remove($k) }
                }
            }

            if ($rows.Count -gt 0) {
                $rows | Export-Csv -LiteralPath $outFile -NoTypeInformation -Encoding UTF8 -Append
                $iops = ($rows | ForEach-Object { [double] $_.Iops } | Measure-Object -Sum).Sum
                $mib = ($rows | ForEach-Object { [double] $_.MiBps } | Measure-Object -Sum).Sum
                Write-JobLog ('{0} row(s): {1:N0} IOPS, {2:N1} MiB/s' -f $rows.Count, $iops, $mib)
            }

            $wait = $IntervalSeconds - ((Get-Date) - $passStart).TotalSeconds
            if ($wait -gt 0) { Start-Sleep -Milliseconds ([int]($wait * 1000)) }
        }
        Write-JobLog "Done. Analyze with: .\Measure-LogonStorm.ps1 -Analyze -Path $outFile -SteadyFrom 10:30 -SteadyTo 11:30"
    } finally {
        foreach ($target in $targets) { if ($target.Session) { Remove-CimSession $target.Session } }
    }
}

function Get-WindowPeak {
    # The busiest run of $Size consecutive samples, by average IOPS.
    param([object[]] $Buckets, [int] $Size)
    if ($Buckets.Count -lt $Size) { return $null }
    $best = $null
    $bestIops = -1
    for ($i = 0; $i -le $Buckets.Count - $Size; $i++) {
        $window = $Buckets[$i..($i + $Size - 1)]
        $iops = ($window | Measure-Object -Property Iops -Average).Average
        if ($iops -gt $bestIops) {
            $bestIops = $iops
            $best = $window
        }
    }
    Get-WindowSummary $best
}

function Get-WindowSummary {
    param([object[]] $Window)
    $iopsSum = ($Window | Measure-Object -Property Iops -Sum).Sum
    $mib = ($Window | Measure-Object -Property MiBps -Average).Average
    $latency = 0
    if ($iopsSum -gt 0) {
        $latency = (($Window | ForEach-Object { $_.LatencyMs * $_.Iops }) | Measure-Object -Sum).Sum / $iopsSum
    }
    $iops = $iopsSum / $Window.Count
    $ioKiB = 0
    if ($iops -gt 0) { $ioKiB = $mib * 1024 / $iops }
    [pscustomobject]@{
        From      = $Window[0].Time
        To        = $Window[-1].Time
        Iops      = $iops
        MetadataIops = ($Window | Measure-Object -Property MetadataIops -Average).Average
        MiBps     = $mib
        IoKiB     = $ioKiB
        LatencyMs = $latency
        ReadPct   = if ($iopsSum -gt 0) { 100 * ($Window | Measure-Object -Property ReadIops -Sum).Sum / $iopsSum } else { 0 }
    }
}

function Invoke-Analyze {
    $files = @(foreach ($p in $Path) { Resolve-Path -Path $p | ForEach-Object ProviderPath })
    if ($files.Count -eq 0) { throw "No files match $($Path -join ', ')." }
    $raw = @(foreach ($f in $files) { Import-Csv -LiteralPath $f })
    if ($raw.Count -eq 0) { throw 'The CSV files have no rows.' }
    foreach ($column in 'Time', 'Computer', 'Share', 'Iops', 'MiBps', 'LatencyMs') {
        if ($raw[0].PSObject.Properties.Name -notcontains $column) { throw "Column $column is missing. Was this file written by Measure-LogonStorm.ps1?" }
    }

    $rows = foreach ($r in $raw) {
        [pscustomobject]@{
            Time      = [datetime]::ParseExact($r.Time, $timeFormat, $invariant)
            Computer  = $r.Computer
            Key       = "$($r.Computer)|$($r.Share)"
            Iops      = [double] $r.Iops
            ReadIops  = [double] $r.ReadIops
            MetadataIops = if ($r.PSObject.Properties.Name -contains 'MetadataIops' -and $r.MetadataIops -ne '') { [double] $r.MetadataIops } else { 0 }
            MiBps     = [double] $r.MiBps
            LatencyMs = [double] $r.LatencyMs
            CpuPct    = if ($r.CpuPct -ne '') { [double] $r.CpuPct } else { $null }
            Sessions  = if ($r.Sessions -ne '') { [double] $r.Sessions } else { $null }
        }
    }

    # Sample interval: the median gap between samples of the same host and share.
    $gaps = foreach ($group in ($rows | Group-Object Key)) {
        $times = @($group.Group | Sort-Object Time | ForEach-Object Time)
        for ($i = 1; $i -lt $times.Count; $i++) { ($times[$i] - $times[$i - 1]).TotalSeconds }
    }
    $interval = Get-Median @($gaps)
    if (-not $interval -or $interval -lt 1) { $interval = 15 }
    $interval = [math]::Round($interval)

    # Align samples on the interval and add up all hosts and shares per sample.
    $buckets = foreach ($group in ($rows | Group-Object { [long][math]::Floor($_.Time.Ticks / 1e7 / $interval) })) {
        $perKey = foreach ($k in ($group.Group | Group-Object Key)) {
            $iops = ($k.Group | Measure-Object -Property Iops -Average).Average
            $lat = 0
            $iopsSum = ($k.Group | Measure-Object -Property Iops -Sum).Sum
            if ($iopsSum -gt 0) { $lat = (($k.Group | ForEach-Object { $_.LatencyMs * $_.Iops }) | Measure-Object -Sum).Sum / $iopsSum }
            [pscustomobject]@{
                Iops      = $iops
                ReadIops  = ($k.Group | Measure-Object -Property ReadIops -Average).Average
                MetadataIops = ($k.Group | Measure-Object -Property MetadataIops -Average).Average
                MiBps     = ($k.Group | Measure-Object -Property MiBps -Average).Average
                LatencyMs = $lat
            }
        }
        $perHost = foreach ($h in ($group.Group | Group-Object Computer)) {
            $cpu = @($h.Group | Where-Object { $null -ne $_.CpuPct } | ForEach-Object CpuPct)
            $ses = @($h.Group | Where-Object { $null -ne $_.Sessions } | ForEach-Object Sessions)
            [pscustomobject]@{
                Cpu      = if ($cpu.Count) { ($cpu | Measure-Object -Average).Average } else { $null }
                Sessions = if ($ses.Count) { ($ses | Measure-Object -Average).Average } else { $null }
            }
        }
        $total = ($perKey | Measure-Object -Property Iops -Sum).Sum
        $latency = 0
        if ($total -gt 0) { $latency = (($perKey | ForEach-Object { $_.LatencyMs * $_.Iops }) | Measure-Object -Sum).Sum / $total }
        $cpuValues = @($perHost | Where-Object { $null -ne $_.Cpu } | ForEach-Object Cpu)
        $sesValues = @($perHost | Where-Object { $null -ne $_.Sessions } | ForEach-Object Sessions)
        [pscustomobject]@{
            Time      = New-Object datetime ([long] $group.Name * [long] $interval * 10000000L)
            Hosts     = @($perHost).Count
            Iops      = $total
            ReadIops  = ($perKey | Measure-Object -Property ReadIops -Sum).Sum
            MetadataIops = ($perKey | Measure-Object -Property MetadataIops -Sum).Sum
            MiBps     = ($perKey | Measure-Object -Property MiBps -Sum).Sum
            LatencyMs = $latency
            CpuPct    = if ($cpuValues.Count) { ($cpuValues | Measure-Object -Average).Average } else { $null }
            Sessions  = if ($sesValues.Count) { ($sesValues | Measure-Object -Sum).Sum } else { $null }
        }
    }
    $buckets = @($buckets | Sort-Object Time)

    $first = $buckets[0].Time
    $last = $buckets[-1].Time
    $hostCount = @($rows | Select-Object -ExpandProperty Computer -Unique).Count
    $shareCount = @($rows | ForEach-Object { ($_.Key -split '\|', 2)[1] } | Select-Object -Unique).Count
    Write-JobLog ("Capture: {0:yyyy-MM-dd HH:mm} to {1:yyyy-MM-dd HH:mm}, {2} host(s), {3} share(s), {4} s samples, {5} samples" -f $first, $last, $hostCount, $shareCount, $interval, $buckets.Count)

    # Steady state.
    $steadyNote = ''
    if ($script:SteadyGiven) {
        $from = $SteadyFrom
        $to = if ($script:SteadyToGiven) { $SteadyTo } else { [timespan]'23:59:59' }
        $steadyBuckets = @($buckets | Where-Object { $_.Time.TimeOfDay -ge $from -and $_.Time.TimeOfDay -le $to })
        $steadyNote = 'median, {0:hh\:mm} to {1:hh\:mm}' -f $from, $to
        if ($steadyBuckets.Count -eq 0) { throw "No samples between $($from.ToString('hh\:mm')) and $($to.ToString('hh\:mm'))." }
    } else {
        $steadyBuckets = $buckets
        $steadyNote = 'median of the whole capture'
        if (($last - $first).TotalHours -lt 4) {
            Write-JobLog 'The capture is shorter than 4 hours and no -SteadyFrom/-SteadyTo was given. If it is mostly storm, the ratio comes out too low.' 'WARN'
        }
    }
    $steadyIops = Get-Median @($steadyBuckets | ForEach-Object Iops)
    $steadySummary = Get-WindowSummary $steadyBuckets
    $steadySessions = Get-Median @($steadyBuckets | Where-Object { $null -ne $_.Sessions } | ForEach-Object Sessions)

    # Peaks, before and after -SplitAt.
    $size = [math]::Max(1, [int][math]::Round($PeakWindowMinutes * 60 / $interval))
    $signIn = Get-WindowPeak @($buckets | Where-Object { $_.Time.TimeOfDay -lt $SplitAt }) $size
    $signOut = Get-WindowPeak @($buckets | Where-Object { $_.Time.TimeOfDay -ge $SplitAt }) $size
    $maxSessions = ($buckets | Where-Object { $null -ne $_.Sessions } | Measure-Object -Property Sessions -Maximum).Maximum
    $maxSample = $buckets | Sort-Object Iops -Descending | Select-Object -First 1

    Write-JobLog ('Steady state: {0:N0} IOPS ({1}), {2:N1} ms' -f $steadyIops, $steadyNote, $steadySummary.LatencyMs)
    $results = New-Object System.Collections.Generic.List[object]
    foreach ($peak in @(
            @{ Name = 'Sign-in peak'; Value = $signIn },
            @{ Name = 'Sign-out peak'; Value = $signOut })) {
        $p = $peak.Value
        if (-not $p) {
            Write-JobLog "$($peak.Name): not enough samples on that side of $($SplitAt.ToString('hh\:mm'))."
            continue
        }
        $ratio = if ($steadyIops -gt 0) { $p.Iops / $steadyIops } else { $null }
        Write-JobLog ('{0}: {1:N0} IOPS ({2} min average from {3:HH:mm}), {4:N1} ms, {5:N0}% reads' -f $peak.Name, $p.Iops, $PeakWindowMinutes, $p.From, $p.LatencyMs, $p.ReadPct)
        if ($null -ne $ratio) {
            Write-JobLog ('  Peak-to-steady ratio: {0:N2}x (Microsoft sample: {1:N2}x)' -f $ratio, ($samplePeakPerUser / $sampleSteadyPerUser))
        }
        Write-JobLog ('  At the peak: {0:N1} MiB/s at {1:N0} KiB average I/O, plus {2:N0} metadata requests/s' -f $p.MiBps, $p.IoKiB, $p.MetadataIops)
        $results.Add([pscustomobject]@{
            Window          = $peak.Name
            From            = $p.From
            To              = $p.To
            Iops            = [math]::Round($p.Iops)
            SteadyIops      = [math]::Round($steadyIops)
            Ratio           = if ($null -ne $ratio) { [math]::Round($ratio, 2) } else { $null }
            MiBps           = [math]::Round($p.MiBps, 1)
            MetadataIops    = [math]::Round($p.MetadataIops)
            IoKiB           = [math]::Round($p.IoKiB, 1)
            LatencyMs       = [math]::Round($p.LatencyMs, 2)
            SteadyLatencyMs = [math]::Round($steadySummary.LatencyMs, 2)
            ReadPct         = [math]::Round($p.ReadPct)
            PeakIopsPerUser = if ($maxSessions) { [math]::Round($p.Iops / $maxSessions, 1) } else { $null }
            SteadyIopsPerUser = if ($steadySessions) { [math]::Round($steadyIops / $steadySessions, 1) } else { $null }
            MaxSessions     = $maxSessions
        })
    }
    Write-JobLog ('Busiest single sample: {0:N0} IOPS at {1:HH:mm:ss}' -f $maxSample.Iops, $maxSample.Time)
    if ($maxSessions) {
        $steadyPer = if ($steadySessions) { '{0:N1}' -f ($steadyIops / $steadySessions) } else { 'n/a' }
        $peakPer = if ($signIn) { '{0:N1}' -f ($signIn.Iops / $maxSessions) } else { 'n/a' }
        Write-JobLog ('Per session: {0} IOPS in steady state, {1} at the sign-in peak ({2:N0} sessions at most). Microsoft sample: {3} and {4}.' -f $steadyPer, $peakPer, $maxSessions, $sampleSteadyPerUser, $samplePeakPerUser)
    } else {
        Write-JobLog 'No session counts in the capture, so no per-user numbers.'
    }

    if ($ReportPath) {
        $buckets | ForEach-Object {
            [pscustomobject]@{
                Time      = $_.Time.ToString($timeFormat, $invariant)
                Hosts     = $_.Hosts
                Iops      = Format-Number $_.Iops
                ReadIops  = Format-Number $_.ReadIops
                MetadataIops = Format-Number $_.MetadataIops
                MiBps     = Format-Number $_.MiBps 2
                LatencyMs = Format-Number $_.LatencyMs 2
                CpuPct    = if ($null -ne $_.CpuPct) { Format-Number $_.CpuPct } else { '' }
                Sessions  = if ($null -ne $_.Sessions) { Format-Number $_.Sessions 0 } else { '' }
            }
        } | Export-Csv -LiteralPath $ReportPath -NoTypeInformation -Encoding UTF8
        Write-JobLog "Wrote $ReportPath"
    }
    $results
}

$script:UntilGiven = $PSBoundParameters.ContainsKey('Until')
$script:SteadyGiven = $PSBoundParameters.ContainsKey('SteadyFrom') -or $PSBoundParameters.ContainsKey('SteadyTo')
$script:SteadyToGiven = $PSBoundParameters.ContainsKey('SteadyTo')
if ($Analyze) { Invoke-Analyze } else { Invoke-Collect }
