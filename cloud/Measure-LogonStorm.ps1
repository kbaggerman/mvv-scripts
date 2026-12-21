#Requires -Version 5.1
<#
.SYNOPSIS
    Measures the logon storm on your session hosts and profile share, and
    reports your own peak-to-steady ratio.

.DESCRIPTION
    Collect mode samples three performance counters on one or more session
    hosts and appends them to a CSV:
      - \Processor(_Total)\% Processor Time
      - \SMB Client Shares(*)\Data Requests/sec      (IOPS against each share)
      - \SMB Client Shares(*)\Avg. sec/Data Request  (latency per request)
    Run it across a busy sign-in window and a quiet window, or leave it
    running for a whole morning.

    Analyze mode reads the CSV and compares a peak window with a steady
    window. Peak is the 95th percentile of the peak window. Steady is the
    median of the steady window. Share IOPS are summed across all sampled
    hosts per sample, so the result is what the share saw, not one host.
    Latency is weighted by IOPS, so idle samples do not pull it down.

.PARAMETER ComputerName
    Session hosts to sample. Defaults to this host. Sample every host in the
    pool, or the share IOPS will be too low.

.PARAMETER Share
    Wildcard for the profile share, for example '*profiles*'. SMB instance
    names look like \storageaccount.file.core.windows.net\profiles (one leading backslash).

.PARAMETER Minutes
    How long to collect. Default 75, for example 08:15 to 09:30.

.PARAMETER IntervalSeconds
    Time between samples. Default 15.

.PARAMETER Path
    CSV to write (Collect) or read (Analyze). Collect appends, so you can run
    it twice a day into the same file.

.PARAMETER Analyze
    Switch to analysis.

.PARAMETER PeakStart
    Start of the peak window, as a time of day (08:30) or a date and time
    (2027-01-11T08:30). Use a time of day to pool several mornings.

.PARAMETER PeakEnd
    End of the peak window.

.PARAMETER SteadyStart
    Start of the steady window.

.PARAMETER SteadyEnd
    End of the steady window.

.EXAMPLE
    .\Measure-LogonStorm.ps1 -ComputerName avd-0,avd-1,avd-2 -Share '*profiles*' -Minutes 75 -Path .\storm.csv
    Samples three hosts every 15 seconds for 75 minutes.

.EXAMPLE
    .\Measure-LogonStorm.ps1 -Analyze -Path .\storm.csv -Share '*profiles*' -PeakStart 08:30 -PeakEnd 09:00 -SteadyStart 10:30 -SteadyEnd 11:00
    Reports CPU, share IOPS and share latency for both windows, with the ratio.

.NOTES
    Author : Kees Baggerman (@kbaggerman), My Virtual Vision
    Version: 1.0
    Collect mode needs Windows (Get-Counter) and English counter names.
    Analyze mode also runs on PowerShell 7 for Linux and macOS.
#>
[CmdletBinding(DefaultParameterSetName = 'Collect')]
param(
    [Parameter(ParameterSetName = 'Collect')]
    [string[]]$ComputerName = $env:COMPUTERNAME,

    [string]$Share = '*',

    [Parameter(ParameterSetName = 'Collect')]
    [ValidateRange(1, 1440)]
    [int]$Minutes = 75,

    [Parameter(ParameterSetName = 'Collect')]
    [ValidateRange(1, 300)]
    [int]$IntervalSeconds = 15,

    [Parameter(Mandatory = $true)]
    [string]$Path,

    [Parameter(ParameterSetName = 'Analyze', Mandatory = $true)]
    [switch]$Analyze,

    [Parameter(ParameterSetName = 'Analyze', Mandatory = $true)]
    [string]$PeakStart,

    [Parameter(ParameterSetName = 'Analyze', Mandatory = $true)]
    [string]$PeakEnd,

    [Parameter(ParameterSetName = 'Analyze', Mandatory = $true)]
    [string]$SteadyStart,

    [Parameter(ParameterSetName = 'Analyze', Mandatory = $true)]
    [string]$SteadyEnd
)

$Invariant = [System.Globalization.CultureInfo]::InvariantCulture

function ConvertTo-Row {
    param($Sample, [datetime]$Time)
    # Path looks like \\host\smb client shares(\server\share)\data requests/sec
    if ($Sample.Path -notmatch '^\\\\([^\\]+)\\') { return }
    $computer = $Matches[1]
    $counter  = ($Sample.Path -split '\\')[-1]
    $metric = switch ($counter) {
        '% processor time'      { 'Cpu' }
        'data requests/sec'     { 'Iops' }
        'avg. sec/data request' { 'Latency' }
        default                 { $null }
    }
    if (-not $metric) { return }
    $instance = [string]$Sample.InstanceName
    if ($metric -ne 'Cpu' -and ($instance -eq '_total' -or $instance -notlike $Share)) { return }
    [pscustomobject]@{
        Time     = $Time.ToString('s', $Invariant)
        Computer = $computer
        Metric   = $metric
        Instance = $instance
        Value    = [math]::Round([double]$Sample.CookedValue, 6).ToString($Invariant)
    }
}

function Invoke-Collect {
    if ($PSVersionTable.PSEdition -eq 'Core' -and -not $IsWindows) {
        throw 'Collect mode needs Windows (Get-Counter). Use -Analyze on other platforms.'
    }
    $counters = @(
        '\Processor(_Total)\% Processor Time',
        '\SMB Client Shares(*)\Data Requests/sec',
        '\SMB Client Shares(*)\Avg. sec/Data Request'
    )
    $end = (Get-Date).AddMinutes($Minutes)
    $written = 0
    Write-Verbose ("Sampling {0} every {1} s until {2:HH:mm}" -f ($ComputerName -join ', '), $IntervalSeconds, $end)

    while ((Get-Date) -lt $end) {
        $tick = Get-Date
        $set = Get-Counter -ComputerName $ComputerName -Counter $counters -ErrorAction SilentlyContinue -ErrorVariable counterErrors
        if ($counterErrors) { Write-Warning $counterErrors[0].Exception.Message }
        if ($set) {
            $rows = @(foreach ($s in $set.CounterSamples) { ConvertTo-Row -Sample $s -Time $set.Timestamp })
            if ($rows.Count -gt 0) {
                $rows | Export-Csv -Path $Path -Append -NoTypeInformation -Encoding UTF8
                $written++
            }
        }
        $wait = $IntervalSeconds - ((Get-Date) - $tick).TotalSeconds
        if ($wait -gt 0) { Start-Sleep -Milliseconds ([int]($wait * 1000)) }
    }
    Write-Verbose "$written samples written to $Path"
}

function Get-Percentile {
    param([double[]]$Values, [double]$Percent)
    if ($null -eq $Values -or $Values.Count -eq 0) { return $null }
    $sorted = @($Values | Sort-Object)
    $rank = ($Percent / 100) * ($sorted.Count - 1)
    $lo = [int][math]::Floor($rank)
    $hi = [int][math]::Ceiling($rank)
    if ($lo -eq $hi) { return $sorted[$lo] }
    return $sorted[$lo] + ($rank - $lo) * ($sorted[$hi] - $sorted[$lo])
}

function ConvertTo-Window {
    param([string]$From, [string]$To)
    $timeOnly = '^\d{1,2}:\d{2}(:\d{2})?$'
    if ($From -match $timeOnly -and $To -match $timeOnly) {
        return [pscustomobject]@{ TimeOnly = $true; From = [timespan]::Parse($From); To = [timespan]::Parse($To) }
    }
    [pscustomobject]@{
        TimeOnly = $false
        From     = [datetime]::Parse($From, $Invariant)
        To       = [datetime]::Parse($To, $Invariant)
    }
}

function Test-InWindow {
    param([datetime]$Time, $Window)
    if ($Window.TimeOnly) {
        $t = $Time.TimeOfDay
        return ($t -ge $Window.From -and $t -lt $Window.To)
    }
    return ($Time -ge $Window.From -and $Time -lt $Window.To)
}

function Invoke-Analyze {
    $rows = @(Import-Csv -Path $Path)
    if ($rows.Count -eq 0) { throw "No samples in $Path" }
    $peakWindow   = ConvertTo-Window -From $PeakStart -To $PeakEnd
    $steadyWindow = ConvertTo-Window -From $SteadyStart -To $SteadyEnd

    # One point per sample time: average host CPU, summed share IOPS,
    # IOPS-weighted share latency.
    $series = foreach ($t in ($rows | Group-Object -Property Time)) {
        $time = [datetime]::ParseExact($t.Name, 's', $Invariant)
        $cpu = @($t.Group | Where-Object { $_.Metric -eq 'Cpu' } | ForEach-Object { [double]$_.Value })
        $storage = @($t.Group | Where-Object { $_.Metric -ne 'Cpu' -and $_.Instance -like $Share })
        $iops = 0.0
        $weighted = 0.0
        foreach ($g in ($storage | Group-Object -Property Computer, Instance)) {
            $i = $g.Group | Where-Object { $_.Metric -eq 'Iops' } | Select-Object -First 1
            $l = $g.Group | Where-Object { $_.Metric -eq 'Latency' } | Select-Object -First 1
            if ($i) {
                $iops += [double]$i.Value
                if ($l) { $weighted += [double]$i.Value * [double]$l.Value }
            }
        }
        [pscustomobject]@{
            Time      = $time
            Cpu       = if ($cpu.Count -gt 0) { ($cpu | Measure-Object -Average).Average } else { $null }
            Iops      = $iops
            LatencyMs = if ($iops -gt 0) { 1000 * $weighted / $iops } else { $null }
        }
    }

    $peak   = @($series | Where-Object { Test-InWindow -Time $_.Time -Window $peakWindow })
    $steady = @($series | Where-Object { Test-InWindow -Time $_.Time -Window $steadyWindow })
    if ($peak.Count -eq 0 -or $steady.Count -eq 0) {
        throw 'No samples in the peak or the steady window. Check the times against the CSV.'
    }

    $labels = @{ Cpu = 'Host CPU %'; Iops = 'Share IOPS, all hosts'; LatencyMs = 'Share latency, ms' }
    foreach ($m in 'Cpu', 'Iops', 'LatencyMs') {
        $p = Get-Percentile -Values @($peak   | ForEach-Object { $_.$m } | Where-Object { $null -ne $_ }) -Percent 95
        $s = Get-Percentile -Values @($steady | ForEach-Object { $_.$m } | Where-Object { $null -ne $_ }) -Percent 50
        [pscustomobject]@{
            Metric        = $labels[$m]
            Steady        = if ($null -ne $s) { [math]::Round($s, 1) } else { $null }
            Peak          = if ($null -ne $p) { [math]::Round($p, 1) } else { $null }
            Ratio         = if ($s -gt 0 -and $null -ne $p) { [math]::Round($p / $s, 2) } else { $null }
            PeakSamples   = $peak.Count
            SteadySamples = $steady.Count
        }
    }
}

if ($PSCmdlet.ParameterSetName -eq 'Analyze') { Invoke-Analyze } else { Invoke-Collect }
