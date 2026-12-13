#Requires -Version 5.1
<#
.SYNOPSIS
    Runs a short, repeatable CPU benchmark inside a Windows session, so CPU
    draws from Get-SessionSilicon.ps1 can be compared on performance as well
    as on name. Companion to "Read Your Ticket" on blog.myvirtualvision.com.

.DESCRIPTION
    Collect mode (default) runs three single-thread tests and, when 7-Zip is
    available, two 7-Zip benchmark runs:
      - Deflate: compresses a fixed 32 MB buffer with .NET DeflateStream
        (Optimal level) and reports MB/s. An integer, branch-heavy workload.
      - Sort: sorts a fixed array of 4 million 32-bit integers with
        Array.Sort and reports million elements per second. Mostly
        memory and branch prediction.
      - 7-Zip single thread (7z b -mmt1) and all threads (7z b): the "Tot:"
        rating in MIPS, only when 7z.exe is found.

    The test data is generated from a fixed seed, so every host works on the
    same bytes. Each .NET test runs once to warm up and then -Runs times; the
    median is reported. Every run's time is kept in the JSON.

    It records the CPU name, clocks, host and SMBIOS UUID the same way
    Get-SessionSilicon.ps1 does (including -AnonymizeHost hashing), so the two
    scripts' results can be joined on Host and InstanceId.

    This is a benchmark: it keeps one core busy for one to three minutes.
    Do not run it on session hosts while users are working on them.

    Summarize mode reads a folder of results and reports, per VM size and CPU,
    the number of hosts and the median of each score, plus how each CPU
    compares to the fastest CPU in the same VM size.

    The script does not download anything. For the 7-Zip tests, install 7-Zip
    or pass the path to 7z.exe with -SevenZipPath.

.PARAMETER OutputPath
    Folder for the JSON result. Defaults to the current directory.

.PARAMETER Runs
    Measured runs per .NET test, after one warm-up run. Default 5.

.PARAMETER SevenZipPath
    Path to 7z.exe. Defaults to 7-Zip's install folder; the 7-Zip tests are
    skipped if it is not found.

.PARAMETER NoMetadata
    Skip the cloud metadata lookups.

.PARAMETER AnonymizeHost
    Replace the host name and SMBIOS UUID with short SHA-256 hashes, the same
    way Get-SessionSilicon.ps1 does.

.PARAMETER Stdout
    Write the full result to standard output as one line of compressed JSON.

.PARAMETER Summarize
    Switch to summary mode: read every *.json benchmark result in -Path.

.PARAMETER Path
    Folder of JSON results to summarize.

.PARAMETER CsvPath
    Optional: also write the summary to this CSV file.

.EXAMPLE
    .\Measure-SessionSilicon.ps1 -OutputPath C:\Temp\bench -AnonymizeHost
    Benchmark this host and write one JSON file.

.EXAMPLE
    .\Measure-SessionSilicon.ps1 -Summarize -Path C:\Temp\bench -CsvPath .\bench.csv
    Compare every CPU per VM size.

.NOTES
    Author : Kees Baggerman (@kbaggerman), My Virtual Vision
    Version: 0.1.0
    Written for Windows PowerShell 5.1 and PowerShell 7. Summarize mode also
    runs on PowerShell 7 for Linux/macOS. Scores from different PowerShell
    editions are not compared: Summarize groups by edition too.
#>
[CmdletBinding(DefaultParameterSetName = 'Collect')]
param(
    [Parameter(ParameterSetName = 'Collect')]
    [string]$OutputPath = (Get-Location).Path,

    [Parameter(ParameterSetName = 'Collect')]
    [ValidateRange(1, 25)]
    [int]$Runs = 5,

    [Parameter(ParameterSetName = 'Collect')]
    [string]$SevenZipPath,

    [Parameter(ParameterSetName = 'Collect')]
    [switch]$NoMetadata,

    [Parameter(ParameterSetName = 'Collect')]
    [switch]$AnonymizeHost,

    [Parameter(ParameterSetName = 'Collect')]
    [switch]$Stdout,

    [Parameter(ParameterSetName = 'Summarize', Mandatory = $true)]
    [switch]$Summarize,

    [Parameter(ParameterSetName = 'Summarize', Mandatory = $true)]
    [string]$Path,

    [Parameter(ParameterSetName = 'Summarize')]
    [string]$CsvPath
)

$ScriptVersion = '0.1.0'
$MetadataTimeoutSec = 2
$Seed = 20261212
$DeflateBytes = 32MB
$SortCount = 4000000

function Get-ShortHash {
    # Same hash as Get-SessionSilicon.ps1, so anonymised results still join.
    param([string]$Text)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text))
        return (($bytes[0..5] | ForEach-Object { $_.ToString('x2') }) -join '')
    }
    finally { $sha.Dispose() }
}

function Get-Median {
    param([double[]]$Values)
    $s = @($Values | Sort-Object)
    if ($s.Count -eq 0) { return $null }
    $mid = [math]::Floor($s.Count / 2)
    if ($s.Count % 2) { return [double]$s[$mid] }
    return ([double]$s[$mid - 1] + [double]$s[$mid]) / 2
}

function Invoke-Metadata {
    param([string]$Uri, [hashtable]$Headers, [string]$Method = 'Get')
    $a = @{ Uri = $Uri; Headers = $Headers; Method = $Method; TimeoutSec = $MetadataTimeoutSec; ErrorAction = 'Stop' }
    if ($PSVersionTable.PSVersion.Major -ge 6) { $a['NoProxy'] = $true } else { $a['UseBasicParsing'] = $true }
    Invoke-RestMethod @a
}

function Get-CloudMetadata {
    try {
        $az = Invoke-Metadata -Uri 'http://169.254.169.254/metadata/instance/compute?api-version=2021-02-01' -Headers @{ Metadata = 'true' }
        if ($az.vmSize) { return [ordered]@{ Cloud = 'Azure'; VmSize = $az.vmSize; Region = $az.location } }
    }
    catch { Write-Verbose "Azure metadata: $_" }
    try {
        $token = Invoke-Metadata -Method Put -Uri 'http://169.254.169.254/latest/api/token' -Headers @{ 'X-aws-ec2-metadata-token-ttl-seconds' = '60' }
        $h = @{ 'X-aws-ec2-metadata-token' = [string]$token }
        $type = Invoke-Metadata -Uri 'http://169.254.169.254/latest/meta-data/instance-type' -Headers $h
        if ($type) { return [ordered]@{ Cloud = 'AWS'; VmSize = [string]$type; Region = $null } }
    }
    catch { Write-Verbose "AWS metadata: $_" }
    try {
        $g = @{ 'Metadata-Flavor' = 'Google' }
        $mt = Invoke-Metadata -Uri 'http://metadata.google.internal/computeMetadata/v1/instance/machine-type' -Headers $g
        if ($mt) { return [ordered]@{ Cloud = 'GCP'; VmSize = ([string]$mt -split '/')[-1]; Region = $null } }
    }
    catch { Write-Verbose "GCP metadata: $_" }
    return [ordered]@{ Cloud = 'Unknown'; VmSize = $null; Region = $null }
}

function New-TestData {
    # Fixed seed: every host compresses and sorts the same bytes.
    # Deflate input: one quarter random bytes, three quarters repeats of one
    # 4 KB random block, so it compresses but not trivially.
    $rng = New-Object System.Random($Seed)
    $buf = New-Object byte[] $DeflateBytes
    $quarter = [int]($DeflateBytes / 4)
    $rand = New-Object byte[] $quarter
    $rng.NextBytes($rand)
    [Buffer]::BlockCopy($rand, 0, $buf, 0, $quarter)
    $block = New-Object byte[] 4096
    $rng.NextBytes($block)
    for ($o = $quarter; $o -lt $DeflateBytes; $o += 4096) {
        [Buffer]::BlockCopy($block, 0, $buf, $o, [math]::Min(4096, $DeflateBytes - $o))
    }

    $raw = New-Object byte[] ($SortCount * 4)
    $rng.NextBytes($raw)
    $ints = New-Object int[] $SortCount
    [Buffer]::BlockCopy($raw, 0, $ints, 0, $raw.Length)

    [pscustomobject]@{ Deflate = $buf; Sort = $ints }
}

function Measure-Deflate {
    param([byte[]]$Data)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $ms = New-Object System.IO.MemoryStream
    $ds = New-Object System.IO.Compression.DeflateStream($ms, [System.IO.Compression.CompressionLevel]::Optimal, $true)
    $ds.Write($Data, 0, $Data.Length)
    $ds.Dispose()
    $sw.Stop()
    $ms.Dispose()
    return $sw.Elapsed.TotalSeconds
}

function Measure-Sort {
    param([int[]]$Data)
    $copy = New-Object int[] $Data.Length
    [Array]::Copy($Data, $copy, $Data.Length)
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    [Array]::Sort($copy)
    $sw.Stop()
    return $sw.Elapsed.TotalSeconds
}

function Invoke-Timed {
    param([scriptblock]$Test, [int]$Count)
    [void](& $Test)                      # warm-up, not counted
    $t = @()
    for ($i = 0; $i -lt $Count; $i++) { $t += [math]::Round((& $Test), 4) }
    return , $t
}

function Find-SevenZip {
    if ($SevenZipPath) {
        if (Test-Path -LiteralPath $SevenZipPath) { return (Resolve-Path -LiteralPath $SevenZipPath).Path }
        Write-Warning "7z.exe not found at $SevenZipPath; skipping the 7-Zip tests."
        return $null
    }
    foreach ($base in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
        if (-not $base) { continue }
        $p = Join-Path $base '7-Zip\7z.exe'
        if (Test-Path -LiteralPath $p) { return $p }
    }
    return $null
}

function Invoke-SevenZipBench {
    # "7z b" prints a "Tot:" line; its last number is the overall rating in MIPS.
    param([string]$Exe, [string[]]$Arguments)
    $out = & $Exe @Arguments 2>&1 | Out-String
    $tot = ($out -split "`r?`n") | Where-Object { $_ -match '^\s*Tot:' } | Select-Object -Last 1
    if (-not $tot) { return $null }
    $nums = @([regex]::Matches($tot, '\d+') | ForEach-Object { [int]$_.Value })
    if ($nums.Count -eq 0) { return $null }
    return $nums[-1]
}

function Invoke-Collect {
    if ($PSVersionTable.PSEdition -eq 'Core' -and -not $IsWindows) {
        throw 'Collect mode needs Windows. Use -Summarize on other platforms.'
    }

    $hostName = $env:COMPUTERNAME
    $instanceId = [string](Get-CimInstance -ClassName Win32_ComputerSystemProduct -ErrorAction SilentlyContinue).UUID
    if ($AnonymizeHost) {
        $hostName = 'h-' + (Get-ShortHash -Text $hostName)
        if ($instanceId) { $instanceId = 'i-' + (Get-ShortHash -Text $instanceId) }
    }
    $meta = if ($NoMetadata) { [ordered]@{ Cloud = 'Skipped'; VmSize = $null; Region = $null } } else { Get-CloudMetadata }

    $cpu = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction Stop)
    $os  = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction SilentlyContinue
    $logical = ($cpu | Measure-Object -Property NumberOfLogicalProcessors -Sum).Sum

    Write-Verbose 'Generating test data'
    $data = New-TestData

    Write-Verbose 'Deflate test'
    $deflateTimes = Invoke-Timed -Count $Runs -Test { Measure-Deflate -Data $data.Deflate }
    Write-Verbose 'Sort test'
    $sortTimes = Invoke-Timed -Count $Runs -Test { Measure-Sort -Data $data.Sort }

    $deflateMBs = [math]::Round(($DeflateBytes / 1MB) / (Get-Median $deflateTimes), 2)
    $sortMeps   = [math]::Round(($SortCount / 1e6) / (Get-Median $sortTimes), 2)

    $seven = $null
    $exe = Find-SevenZip
    if ($exe) {
        Write-Verbose '7-Zip single thread'
        $st = Invoke-SevenZipBench -Exe $exe -Arguments @('b', '3', '-mmt1')
        Write-Verbose '7-Zip all threads'
        $mt = Invoke-SevenZipBench -Exe $exe -Arguments @('b', '3')
        $ver = $null
        try { $ver = (Get-Item -LiteralPath $exe).VersionInfo.ProductVersion } catch { }
        $seven = [ordered]@{ Version = $ver; SingleThreadMips = $st; AllThreadsMips = $mt }
    }

    $clockAfter = (Get-CimInstance -ClassName Win32_Processor -ErrorAction SilentlyContinue | Select-Object -First 1).CurrentClockSpeed

    $record = [ordered]@{
        SchemaVersion   = 1
        Kind            = 'Benchmark'
        ScriptVersion   = $ScriptVersion
        CollectedUtc    = (Get-Date).ToUniversalTime().ToString('o')
        Host            = $hostName
        InstanceId      = $instanceId
        Cloud           = $meta
        PowerShell      = [ordered]@{ Edition = $PSVersionTable.PSEdition; Version = $PSVersionTable.PSVersion.ToString() }
        OsBuild         = if ($os) { $os.BuildNumber } else { $null }
        LastBootUtc     = if ($os) { $os.LastBootUpTime.ToUniversalTime().ToString('o') } else { $null }
        Cpu             = [ordered]@{
            Name              = ($cpu[0].Name -replace '\s+', ' ').Trim()
            LogicalProcessors = [int]$logical
            MaxClockMHz       = [int]$cpu[0].MaxClockSpeed
            CurrentClockMHz   = [int]$clockAfter
        }
        Runs            = $Runs
        Deflate         = [ordered]@{ InputMB = [int]($DeflateBytes / 1MB); Seconds = $deflateTimes; MBps = $deflateMBs }
        Sort            = [ordered]@{ Elements = $SortCount; Seconds = $sortTimes; MElementsPerSec = $sortMeps }
        SevenZip        = $seven
    }

    if (-not (Test-Path -Path $OutputPath)) { New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null }
    $stamp = (Get-Date).ToUniversalTime().ToString('yyyyMMddTHHmmssZ')
    $idTag = if ($instanceId) { '-' + (Get-ShortHash -Text $instanceId).Substring(0, 6) } else { '' }
    $file  = Join-Path $OutputPath ("bench-{0}{1}-{2}.json" -f $hostName, $idTag, $stamp)
    $record | ConvertTo-Json -Depth 6 | Set-Content -Path $file -Encoding UTF8

    if ($Stdout) {
        Write-Output ($record | ConvertTo-Json -Depth 6 -Compress)
        return
    }

    [pscustomobject]@{
        Host       = $record.Host
        VmSize     = $meta.VmSize
        Cpu        = $record.Cpu.Name
        DeflateMBs = $deflateMBs
        SortMeps   = $sortMeps
        Zip1T      = if ($seven) { $seven.SingleThreadMips } else { $null }
        ZipAll     = if ($seven) { $seven.AllThreadsMips } else { $null }
        File       = $file
    }
}

function Invoke-Summarize {
    $files = @(Get-ChildItem -Path $Path -Filter '*.json' -File -ErrorAction Stop)
    $rows = foreach ($f in $files) {
        try { $r = Get-Content -LiteralPath $f.FullName -Raw | ConvertFrom-Json } catch { continue }
        if ($r.Kind -ne 'Benchmark') { continue }
        [pscustomobject]@{
            VmSize  = if ($r.Cloud.VmSize) { [string]$r.Cloud.VmSize } else { '(unknown)' }
            Edition = [string]$r.PowerShell.Edition
            Cpu     = [string]$r.Cpu.Name
            Host    = '{0}|{1}' -f $r.Host, $r.InstanceId
            Deflate = [double]$r.Deflate.MBps
            Sort    = [double]$r.Sort.MElementsPerSec
            Zip1T   = if ($r.SevenZip -and $r.SevenZip.SingleThreadMips) { [double]$r.SevenZip.SingleThreadMips } else { $null }
            ZipAll  = if ($r.SevenZip -and $r.SevenZip.AllThreadsMips) { [double]$r.SevenZip.AllThreadsMips } else { $null }
        }
    }
    $rows = @($rows)
    if ($rows.Count -eq 0) { Write-Warning "No benchmark results in $Path"; return }

    $summary = foreach ($size in ($rows | Group-Object VmSize, Edition)) {
        $byCpu = foreach ($g in ($size.Group | Group-Object Cpu)) {
            $z1 = @($g.Group | Where-Object { $null -ne $_.Zip1T } | ForEach-Object { $_.Zip1T })
            $za = @($g.Group | Where-Object { $null -ne $_.ZipAll } | ForEach-Object { $_.ZipAll })
            [pscustomobject]@{
                VmSize     = $g.Group[0].VmSize
                Edition    = $g.Group[0].Edition
                Cpu        = $g.Name
                Hosts      = @($g.Group.Host | Select-Object -Unique).Count
                DeflateMBs = [math]::Round((Get-Median ($g.Group.Deflate)), 2)
                SortMeps   = [math]::Round((Get-Median ($g.Group.Sort)), 2)
                Zip1T      = if ($z1.Count) { [math]::Round((Get-Median $z1), 0) } else { $null }
                ZipAll     = if ($za.Count) { [math]::Round((Get-Median $za), 0) } else { $null }
            }
        }
        $byCpu = @($byCpu)
        $bestD = ($byCpu | Measure-Object DeflateMBs -Maximum).Maximum
        $bestS = ($byCpu | Measure-Object SortMeps -Maximum).Maximum
        $z = @($byCpu | Where-Object { $_.Zip1T })
        $bestZ = if ($z.Count) { ($z | Measure-Object Zip1T -Maximum).Maximum } else { $null }
        foreach ($c in $byCpu) {
            $c | Add-Member -NotePropertyName DeflateVsBest -NotePropertyValue ('{0:N0}%' -f (100 * $c.DeflateMBs / $bestD))
            $c | Add-Member -NotePropertyName SortVsBest -NotePropertyValue ('{0:N0}%' -f (100 * $c.SortMeps / $bestS))
            $c | Add-Member -NotePropertyName Zip1TVsBest -NotePropertyValue $(if ($bestZ -and $c.Zip1T) { '{0:N0}%' -f (100 * $c.Zip1T / $bestZ) } else { $null })
            $c
        }
    }
    $summary = @($summary | Sort-Object VmSize, Edition, Cpu)
    if ($CsvPath) { $summary | Export-Csv -Path $CsvPath -NoTypeInformation -Encoding UTF8 }
    $summary
}

if ($PSCmdlet.ParameterSetName -eq 'Summarize') { Invoke-Summarize } else { Invoke-Collect }
