#Requires -Version 5.1
<#
.SYNOPSIS
    Reads the CPU and GPU a Windows session actually landed on, and rolls the
    results up across a host pool. "Read Your Ticket" for the Cloud Desktop
    Lottery series on blog.myvirtualvision.com.

.DESCRIPTION
    Collect mode (default) runs inside one Windows VM or session host and records:
      - CPU model string, manufacturer, CPUID family/model/stepping, cores,
        logical processors, socket count and rated clock
      - GPU name(s) and driver version, plus nvidia-smi output when present
      - System manufacturer/model and whether a hypervisor is reported
      - Optional cloud instance metadata (VM size and region) from the Azure,
        AWS or Google metadata endpoint, if one answers
    It writes one JSON file per run and returns the same object.

    Summarize mode reads a folder of those JSON files and reports how many hosts
    drew each CPU (and GPU) per VM size, with the share of each draw.

    The script deliberately does NOT map CPU names to generations. Which part
    number is which generation is vendor data that changes; keep it in one place
    (the Lottery posts' tables, or your own CSV) rather than hardcoding it here.

    No user names are collected. Host name is collected so you can find the
    host again; drop it with -AnonymizeHost. The VM's SMBIOS UUID is collected
    too, because VMs cloned from one image can share a host name; it is hashed
    with -AnonymizeHost.

.PARAMETER OutputPath
    Folder for the JSON result. Use a share all hosts can write to for a pool-wide
    run. Defaults to the current directory.

.PARAMETER NoMetadata
    Skip the cloud metadata lookups (for on-premises hosts, or where outbound
    calls to the link-local metadata address are not allowed).

.PARAMETER AnonymizeHost
    Replace the host name with a short SHA-256 hash in the output.

.PARAMETER Stdout
    Write the full result to standard output as one line of compressed JSON,
    instead of the one-line summary, for tools that collect console output
    rather than files (for example Intune Remediations or AWS Systems Manager
    Run Command). The JSON file is still written to -OutputPath.

.PARAMETER Summarize
    Switch to summary mode: read every *.json in -Path and report the spread.

.PARAMETER Path
    Folder of JSON results to summarize.

.PARAMETER CsvPath
    Optional: also write the summary to this CSV file.

.EXAMPLE
    .\Get-SessionSilicon.ps1 -OutputPath \\fileserver\silicon$
    Collect on this host and drop a JSON file on a share.

.EXAMPLE
    .\Get-SessionSilicon.ps1 -Summarize -Path \\fileserver\silicon$ -CsvPath .\spread.csv
    Roll up every host's result into a per-VM-size distribution.

.NOTES
    Author : Kees Baggerman (@kbaggerman), My Virtual Vision
    Version: 0.9.3 (draft: tested 12 Dec 2026 on Windows 11 on Nutanix AHV,
             on Windows Server 2022 and 2025 on Azure, and on Windows Server
             2025 on Amazon EC2, PowerShell 5.1 and 7)
    Written for Windows PowerShell 5.1 and PowerShell 7. Summarize mode also
    runs on PowerShell 7 for Linux/macOS.
#>
[CmdletBinding(DefaultParameterSetName = 'Collect')]
param(
    [Parameter(ParameterSetName = 'Collect')]
    [string]$OutputPath = (Get-Location).Path,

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

$ScriptVersion = '0.9.3'
$MetadataTimeoutSec = 2

# CPU name strings that mean the hypervisor is hiding the real part.
$MaskedCpuPatterns = @(
    'Common KVM processor',
    'QEMU Virtual CPU',
    'Virtual CPU',
    '^\s*$'
)

# CPU name strings where the hypervisor shows a CPU model it defines itself,
# named after a generation, instead of the real part number. KVM-based
# platforms such as Nutanix AHV can do this, for example
# "Intel Xeon Processor (Icelake)" or "AMD EPYC-Milan Processor".
$GenerationOnlyCpuPatterns = @(
    '^Intel Xeon Processor \(.+\)$',
    '^AMD EPYC(-\w+)? Processor$'
)

function Get-ShortHash {
    param([string]$Text)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text))
        return (($bytes[0..5] | ForEach-Object { $_.ToString('x2') }) -join '')
    }
    finally { $sha.Dispose() }
}

function Test-MaskedCpu {
    param([string]$Name)
    foreach ($p in $MaskedCpuPatterns) {
        if ($Name -match $p) { return $true }
    }
    return $false
}

function Test-GenerationOnlyCpu {
    param([string]$Name)
    foreach ($p in $GenerationOnlyCpuPatterns) {
        if ($Name -match $p) { return $true }
    }
    return $false
}

function Get-CpuInfo {
    # CIM, not WMIC: WMIC is no longer available on current Windows builds.
    $procs = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction Stop)
    $first = $procs[0]
    $name = ($first.Name -replace '\s+', ' ').Trim()

    # Caption carries the CPUID signature, e.g. "Intel64 Family 6 Model 106 Stepping 6".
    $family = $null; $model = $null; $stepping = $null
    if ($first.Caption -match 'Family\s+(\d+)\s+Model\s+(\d+)\s+Stepping\s+(\d+)') {
        $family = [int]$Matches[1]; $model = [int]$Matches[2]; $stepping = [int]$Matches[3]
    }

    $cores = 0; $logical = 0
    foreach ($p in $procs) {
        $cores   += [int]$p.NumberOfCores
        $logical += [int]$p.NumberOfLogicalProcessors
    }

    [ordered]@{
        Name              = $name
        Manufacturer      = $first.Manufacturer
        CpuidFamily       = $family
        CpuidModel        = $model
        CpuidStepping     = $stepping
        Sockets           = $procs.Count
        Cores             = $cores
        LogicalProcessors = $logical
        MaxClockMHz       = [int]$first.MaxClockSpeed
        Masked            = (Test-MaskedCpu -Name $name)
        GenerationOnly    = (Test-GenerationOnlyCpu -Name $name)
    }
}

function Get-GpuInfo {
    $result = @()
    $controllers = @(Get-CimInstance -ClassName Win32_VideoController -ErrorAction SilentlyContinue)
    foreach ($c in $controllers) {
        $result += [ordered]@{
            Source        = 'Win32_VideoController'
            Name          = $c.Name
            DriverVersion = $c.DriverVersion
            # AdapterRAM is a 32-bit field and tops out around 4 GB, so it is not
            # reported here. Use the nvidia-smi figure for frame buffer size.
        }
    }

    $smi = Get-Command -Name 'nvidia-smi.exe' -ErrorAction SilentlyContinue
    if (-not $smi) {
        $candidate = Join-Path $env:ProgramFiles 'NVIDIA Corporation\NVSMI\nvidia-smi.exe'
        if (Test-Path $candidate) { $smi = Get-Command -Name $candidate }
    }
    if ($smi) {
        try {
            $lines = & $smi.Source --query-gpu=name,driver_version,memory.total --format=csv,noheader 2>$null
            foreach ($line in @($lines)) {
                $f = $line -split ',\s*'
                if ($f.Count -ge 3) {
                    $result += [ordered]@{
                        Source        = 'nvidia-smi'
                        Name          = $f[0].Trim()
                        DriverVersion = $f[1].Trim()
                        MemoryTotal   = $f[2].Trim()
                    }
                }
            }
        }
        catch { Write-Verbose "nvidia-smi failed: $_" }
    }
    return ,$result
}

function Get-SystemInfo {
    $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction SilentlyContinue
    $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction SilentlyContinue
    [ordered]@{
        Manufacturer      = $cs.Manufacturer
        Model             = $cs.Model
        HypervisorPresent = $cs.HypervisorPresent
        OsCaption         = $os.Caption
        OsBuild           = $os.BuildNumber
        LastBoot          = if ($os.LastBootUpTime) { ([datetime]$os.LastBootUpTime).ToUniversalTime().ToString('o') } else { $null }
    }
}

function Invoke-Metadata {
    # Metadata endpoints are link-local and must not go through a proxy.
    # -NoProxy exists from PowerShell 6; on 5.1 a system proxy that does not
    # bypass 169.254.169.254 can make these calls fail (the script then
    # records the cloud as Unknown). -UseBasicParsing avoids the Internet
    # Explorer engine dependency on Windows PowerShell 5.1.
    param([string]$Uri, [hashtable]$Headers, [string]$Method = 'Get')
    $args2 = @{ Uri = $Uri; Headers = $Headers; Method = $Method; TimeoutSec = $MetadataTimeoutSec; ErrorAction = 'Stop' }
    if ($PSVersionTable.PSVersion.Major -ge 6) { $args2['NoProxy'] = $true }
    else { $args2['UseBasicParsing'] = $true }
    Invoke-RestMethod @args2
}

function Get-CloudMetadata {
    # Each endpoint is tried with a short timeout; the first that answers wins.
    # Azure IMDS
    try {
        $az = Invoke-Metadata -Uri 'http://169.254.169.254/metadata/instance/compute?api-version=2021-02-01' -Headers @{ Metadata = 'true' }
        if ($az.vmSize) {
            return [ordered]@{ Cloud = 'Azure'; VmSize = $az.vmSize; Region = $az.location }
        }
    }
    catch { Write-Verbose "Azure metadata: $_" }

    # AWS IMDSv2: session token first, then the instance type
    try {
        $token = Invoke-Metadata -Method Put -Uri 'http://169.254.169.254/latest/api/token' -Headers @{ 'X-aws-ec2-metadata-token-ttl-seconds' = '60' }
        $h = @{ 'X-aws-ec2-metadata-token' = [string]$token }
        $type = Invoke-Metadata -Uri 'http://169.254.169.254/latest/meta-data/instance-type' -Headers $h
        $zone = $null
        try { $zone = Invoke-Metadata -Uri 'http://169.254.169.254/latest/meta-data/placement/availability-zone' -Headers $h } catch { }
        if ($type) {
            return [ordered]@{ Cloud = 'AWS'; VmSize = [string]$type; Region = [string]$zone }
        }
    }
    catch { Write-Verbose "AWS metadata: $_" }

    # Google Cloud: both keys come back as resource paths, e.g.
    # projects/PROJECT_NUM/machineTypes/MACHINE_TYPE; keep the last segment.
    try {
        $g = @{ 'Metadata-Flavor' = 'Google' }
        $mt = Invoke-Metadata -Uri 'http://metadata.google.internal/computeMetadata/v1/instance/machine-type' -Headers $g
        $zone = $null
        try { $zone = Invoke-Metadata -Uri 'http://metadata.google.internal/computeMetadata/v1/instance/zone' -Headers $g } catch { }
        if ($mt) {
            return [ordered]@{ Cloud = 'GCP'; VmSize = ([string]$mt -split '/')[-1]; Region = ([string]$zone -split '/')[-1] }
        }
    }
    catch { Write-Verbose "GCP metadata: $_" }

    return [ordered]@{ Cloud = 'Unknown'; VmSize = $null; Region = $null }
}

function Get-CollectedTime {
    # PowerShell 7's ConvertFrom-Json turns ISO 8601 strings into [datetime];
    # Windows PowerShell 5.1 leaves them as strings. Normalise both to UTC
    # [datetime] so "newest result per host" compares times, not text.
    param($Value)
    if ($null -eq $Value) { return [datetime]::MinValue }
    if ($Value -is [datetime]) { return $Value.ToUniversalTime() }
    try {
        return [datetime]::Parse([string]$Value, [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime()
    }
    catch { return [datetime]::MinValue }
}

function Invoke-Collect {
    if ($PSVersionTable.PSEdition -eq 'Core' -and -not $IsWindows) {
        throw 'Collect mode needs Windows (it reads Win32 CIM classes). Use -Summarize on other platforms.'
    }

    $hostName = $env:COMPUTERNAME
    # The SMBIOS UUID tells apart VMs that share a host name, for example
    # clones of one image that were never renamed.
    $instanceId = [string](Get-CimInstance -ClassName Win32_ComputerSystemProduct -ErrorAction SilentlyContinue).UUID
    if ($AnonymizeHost) {
        $hostName = 'h-' + (Get-ShortHash -Text $hostName)
        if ($instanceId) { $instanceId = 'i-' + (Get-ShortHash -Text $instanceId) }
    }

    $meta = if ($NoMetadata) { [ordered]@{ Cloud = 'Skipped'; VmSize = $null; Region = $null } } else { Get-CloudMetadata }

    $record = [ordered]@{
        SchemaVersion = 1
        ScriptVersion = $ScriptVersion
        CollectedUtc  = (Get-Date).ToUniversalTime().ToString('o')
        Host          = $hostName
        InstanceId    = $instanceId
        SessionName   = $env:SESSIONNAME
        Cloud         = $meta
        System        = Get-SystemInfo
        Cpu           = Get-CpuInfo
        Gpu           = Get-GpuInfo
    }

    if (-not (Test-Path -Path $OutputPath)) {
        New-Item -ItemType Directory -Path $OutputPath -Force | Out-Null
    }
    $stamp = (Get-Date).ToUniversalTime().ToString('yyyyMMddTHHmmssZ')
    $idTag = if ($instanceId) { '-' + (Get-ShortHash -Text $instanceId).Substring(0, 6) } else { '' }
    $file  = Join-Path $OutputPath ("silicon-{0}{1}-{2}.json" -f $hostName, $idTag, $stamp)
    $record | ConvertTo-Json -Depth 6 | Set-Content -Path $file -Encoding UTF8
    Write-Verbose "Wrote $file"

    if ($Stdout) {
        # Console output is the result itself: one JSON line, nothing else,
        # so a tool that captures it can save it straight to a .json file.
        Write-Output ($record | ConvertTo-Json -Depth 6 -Compress)
        return
    }

    [pscustomobject]@{
        Host   = $record.Host
        Cloud  = $meta.Cloud
        VmSize = $meta.VmSize
        Cpu    = $record.Cpu.Name
        Masked = $record.Cpu.Masked
        GenOnly = $record.Cpu.GenerationOnly
        Gpu    = (@($record.Gpu | ForEach-Object { $_.Name }) | Select-Object -Unique) -join '; '
        File   = $file
    }
}

function Invoke-Summarize {
    $files = @(Get-ChildItem -Path $Path -Filter '*.json' -File -ErrorAction Stop)
    if ($files.Count -eq 0) { throw "No JSON results found in $Path" }

    # Keep only the newest result per host, so re-runs do not double-count.
    # Also remember the newest VM size seen per host, so a later run without
    # metadata (-NoMetadata, or a metadata call that timed out) does not move
    # that host out of its VM size group.
    $latest = @{}
    $knownSize = @{}
    foreach ($f in $files) {
        try { $r = Get-Content -Path $f.FullName -Raw | ConvertFrom-Json }
        catch { Write-Warning "Skipping unreadable file $($f.Name)"; continue }
        if (-not $r.Host -or -not $r.Cpu) { Write-Warning "Skipping $($f.Name): not a silicon result"; continue }
        # Host name plus instance ID, so clones that share a name count once each.
        # Results from 0.9.2 and older have no InstanceId and fall back to Host.
        $key = if ($r.InstanceId) { '{0}|{1}' -f $r.Host, $r.InstanceId } else { [string]$r.Host }
        if ($r.Cloud.VmSize) {
            if (-not $knownSize.ContainsKey($key) -or
                (Get-CollectedTime $r.CollectedUtc) -gt $knownSize[$key].Time) {
                $knownSize[$key] = @{ Size = [string]$r.Cloud.VmSize; Time = (Get-CollectedTime $r.CollectedUtc) }
            }
        }
        if (-not $latest.ContainsKey($key) -or
            (Get-CollectedTime $r.CollectedUtc) -gt (Get-CollectedTime $latest[$key].CollectedUtc)) {
            $latest[$key] = $r
        }
    }

    $rows = foreach ($key in $latest.Keys) {
        $r = $latest[$key]
        $size = if ($r.Cloud.VmSize) { [string]$r.Cloud.VmSize }
                elseif ($knownSize.ContainsKey($key)) { $knownSize[$key].Size }
                else { [string]$r.System.Model }
        $gpuNames = @($r.Gpu | Where-Object { $_.Source -eq 'nvidia-smi' } | ForEach-Object { $_.Name })
        if ($gpuNames.Count -eq 0) { $gpuNames = @($r.Gpu | ForEach-Object { $_.Name }) }
        [pscustomobject]@{
            VmSize = $size
            Cpu    = if ($r.Cpu.Masked) { "$($r.Cpu.Name) (masked)" }
                     elseif ($r.Cpu.GenerationOnly) { "$($r.Cpu.Name) (generation only)" }
                     else { [string]$r.Cpu.Name }
            Gpu    = (($gpuNames | Select-Object -Unique) -join '; ')
        }
    }

    $summary = foreach ($sizeGroup in ($rows | Group-Object -Property VmSize)) {
        $total = $sizeGroup.Count
        foreach ($draw in ($sizeGroup.Group | Group-Object -Property Cpu, Gpu | Sort-Object -Property Count -Descending)) {
            $sample = $draw.Group[0]
            [pscustomobject]@{
                VmSize      = $sizeGroup.Name
                Cpu         = $sample.Cpu
                Gpu         = $sample.Gpu
                Hosts       = $draw.Count
                SharePct    = [math]::Round(100 * $draw.Count / $total, 1)
                PoolHosts   = $total
                DistinctCpu = @($sizeGroup.Group | Select-Object -ExpandProperty Cpu -Unique).Count
            }
        }
    }

    if ($CsvPath) {
        $summary | Export-Csv -Path $CsvPath -NoTypeInformation -Encoding UTF8
        Write-Verbose "Wrote $CsvPath"
    }
    $summary | Sort-Object -Property VmSize, @{ Expression = 'Hosts'; Descending = $true }
}

if ($PSCmdlet.ParameterSetName -eq 'Summarize') { Invoke-Summarize } else { Invoke-Collect }
