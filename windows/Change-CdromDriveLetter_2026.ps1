<#
.SYNOPSIS
    Moves a CD-ROM drive to another drive letter.
.DESCRIPTION
    Replaces the February 2011 one-liner (gwmi Win32_cdromdrive and mountvol) that always used Z:.
    The drive is read with Get-CimInstance Win32_CDROMDrive. mountvol removes the old letter and assigns the new one.
    -WhatIf prints the change and does not call mountvol.
.PARAMETER DriveLetter
    Target drive letter. The 2011 script used Z.
.EXAMPLE
    .\Change-CdromDriveLetter_2026.ps1 -DriveLetter Z -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [Parameter(Mandatory = $true)]
    [ValidatePattern('^[A-Za-z]:?$')]
    [string] $DriveLetter
)
$ErrorActionPreference = 'Stop'

function Write-JobLog {
    param([string] $Message)
    Write-Host ('{0} | INFO | {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
}

$target = ($DriveLetter.Trim().TrimEnd(':')).ToUpperInvariant() + ':'
$drives = @(Get-CimInstance -ClassName Win32_CDROMDrive | Where-Object { $_.Drive })
if ($drives.Count -eq 0) { throw 'No CD-ROM drive has a letter.' }
Write-JobLog "CD-ROM drives: $($drives.Drive -join ', ')"
$moving = @($drives | Where-Object { [string] $_.Drive -ne $target })
if ($moving.Count -gt 1) { throw "More than one CD-ROM drive to move: $($moving.Drive -join ', '). Nothing was changed." }
if ($moving.Count -eq 1 -and (Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DeviceID = '$target'")) { throw "$target is already in use. Nothing was changed." }

foreach ($drive in $drives) {
    $current = [string] $drive.Drive
    if ($current -eq $target) {
        Write-JobLog "$($drive.Name) is already $target"
        [pscustomobject]@{ Name = [string] $drive.Name; From = $current; To = $target; Action = 'Unchanged' }
        continue
    }
    if (-not $PSCmdlet.ShouldProcess("$current on $($drive.Name)", "Move CD-ROM to $target")) {
        [pscustomobject]@{ Name = [string] $drive.Name; From = $current; To = $target; Action = 'WhatIf' }
        continue
    }
    $listed = @(& mountvol.exe $current /l)
    $volume = @($listed | Where-Object { $_ -match '\\\\\?\\Volume\{' } | ForEach-Object { $_.Trim() } | Select-Object -First 1)
    if (-not $volume) { throw "mountvol did not return a volume id for $current." }
    & mountvol.exe $current /d
    if ($LASTEXITCODE -ne 0) { throw "Could not remove $current. The drive letter was left in place." }
    & mountvol.exe $target $volume
    if ($LASTEXITCODE -ne 0) {
        & mountvol.exe $current $volume | Out-Null
        if ($LASTEXITCODE -ne 0) { throw "Could not assign $target and could not restore $current. The volume id is $volume" }
        throw "Could not assign $target. Restored $current."
    }
    Write-JobLog "Moved $($drive.Name) from $current to $target"
    [pscustomobject]@{ Name = [string] $drive.Name; From = $current; To = $target; Volume = [string] $volume; Action = 'Moved' }
}
