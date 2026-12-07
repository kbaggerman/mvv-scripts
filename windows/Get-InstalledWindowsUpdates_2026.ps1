<#
.SYNOPSIS
    Lists installed Windows updates for this computer.
.DESCRIPTION
    Replaces the September 2011 command that appended Win32_QuickFixEngineering to a NETLOGON file.
    The class is read with Get-CimInstance. Pass -Path to write a CSV on this computer.
    On current Windows this class returns the hotfixes Get-HotFix returns, which is a short list.
.PARAMETER Path
    Optional CSV path. The 2011 script wrote \\contoso.local\NETLOGON\VersionControl.txt.
.EXAMPLE
    .\Get-InstalledWindowsUpdates_2026.ps1 -Path .\updates.csv
#>
[CmdletBinding()]
param(
    [string] $Path
)
$ErrorActionPreference = 'Stop'

function Write-JobLog {
    param([string] $Message)
    Write-Host ('{0} | INFO | {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
}

$rows = @(Get-CimInstance -ClassName Win32_QuickFixEngineering |
    Select-Object CSName, Description, HotFixID, InstalledOn, InstalledBy)
Write-JobLog "Updates on $($env:COMPUTERNAME): $($rows.Count)"
if ($Path) {
    $rows | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
    Write-JobLog "Wrote $Path"
}
$rows
