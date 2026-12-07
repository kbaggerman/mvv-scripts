<#
.SYNOPSIS
    Lists installed Windows updates for this computer.
.DESCRIPTION
    Replaces the September 2011 command that appended Win32_QuickFixEngineering to a NETLOGON file.
    The class is read with Get-CimInstance. Pass -Path to write a CSV on this computer.
    On current Windows this class returns the hotfixes Get-HotFix returns, which is a short list.
.PARAMETER Path
    Optional CSV path. The 2011 script wrote \\contoso.local\NETLOGON\VersionControl.txt.
.PARAMETER Append
    Add rows to an existing CSV. The 2011 line appended to one shared file.
.PARAMETER ComputerName
    Computer to query. The default is this computer.
.EXAMPLE
    .\Get-InstalledWindowsUpdates_2026.ps1 -Path .\updates.csv -Append
.EXAMPLE
    .\Get-InstalledWindowsUpdates_2026.ps1 -ComputerName desk01.corp.local -Path .\updates.csv -Append
#>
[CmdletBinding()]
param(
    [string] $Path,
    [switch] $Append,
    [string] $ComputerName
)
$ErrorActionPreference = 'Stop'

function Write-JobLog {
    param([string] $Message)
    Write-Host ('{0} | INFO | {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
}

$cimArgs = @{ ClassName = 'Win32_QuickFixEngineering' }
if ($ComputerName) { $cimArgs.ComputerName = $ComputerName }
$rows = @(Get-CimInstance @cimArgs | Select-Object CSName, Description, HotFixID, InstalledOn, InstalledBy)
$who = if ($ComputerName) { $ComputerName } else { $env:COMPUTERNAME }
Write-JobLog "Updates on ${who}: $($rows.Count)"
if ($Path) {
    if ($Append) {
        $rows | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8 -Append
        Write-JobLog "Appended $($rows.Count) row(s) to $Path"
    } else {
        $rows | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
        Write-JobLog "Wrote $Path"
    }
}
$rows
