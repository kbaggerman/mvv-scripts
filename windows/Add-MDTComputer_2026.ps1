<#
.SYNOPSIS
    Collects this computer's identity and can register it in an MDT database.
.DESCRIPTION
    Replaces the February 2011 script that used get-wmiobject, wmic, and RES Automation Manager
    to call New-MDTComputer from MDTDB.psm1.
    RES Automation Manager is now Ivanti Automation. The MDT database write still needs that module and a SQL database.
    Without -SqlServer the script returns the MAC address, serial number, and host name and does not write.
.PARAMETER SqlServer
    SQL Server that hosts the MDT database. Omit it to collect identity only.
.PARAMETER Database
    MDT database name. Required with -SqlServer.
.PARAMETER ModulePath
    Path to MDTDB.psm1. Required with -SqlServer.
.PARAMETER OrgName
    Value stored as OrgName. The 2011 script used ORGANISATIONNAME.
.EXAMPLE
    .\Add-MDTComputer_2026.ps1
.EXAMPLE
    .\Add-MDTComputer_2026.ps1 -SqlServer sql.corp.local -Database MDT -ModulePath \\files\MDTDB.psm1 -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
param(
    [string] $SqlServer,
    [string] $Database,
    [string] $ModulePath,
    [string] $OrgName = 'ORGANISATIONNAME'
)
$ErrorActionPreference = 'Stop'

function Write-JobLog {
    param([string] $Message)
    Write-Host ('{0} | INFO | {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
}

$adapter = Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration |
    Where-Object { $_.DNSHostName } |
    Select-Object -First 1
$mac = [string] $adapter.MACAddress
$serial = [string] (Get-CimInstance -ClassName Win32_BIOS).SerialNumber
$hostName = $env:COMPUTERNAME
Write-JobLog "Host $hostName MAC $mac serial $serial"

if (-not $SqlServer) {
    Write-JobLog 'No SQL server was given. The MDT database was not changed.'
    [pscustomobject]@{ Computer = $hostName; MacAddress = $mac; SerialNumber = $serial; Action = 'NotRun'; Reason = 'No MDT database' }
    return
}
if (-not $Database -or -not $ModulePath) { throw 'Database and ModulePath are required with SqlServer.' }
if (-not (Test-Path -LiteralPath $ModulePath)) { throw "MDT module not found: $ModulePath" }

if (-not $PSCmdlet.ShouldProcess($hostName, "Register in MDT database $Database on $SqlServer")) {
    [pscustomobject]@{ Computer = $hostName; MacAddress = $mac; SerialNumber = $serial; Database = $Database; Action = 'WhatIf' }
    return
}

Import-Module -Name $ModulePath
Connect-MDTDatabase -SqlServer $SqlServer -Database $Database
$existing = @(Get-MDTComputer -MacAddress $mac -SerialNumber $serial)
if ($existing.Count -gt 0) {
    Write-JobLog "$hostName is already in $Database. Nothing was added."
    [pscustomobject]@{ Computer = $hostName; MacAddress = $mac; SerialNumber = $serial; Database = $Database; Action = 'AlreadyRegistered' }
    return
}
New-MDTComputer -MacAddress $mac -SerialNumber $serial -Settings @{
    OSInstall       = 'YES'
    OSDComputerName = $hostName
    OrgName         = $OrgName
}
Write-JobLog "Registered $hostName in $Database"
[pscustomobject]@{ Computer = $hostName; MacAddress = $mac; SerialNumber = $serial; Database = $Database; Action = 'Registered' }
