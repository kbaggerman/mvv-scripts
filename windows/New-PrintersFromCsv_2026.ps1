<#
.SYNOPSIS
    Exports local printers, or creates printers from a CSV when asked.
.DESCRIPTION
    Replaces the January 2013 RES Automation Manager printer migration.
    RES Automation Manager is now called Ivanti Automation. Export uses Get-Printer.
    Create uses Add-PrinterPort and Add-Printer from PrintManagement.
    The CSV columns are Printserver, Driver, IPAddress, Portname, Sharename, Location, Comment, Printername.
    -Create is the write. -WhatIf does not add a port or a printer.
.PARAMETER Path
    CSV path. Required with -Create. With -Export this is the file to write.
.PARAMETER ComputerName
    Print server. The 2013 export used -computer on Get-WMIObject. The default is this computer.
.PARAMETER Create
    Add the printers in the CSV. A printer that already exists is skipped.
.EXAMPLE
    .\New-PrintersFromCsv_2026.ps1 -Export -Path .\printers.csv
.EXAMPLE
    .\New-PrintersFromCsv_2026.ps1 -Create -Path .\printers.csv -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium', DefaultParameterSetName = 'Export')]
param(
    [Parameter(Mandatory = $true)]
    [string] $Path,
    [Parameter(Mandatory = $true, ParameterSetName = 'Export')]
    [switch] $Export,
    [Parameter(Mandatory = $true, ParameterSetName = 'Create')]
    [switch] $Create,
    [string] $ComputerName = $env:COMPUTERNAME
)
$ErrorActionPreference = 'Stop'

function Write-JobLog {
    param([string] $Message)
    Write-Host ('{0} | INFO | {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
}

if ($Export) {
    $printers = @(Get-Printer -ComputerName $ComputerName)
    $ports = @(Get-PrinterPort -ComputerName $ComputerName)
    $addressByPort = @{}
    foreach ($port in $ports) { $addressByPort[$port.Name] = [string] $port.PrinterHostAddress }
    $rowsOut = foreach ($printer in $printers) {
        [pscustomobject]@{
            Printserver = $ComputerName
            Driver      = [string] $printer.DriverName
            IPAddress   = [string] $addressByPort[$printer.PortName]
            Portname    = [string] $printer.PortName
            Sharename   = [string] $printer.ShareName
            Location    = [string] $printer.Location
            Comment     = [string] $printer.Comment
            Printername = [string] $printer.Name
        }
    }
    $rowsOut | Export-Csv -LiteralPath $Path -NoTypeInformation -Encoding UTF8
    Write-JobLog "Exported $($rowsOut.Count) printer(s) from $ComputerName to $Path"
    $rowsOut
    return
}

$rows = @(Import-Csv -LiteralPath $Path)
if ($rows.Count -eq 0) { throw "No rows in $Path." }
Write-JobLog "CSV rows: $($rows.Count)"
$already = [System.Collections.Generic.HashSet[string]]::new([string[]]@(Get-Printer -ComputerName $ComputerName | ForEach-Object { $_.Name }))
foreach ($row in $rows) {
    $name = [string] $row.Printername
    if (-not $name) { $name = [string] $row.Name }
    $port = [string] $row.Portname
    $driver = [string] $row.Driver
    $address = [string] $row.IPAddress
    if (-not $name -or -not $port -or -not $driver) { throw 'Each row needs Printername, Portname, and Driver.' }
    if ($already.Contains($name)) {
        Write-JobLog "Printer $name already exists on $ComputerName"
        [pscustomobject]@{ Printer = $name; Port = $port; Driver = $driver; Action = 'Skipped' }
        continue
    }
    $target = "printer $name on $port ($address) at $ComputerName"
    if (-not $PSCmdlet.ShouldProcess($target, 'Add printer port and printer')) {
        [pscustomobject]@{ Printer = $name; Port = $port; Driver = $driver; Action = 'WhatIf' }
        continue
    }
    try {
        if (-not (Get-PrinterPort -ComputerName $ComputerName -Name $port -ErrorAction SilentlyContinue)) {
            if (-not $address) { throw "Port $port does not exist and the row has no IPAddress." }
            Add-PrinterPort -ComputerName $ComputerName -Name $port -PrinterHostAddress $address -ErrorAction Stop
        }
        Add-Printer -ComputerName $ComputerName -Name $name -DriverName $driver -PortName $port -Comment ([string] $row.Comment) -Location ([string] $row.Location) -ErrorAction Stop
        if ($row.Sharename) { Set-Printer -ComputerName $ComputerName -Name $name -Shared $true -ShareName ([string] $row.Sharename) -ErrorAction Stop }
        Write-JobLog "Created $name"
        [void] $already.Add($name)
        [pscustomobject]@{ Printer = $name; Port = $port; Driver = $driver; Action = 'Created' }
    }
    catch {
        Write-Warning "$name failed: $($_.Exception.Message)"
        [pscustomobject]@{ Printer = $name; Port = $port; Driver = $driver; Action = 'Failed' }
    }
}
