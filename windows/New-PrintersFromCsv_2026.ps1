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
    Add the printers in the CSV. A printer that already exists is not changed.
    It is reported as Skipped when port, driver, and address match the CSV row.
    It is reported as Mismatch when one of them differs. The Existing columns show what the print server has.
    A new printer is not created when its port already exists with a different address. That row is reported as PortMismatch.
    A port that the script added is removed again when its printer cannot be created.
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
$existing = @{}
foreach ($printer in @(Get-Printer -ComputerName $ComputerName)) {
    $existing[[string] $printer.Name] = [pscustomobject]@{ Port = [string] $printer.PortName; Driver = [string] $printer.DriverName }
}
$addressByPort = @{}
foreach ($existingPort in @(Get-PrinterPort -ComputerName $ComputerName)) {
    $addressByPort[[string] $existingPort.Name] = [string] $existingPort.PrinterHostAddress
}

function ConvertTo-ResultRow {
    param([string] $Printer, [string] $Port, [string] $Driver, [string] $Address, [string] $ExistingPort, [string] $ExistingDriver, [string] $ExistingAddress, [string] $Action)
    [pscustomobject]@{
        Printer         = $Printer
        Port            = $Port
        Driver          = $Driver
        Address         = $Address
        ExistingPort    = $ExistingPort
        ExistingDriver  = $ExistingDriver
        ExistingAddress = $ExistingAddress
        Action          = $Action
    }
}

foreach ($row in $rows) {
    $name = [string] $row.Printername
    if (-not $name) { $name = [string] $row.Name }
    $port = [string] $row.Portname
    $driver = [string] $row.Driver
    $address = ([string] $row.IPAddress).Trim()
    if (-not $name -or -not $port -or -not $driver) { throw 'Each row needs Printername, Portname, and Driver.' }
    if ($existing.ContainsKey($name)) {
        $current = $existing[$name]
        $currentAddress = [string] $addressByPort[$current.Port]
        $differences = @()
        if ($current.Port -ne $port) { $differences += "port is $($current.Port), CSV has $port" }
        if ($current.Driver -ne $driver) { $differences += "driver is $($current.Driver), CSV has $driver" }
        if ($address -and $currentAddress -ne $address) { $differences += "address is '$currentAddress', CSV has '$address'" }
        if ($differences.Count -gt 0) {
            Write-Warning "Printer $name already exists on $ComputerName but differs: $($differences -join '; '). Not changed."
            $action = 'Mismatch'
        }
        else {
            Write-JobLog "Printer $name already exists on $ComputerName"
            $action = 'Skipped'
        }
        ConvertTo-ResultRow -Printer $name -Port $port -Driver $driver -Address $address -ExistingPort $current.Port -ExistingDriver $current.Driver -ExistingAddress $currentAddress -Action $action
        continue
    }
    $portExists = $addressByPort.ContainsKey($port)
    $portAddress = [string] $addressByPort[$port]
    if ($portExists -and $address -and $portAddress -ne $address) {
        Write-Warning "Port $port already exists on $ComputerName with address '$portAddress', CSV has '$address'. Printer $name not created."
        ConvertTo-ResultRow -Printer $name -Port $port -Driver $driver -Address $address -ExistingPort $port -ExistingAddress $portAddress -Action 'PortMismatch'
        continue
    }
    $target = "printer $name on $port ($address) at $ComputerName"
    if (-not $PSCmdlet.ShouldProcess($target, 'Add printer port and printer')) {
        ConvertTo-ResultRow -Printer $name -Port $port -Driver $driver -Address $address -Action 'WhatIf'
        continue
    }
    $portAdded = $false
    $printerAdded = $false
    try {
        if (-not $portExists) {
            if (-not $address) { throw "Port $port does not exist and the row has no IPAddress." }
            Add-PrinterPort -ComputerName $ComputerName -Name $port -PrinterHostAddress $address -ErrorAction Stop
            $addressByPort[$port] = $address
            $portAdded = $true
        }
        Add-Printer -ComputerName $ComputerName -Name $name -DriverName $driver -PortName $port -Comment ([string] $row.Comment) -Location ([string] $row.Location) -ErrorAction Stop
        $printerAdded = $true
        $existing[$name] = [pscustomobject]@{ Port = $port; Driver = $driver }
        if ($row.Sharename) { Set-Printer -ComputerName $ComputerName -Name $name -Shared $true -ShareName ([string] $row.Sharename) -ErrorAction Stop }
        Write-JobLog "Created $name"
        ConvertTo-ResultRow -Printer $name -Port $port -Driver $driver -Address $address -Action 'Created'
    }
    catch {
        Write-Warning "$name failed: $($_.Exception.Message)"
        if ($portAdded -and -not $printerAdded) {
            try {
                Remove-PrinterPort -ComputerName $ComputerName -Name $port -ErrorAction Stop
                $addressByPort.Remove($port)
                Write-JobLog "Removed port $port again because $name was not created"
            }
            catch {
                Write-Warning "Port $port was added for $name and could not be removed: $($_.Exception.Message)"
            }
        }
        ConvertTo-ResultRow -Printer $name -Port $port -Driver $driver -Address $address -Action 'Failed'
    }
}
