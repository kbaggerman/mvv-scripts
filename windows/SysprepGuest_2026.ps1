<#
.SYNOPSIS
    Writes an unattend file and can start sysprep on this Windows computer.
.DESCRIPTION
    Replaces RunSysPrep from the October 2015 post. This is not a Prism Central script.
    The file gets the computer name, the registered owner and organisation, and a domain join
    when -DomainName, -DomainUser and -DomainPwd are all set.
    The default sysprep flag is /reboot. -Shutdown uses /shutdown.
    -UnattendOnly writes the XML and does not start sysprep.
    -WhatIf does not write the file and does not start sysprep.
.PARAMETER ComputerName
    Value written to ComputerName.
.PARAMETER DomainName
    Domain to join. Requires -DomainUser and -DomainPwd.
.PARAMETER DomainUser
    Domain account, domain\user. Requires -DomainName and -DomainPwd.
.PARAMETER DomainPwd
    Domain join password.
.PARAMETER RegisteredName
    Registered owner.
.PARAMETER Organization
    Registered organisation.
.PARAMETER Shutdown
    Use /shutdown. The default is /reboot, as in the 2015 script.
.PARAMETER UnattendOnly
    Write the XML and stop.
.EXAMPLE
    .\SysprepGuest_2026.ps1 -UnattendOnly -UnattendPath C:\Temp\unattend.xml -ComputerName VDI001 -RegisteredName Nutanix -Organization 'Nutanix Inc' -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [string] $ComputerName,
    [string] $DomainName,
    [string] $DomainUser,
    [securestring] $DomainPwd,
    [string] $RegisteredName,
    [string] $Organization,
    [string] $ProductKey,
    [securestring] $AdminPassword,
    [switch] $Shutdown,
    [switch] $UnattendOnly,
    [string] $UnattendPath
)
$ErrorActionPreference = 'Stop'

function Write-JobLog {
    param([string] $Message)
    Write-Host ('{0} | INFO | {1}' -f (Get-Date -Format 'HH:mm:ss'), $Message)
}

function Get-PlainSecret {
    param([securestring] $Secret)
    [System.Net.NetworkCredential]::new('', $Secret).Password
}

function ConvertTo-XmlText {
    param([string] $Value)
    if ($null -eq $Value) { return '' }
    return [System.Security.SecurityElement]::Escape($Value)
}

$domainParts = @([bool] $DomainName, [bool] $DomainUser, [bool] $DomainPwd)
if (($domainParts | Where-Object { $_ }).Count -notin 0, 3) {
    throw 'DomainName, DomainUser and DomainPwd must be passed together.'
}

if (-not $UnattendPath) {
    $UnattendPath = if ($UnattendOnly) {
        Join-Path $env:TEMP 'unattend.xml'
    } else {
        'C:\Windows\Temp\unattend.xml'
    }
}

$os = Get-CimInstance -ClassName Win32_OperatingSystem
$computer = Get-CimInstance -ClassName Win32_ComputerSystem
$isVirtual = [bool] $computer.HypervisorPresent -or [string] $computer.Model -match 'Virtual|AHV|KVM|Nutanix|VMware|Hyper-V'
$restart = if ($Shutdown) { '/shutdown' } else { '/reboot' }
$arguments = "/generalize /oobe $restart /unattend:`"$UnattendPath`""
if ($isVirtual) { $arguments += ' /mode:vm' }
Write-JobLog "Sysprep planned for $($os.Caption) ($($os.Version))"

$action = if ($UnattendOnly) { "Write $UnattendPath" } else { "Write $UnattendPath and run sysprep $arguments" }
if (-not $PSCmdlet.ShouldProcess($env:COMPUTERNAME, $action)) {
    [pscustomobject]@{
        Computer  = $env:COMPUTERNAME
        Os        = [string] $os.Caption
        Virtual   = $isVirtual
        Arguments = $arguments
        Unattend  = $UnattendPath
        Action    = 'WhatIf'
    }
    return
}

$adminPlain = if ($AdminPassword) { Get-PlainSecret $AdminPassword } else { '' }
$domainPlain = if ($DomainPwd) { Get-PlainSecret $DomainPwd } else { '' }
$joinXml = ''
if ($DomainName) {
    $joinXml = @"
    <component name="Microsoft-Windows-UnattendedJoin" processorArchitecture="amd64" publicKeyToken="31bf3856ad364e35" language="neutral" versionScope="nonSxS">
      <Identification>
        <Credentials>
          <Domain>$(ConvertTo-XmlText $DomainName)</Domain>
          <Username>$(ConvertTo-XmlText $DomainUser)</Username>
          <Password>$(ConvertTo-XmlText $domainPlain)</Password>
        </Credentials>
        <JoinDomain>$(ConvertTo-XmlText $DomainName)</JoinDomain>
        <UnsecureJoin>false</UnsecureJoin>
      </Identification>
    </component>
"@
}
$keyXml = ''
if ($ProductKey) { $keyXml = "<ProductKey>$(ConvertTo-XmlText $ProductKey)</ProductKey>" }
$adminXml = ''
if ($AdminPassword) {
    $adminXml = @"
      <AutoLogon>
        <Password><Value>$(ConvertTo-XmlText $adminPlain)</Value><PlainText>true</PlainText></Password>
        <Enabled>true</Enabled>
        <Username>administrator</Username>
      </AutoLogon>
"@
}
$owner = if ($RegisteredName) { $RegisteredName } else { 'administrator' }
$org = if ($Organization) { $Organization } else { '' }
$name = if ($ComputerName) { $ComputerName } else { '*' }
$xmlText = @"
<?xml version="1.0" encoding="utf-8"?>
<unattend xmlns="urn:schemas-microsoft-com:unattend">
  <settings pass="specialize">
    <component name="Microsoft-Windows-Shell-Setup" processorArchitecture="amd64" publicKeyToken="31bf3856ad364e35" language="neutral" versionScope="nonSxS">
      $keyXml
      <ComputerName>$(ConvertTo-XmlText $name)</ComputerName>
    </component>
$joinXml
  </settings>
  <settings pass="oobeSystem">
    <component name="Microsoft-Windows-Shell-Setup" processorArchitecture="amd64" publicKeyToken="31bf3856ad364e35" language="neutral" versionScope="nonSxS">
      <RegisteredOwner>$(ConvertTo-XmlText $owner)</RegisteredOwner>
      <RegisteredOrganization>$(ConvertTo-XmlText $org)</RegisteredOrganization>
      $adminXml
    </component>
  </settings>
</unattend>
"@
$parent = Split-Path -Parent $UnattendPath
if ($parent -and -not (Test-Path -LiteralPath $parent)) { New-Item -ItemType Directory -Path $parent | Out-Null }
Set-Content -LiteralPath $UnattendPath -Value $xmlText -Encoding UTF8
Write-JobLog "Wrote $UnattendPath"
if ($UnattendOnly) {
    [pscustomobject]@{ Computer = $env:COMPUTERNAME; Unattend = $UnattendPath; Arguments = $arguments; Action = 'UnattendOnly' }
    return
}
$sysprep = Join-Path $env:SystemRoot 'System32\Sysprep\Sysprep.exe'
Start-Process -FilePath $sysprep -ArgumentList $arguments -Wait
[pscustomobject]@{ Computer = $env:COMPUTERNAME; Unattend = $UnattendPath; Arguments = $arguments; Action = 'Started' }
