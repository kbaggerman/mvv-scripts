# My Virtual Vision scripts

These are the PowerShell scripts from my blog, [My Virtual Vision](https://blog.myvirtualvision.com/scripts/), in one place. Each script is a single file. There's nothing to dot-source and no Nutanix module to install.

The Nutanix scripts use the Prism Central v4 API. They replace my 2016 to 2019 scripts, which need the Nutanix cmdlets snap-in and the legacy APIs. Nutanix lists the AOS and Prism Central releases targeted for Q2 CY2027 as the last to support those APIs.

Full disclosure: I work for Nutanix. These are my own scripts, not a Nutanix product, and Nutanix doesn't support them. Test them in your own environment before you rely on them.

## Scripts

Status: **Current** means I ran it against my lab in the month shown. **Caveat** means it runs, with a known limit.

### Nutanix AHV and Prism Central v4

| Script | What it does | Status | Blog post |
| --- | --- | --- | --- |
| [PCv4_Create-VM.ps1](nutanix/PCv4_Create-VM.ps1) | Creates an AHV VM: blank, image or cloned disk, ISO, extra disks, fixed IP | Current, Dec 2026 | [Creating a new VM using PowerShell](https://blog.myvirtualvision.com/2016/01/13/nutanix-ahv-creating-a-new-vm-using-powershell/) |
| [PCv4_CreateVM-GPU.ps1](nutanix/PCv4_CreateVM-GPU.ps1) | Lists GPU profiles, or creates a VM with one | Current, Dec 2026 | [Creating a VM with a vGPU profile](https://blog.myvirtualvision.com/2019/03/01/creating-a-vm-incl-a-vgpu-profile-on-ahv-with-powershell/) |
| [PCv4_AddNicToVM.ps1](nutanix/PCv4_AddNicToVM.ps1) | Adds a VirtIO NIC to one or more VMs; the name takes wildcards | Current, Dec 2026 | [Add a NIC to an AHV VM](https://blog.myvirtualvision.com/2019/03/25/how-to-add-a-nic-via-powershell-to-an-ahv-hosted-vm/) |
| [PCv4_AddIsoToVM.ps1](nutanix/PCv4_AddIsoToVM.ps1) | Adds a CD-ROM drive and mounts an ISO | Current, Dec 2026 | [Add a CD-ROM and mount an ISO](https://blog.myvirtualvision.com/2019/03/27/how-to-add-a-cd-rom-drive-and-mount-an-iso-file-via-powershell-to-an-ahv-hosted-vm/) |
| [PCv4_GPU-Inventory.ps1](nutanix/PCv4_GPU-Inventory.ps1) | Exports GPU profiles and the VMs that have a GPU to CSV | Current, Dec 2026 | [Reporting vGPU enabled VMs](https://blog.myvirtualvision.com/2019/03/13/reporting-vgpu-enabled-vms-on-ahv/) |
| [PCv4_VM-Inventory.ps1](nutanix/PCv4_VM-Inventory.ps1) | Exports VMs, hosts and containers to CSV and HTML, with CPU ready | Caveat: AHV VMs only, fewer columns than 2019 | [VM reporting script](https://blog.myvirtualvision.com/2019/07/03/vm-reporting-script-for-with-powershell/) |
| [PCv4_VM-Check.ps1](nutanix/PCv4_VM-Check.ps1) | Runs per-VM checks to CSV; `-GuestCheck` reads the power scheme | Current, Dec 2026 | [Checking power settings on VMs](https://blog.myvirtualvision.com/2019/09/11/checking-power-settings-on-vms-using-powershell/) |
| [PCv4_Documentation.ps1](nutanix/PCv4_Documentation.ps1) | Writes a Word or PDF report of Prism Central with seven diagrams, plus JSON and mail | Caveat: recovery plans fall back to the legacy API | [Nutanix Documentation Script v5.0](https://blog.myvirtualvision.com/2026/05/15/nutanix-documentation-script-v5-0-visual-reports-brand-templates-seven-diagrams/) |
| [GetPrismCertificate_2026.ps1](nutanix/GetPrismCertificate_2026.ps1) | Reads the certificate Prism presents and can trust it on this computer; adds a hosts line only when the name doesn't resolve | Current, Dec 2026 | [Prism SSL certificate](https://blog.myvirtualvision.com/2015/07/29/nutanix-prism-ssl-certificate-posh-script/) |

### Citrix on Nutanix

| Script | What it does | Status | Blog post |
| --- | --- | --- | --- |
| [PCv4_DesktopUtilization.ps1](citrix/PCv4_DesktopUtilization.ps1) | Warns users of idle assigned desktops, then reclaims them one step per run; AHV idle report | Caveat: the Citrix part needs Windows PowerShell 5.1 | [Making sure your Citrix desktops are utilized v2](https://blog.myvirtualvision.com/2017/09/06/making-sure-your-citrix-desktops-are-utilized-with-powershell/) |
| [PCv4_AddPersistentDisk.ps1](citrix/PCv4_AddPersistentDisk.ps1) | Adds a persistent disk to Citrix MCS VMs; `-InitializeGuest` prepares it inside Windows | Current, Dec 2026 | [Adding a persistent disk v2](https://blog.myvirtualvision.com/2019/11/19/nutanix-ahv-and-citrix-mcs-adding-a-persistent-disk-via-powershell-v2/) |
| [PCv4_PvsOnAhv.ps1](citrix/PCv4_PvsOnAhv.ps1) | Clones AHV VMs from a template by name or prefix and registers each one in Citrix Provisioning with its MAC | Caveat: the Citrix Provisioning step hasn't run in my lab | [Automating Citrix PVS on AHV v2](https://blog.myvirtualvision.com/2019/03/05/automating-citrix-pvs-on-nutanix-ahv-with-posh-v2/) |
| [PCv4_ProtectDesktops.ps1](citrix/PCv4_ProtectDesktops.ps1) | Tags VMs, by name or from a Citrix catalog, with a category and attaches a local protection policy | Caveat: the Citrix catalog path hasn't run in my lab | [Protecting your Citrix desktops](https://blog.myvirtualvision.com/2017/08/04/protecting-desktops-using-powershell/) |
| [Get-vCenterCertificate_2026.ps1](citrix/Get-vCenterCertificate_2026.ps1) | Trusts the vCenter certificate on a Citrix Delivery Controller, by name when it resolves | Caveat: tested against Prism Central, not a vCenter | [vCenter SSL certificate and XenDesktop](https://blog.myvirtualvision.com/2015/02/17/vcenter-ssl-certificate-and-xendesktop-posh-script/) |

### Cloud desktops

| Script | What it does | Status | Blog post |
| --- | --- | --- | --- |
| [Get-SessionSilicon.ps1](cloud/Get-SessionSilicon.ps1) | Records the CPU and GPU a Windows session landed on, then shows the spread per VM size across a host pool | Current, Dec 2026 | Read your ticket (coming soon) |
| [Measure-SessionSilicon.ps1](cloud/Measure-SessionSilicon.ps1) | Runs a short CPU benchmark inside a session, so CPU draws can be compared on speed as well as on name; summarises per VM size and CPU | Current, Dec 2026 | Read your ticket (coming soon) |
| [Measure-LogonStorm.ps1](cloud/Measure-LogonStorm.ps1) | Samples host CPU and profile share IOPS and latency across a sign-in window, then reports your own peak-to-steady ratio | Caveat: tested on GitHub-hosted runners; real share IOPS not yet measured on session hosts | [Measure your own logon storm](https://blog.myvirtualvision.com/2026/12/22/measure-your-own-logon-storm-powershell/) |

### Windows

| Script | What it does | Status | Blog post |
| --- | --- | --- | --- |
| [Change-CdromDriveLetter_2026.ps1](windows/Change-CdromDriveLetter_2026.ps1) | Moves the CD-ROM drive to a letter you choose | Current, Dec 2026 | [Change CD-ROM drive letter](https://blog.myvirtualvision.com/2011/02/05/change-cdrom-drive-letter-with-powershell/) |
| [Get-InstalledWindowsUpdates_2026.ps1](windows/Get-InstalledWindowsUpdates_2026.ps1) | Lists installed updates with date and installer, optional CSV; `-Append` collects several computers in one file | Current, Dec 2026 | [List installed Windows updates](https://blog.myvirtualvision.com/2011/09/08/script-create-a-list-of-windows-updates-installed/) |
| [Add-MDTComputer_2026.ps1](windows/Add-MDTComputer_2026.ps1) | Collects this computer's identity and can register it in an MDT database | Current, Dec 2026 | [Add computers to the MDT database](https://blog.myvirtualvision.com/2011/02/12/add-a-machine-to-mdt-database-with-res-automation-manager-and-powershell/) |
| [SysprepGuest_2026.ps1](windows/SysprepGuest_2026.ps1) | Writes an unattend file (name, owner, domain join) and runs sysprep, rebooting by default | Caveat: only the unattend file was tested; sysprep itself wasn't started | [Mass sysprep your Windows VMs](https://blog.myvirtualvision.com/2015/10/15/mass-sysprep-your-windows-vms-for-nutanix-ahv/) |
| [New-PrintersFromCsv_2026.ps1](windows/New-PrintersFromCsv_2026.ps1) | Exports printers from a print server to CSV and creates them on another. Existing printers are left alone and reported as Skipped or, when port, driver or address differ, as Mismatch | Current, Dec 2026 | [Create printers from CSV](https://blog.myvirtualvision.com/2013/01/03/using-res-automation-manager-to-create-printers-from-csv/) |

## Requirements

| Script | PowerShell | Also needs |
| --- | --- | --- |
| Nutanix scripts (`nutanix/`) | Windows PowerShell 5.1 or PowerShell 7 | Prism Central with the v4 APIs (v4.0 to v4.3), port 9440 |
| PCv4_VM-Inventory.ps1 | 5.1 or 7 | PSWriteHTML, optional, for the tabbed HTML file |
| PCv4_VM-Check.ps1 | 5.1 or 7 | PowerShell remoting to the VMs for `-GuestCheck` |
| PCv4_Documentation.ps1 | Windows PowerShell 5.1, or PowerShell 7 on Windows | A local Microsoft Word install for Word or PDF output. My lab runs used 5.1 |
| PCv4_DesktopUtilization.ps1 | 5.1 for the Citrix part | Citrix PowerShell snap-in, ActiveDirectory module, Microsoft.Graph.Authentication and Microsoft.Graph.Users.Actions for mail |
| PCv4_AddPersistentDisk.ps1 | 5.1 or 7 | Run `-InitializeGuest` inside the Windows VM |
| Add-MDTComputer_2026.ps1 | 5.1 or 7 | The MDTDB.psm1 module and SQL access, only to register |
| PCv4_PvsOnAhv.ps1 | 5.1 for the Citrix part | Citrix Provisioning PowerShell snap-in to register the clones |
| PCv4_ProtectDesktops.ps1 | 5.1 for `-CatalogName` | Citrix broker snap-in, only with `-CatalogName` |
| GetPrismCertificate_2026.ps1, Get-vCenterCertificate_2026.ps1 | 5.1 or 7 | An elevated session for the default LocalMachine store or a hosts-file edit. They don't use the v4 API |
| SysprepGuest_2026.ps1, New-PrintersFromCsv_2026.ps1 | 5.1 or 7 | Run elevated. The printer script needs the PrintManagement module |
| Get-SessionSilicon.ps1 | 5.1 or 7. `-Summarize` also runs on PowerShell 7 for macOS and Linux | `nvidia-smi`, optional, for GPU frame buffer size |
| Measure-SessionSilicon.ps1 | 5.1 or 7. `-Summarize` also runs on PowerShell 7 for macOS and Linux | 7-Zip, optional, for the 7-Zip tests. It keeps a core busy for one to three minutes, so don't run it on hosts with users on them |
| Measure-LogonStorm.ps1 | 5.1 or 7. `-Analyze` also runs on PowerShell 7 for macOS and Linux | English counter names for Collect, and the access `Get-Counter -ComputerName` needs on each session host |
| Other Windows scripts | 5.1 or 7 | Nothing else |

## How to run

Download the script, unblock it, and run it with `-WhatIf` first if it changes something:

```powershell
Unblock-File .\PCv4_AddNicToVM.ps1
$secure = Read-Host -AsSecureString 'Prism Central password'
.\PCv4_AddNicToVM.ps1 -PrismCentral pc.corp.local -UserName svc -Password $secure -Name 'app*' -SubnetName VLAN68 -WhatIf
```

In a lab where Prism Central has a self-signed certificate, add `-SkipCertificateCheck`. The script then accepts any certificate and prints a warning:

```powershell
.\PCv4_AddNicToVM.ps1 -PrismCentral pc.lab.local -UserName svc -Password $secure -Name 'app*' -SubnetName VLAN68 -WhatIf -SkipCertificateCheck
```

Every script has comment-based help, so `Get-Help .\<script>.ps1 -Full` shows all parameters and examples.

A few things the Nutanix scripts have in common:

- **One file each.** Each script carries its own small Prism Central client.
- **Version probe.** Each script asks Prism Central which v4 version each API namespace serves and uses the newest one it finds.
- **Retries.** A call that returns HTTP 429 or a 5xx error is retried. Calls that change something wait for the v4 task to finish.
- **Old parameter names.** The scripts that replace the 2016 to 2019 versions still accept `-nxIP`, `-nxUser` and `-nxPassword` as aliases.
- **Password as string or SecureString.** Use `Read-Host -AsSecureString`. The documentation script takes a `-Credential` object instead.
- **Certificates.** The scripts check the certificate Prism Central presents. With a self-signed lab certificate, add `-SkipCertificateCheck`. The script then accepts any certificate and prints a warning. Better: trust the Prism certificate with [GetPrismCertificate_2026.ps1](nutanix/GetPrismCertificate_2026.ps1) and leave the check on.
- **Accounts.** Use a service account with only the rights the script needs, not the built-in admin account.

## Older versions

The 2011 to 2019 versions stay in their blog posts, under the second tab of each code block. I keep them for reference only. Don't run them against a current cluster.

## Checks

Every push runs [PSScriptAnalyzer](https://github.com/PowerShell/PSScriptAnalyzer) with the settings in [PSScriptAnalyzerSettings.psd1](PSScriptAnalyzerSettings.psd1). The build fails on errors and parse errors. It reports warnings without failing.

## Feedback

Found a bug or want a script for the next batch? Open an issue here, or leave a comment on the blog post.

## Licence

MIT. See [LICENSE](LICENSE).

## Data

`data/cloud-desktop-hardware.csv` is the table data behind the [cloud desktop hardware reference](https://blog.myvirtualvision.com/cloud-desktop-hardware/). It is updated each quarter, in the second week of February, May, August and November. Each row has its own source and check date.
