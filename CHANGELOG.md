# Changelog

Dates are the lab runs from the blog posts.

## Unreleased

### Changed: certificate check is on by default

- All twelve Prism Central v4 scripts now check the Prism Central certificate. Before, they accepted any certificate on every run, on Windows PowerShell 5.1 and on PowerShell 7. They also sent the Basic auth header over that connection. Someone who could intercept the traffic could read the credentials.
- New switch `-SkipCertificateCheck` turns the old behaviour back on for a lab with a self-signed certificate. The script prints a warning when it's set.
- This breaks existing lab runs against a self-signed certificate. Add `-SkipCertificateCheck`, or trust the certificate with `GetPrismCertificate_2026.ps1`.
- Tested on PowerShell 7.4 against a local HTTPS server with a self-signed certificate: rejected by default, accepted with the switch. Windows PowerShell 5.1 wasn't run.

- `PCv4_Create-VM.ps1`: the two help examples now call the script by its file name, `PCv4_Create-VM.ps1`, instead of `NTNX-Create-VM-v4.ps1`. Help text only; no code changed.

### Changed (test runs 21 Dec 2026)

- `windows/New-PrintersFromCsv_2026.ps1`: `-Create` now compares an existing printer with the CSV row. Same port, driver and address is `Skipped`. A different port, driver or address is `Mismatch`, with a warning that names the difference. The printer is not changed. Before, any printer with a matching name was reported as `Skipped`, and the row showed the port from the CSV, not the one on the print server.
- A new printer is not created when its port name already exists with a different address. The row is `PortMismatch`. Before, the printer was created on the existing port.
- The result rows have four more columns: `Address`, `ExistingPort`, `ExistingDriver` and `ExistingAddress`. PowerShell shows eight columns as a list; pipe to `Format-Table` or `Export-Csv` for a table.
- A port the script added is removed again when its printer can't be created. A port that was there before the run is never removed.
- Printer and port names are matched without regard to case. Both checks run before the `-WhatIf` gate, so a dry run reports them.
- Tested on PowerShell 7.4 on Linux against mock `PrintManagement` functions: match, port, driver and address mismatch, port mismatch, create, two failure paths, port cleanup, a duplicate row, `-WhatIf` and an export fed back into `-Create`. Also run on Windows 11 with Windows PowerShell 5.1 on 21 Dec 2026. First a `-WhatIf` pass over the local printers: an export fed back in was `Skipped`, a changed port and a changed driver were `Mismatch`, and a new printer on an existing port with another address was `PortMismatch`. Then elevated, for real: a test printer created on a new TCP/IP port, a rerun (`Skipped`), a different address in the CSV (`Mismatch`), a second printer on that port with another address (`PortMismatch`) and a row with a missing driver (`Failed`, its new port removed again). The test printer and port were removed afterwards. Not yet run against a remote print server.

- `cloud/Measure-LogonStorm.ps1`: Collect now writes counter values to the CSV with a decimal point, whatever the Windows culture. Before, `Export-Csv` wrote them in the current culture, so under nl-NL `12.345678` became `12,345678`, and Analyze read it back as `12345678`. Time stamps already used the invariant culture. The script version stays 1.0; CSV files written before the fix on a decimal-comma system have to be collected again. Tested on a Windows PC under nl-NL on 21 Dec 2026: a short Collect wrote values with a decimal point and Analyze read them correctly.

### Added (test runs 15 Dec 2026)

- `cloud/Measure-LogonStorm.ps1` 1.0: samples host CPU and the SMB Client Shares counters for the profile share during a sign-in window, then compares a peak window (95th percentile) with a steady window (median) and reports the ratio. Share IOPS are summed across hosts and latency is weighted by IOPS. New script, written for the logon storm field note. Tested on GitHub-hosted Windows Server runners on Windows PowerShell 5.1 and PowerShell 7 (Collect against a local SMB share, CSV append, two `-ComputerName` entries, date and time-of-day windows) and Analyze on PowerShell 7 on Linux; Analyze maths checked against a synthetic CSV with known answers. Windows doesn't count SMB traffic to its own shares, so real share IOPS and latency haven't been measured yet; not yet run on an AVD session host or against Azure Files.

### Added (test runs 12 Dec 2026)

- `cloud/Get-SessionSilicon.ps1` 0.9.3: records the CPU and GPU a Windows session landed on and summarises the spread per VM size. New script, written for the Cloud Desktop Lottery posts. Tested on Windows 11 on Nutanix AHV, on 20 GitHub-hosted Windows Server 2022 and 2025 runners on Azure, and on 8 Windows Server 2025 instances on Amazon EC2 through Systems Manager Run Command, on Windows PowerShell 5.1 and PowerShell 7. Not yet run on an AVD session host or a Windows 365 Cloud PC.
- `cloud/Measure-SessionSilicon.ps1` 0.1.0: a short CPU benchmark (Deflate, sort and, when 7-Zip is installed, the 7-Zip benchmark) that reports medians per VM size and CPU, so the draws from Get-SessionSilicon.ps1 can be compared on speed. New script, written for the same post. Tested on 20 GitHub-hosted Windows runners on Azure and on 51 fresh Windows Server 2022 VMs on Azure (D4s_v5, D4s_v6, E4s_v5, D4as_v5 and D4as_v6) through Run Command, on Windows PowerShell 5.1. Summarize mode tested on PowerShell 7 on Linux. Not yet run on an AVD session host or a Windows 365 Cloud PC.

### Added (lab runs 7 Dec 2026)

- `citrix/PCv4_PvsOnAhv.ps1`: replaces the 2015 and 2019 PVS on AHV scripts. Names clones from a prefix such as `pvs-###`, reads each clone's MAC and passes it to `New-PvsDevice`. Cloning and MAC read tested; the Citrix Provisioning snap-in wasn't available, so registration was printed, not run.
- `citrix/PCv4_ProtectDesktops.ps1`: replaces `XD_PD_v1.ps1` (2017). A category plus a local protection policy instead of a Protection Domain. Name path tested; with `-CatalogName` and no broker snap-in it stops before Prism, which was tested. The catalog lookup itself wasn't run.
- `citrix/Get-vCenterCertificate_2026.ps1`: replaces `XD_GetSSLCert_v1.0.ps1` (2015). LocalMachine store by default; connects by name when it resolves. No vCenter in the lab: tested against Prism Central's certificate, imported into CurrentUser and removed.
- `nutanix/GetPrismCertificate_2026.ps1`: replaces `NTNX-PRISM-GetSSLCert.ps1` (2015). Not a v4 API script. Imported into CurrentUser and removed; the hosts edit ran as `-WhatIf`.
- `windows/SysprepGuest_2026.ps1`: replaces `RunSysPrep.ps1` (2015). Computer name, owner and domain join in the unattend file; `/reboot` by default. The unattend file was written and checked; sysprep wasn't started.
- `windows/New-PrintersFromCsv_2026.ps1`: replaces the 2013 export and the RES Automation Manager tasks. Export, create from the exported file, and one printer created and removed were tested.

### Changed

- `windows/Get-InstalledWindowsUpdates_2026.ps1`: `-Append` adds rows to an existing CSV, like the 2011 line did, and `-ComputerName` queries another computer. Two appends tested 7 Dec 2026.

## 2026.12 (first release in this repo)

First time these scripts are on GitHub. Until now they were only in the blog posts.

### Nutanix, rewritten for the Prism Central v4 API

- `PCv4_Create-VM.ps1`: replaces the 2016 create-VM script. Tested 2 Dec 2026.
- `PCv4_CreateVM-GPU.ps1`: replaces `CreateVM_InclGPU.ps1` (2019). Tested 2 Dec 2026. On 7 Dec `$profile` was renamed to `$vmProfile` (it shadowed PowerShell's automatic variable); that change was not rerun in the lab.
- `PCv4_AddNicToVM.ps1`: replaces `AddNicToVM_v1.ps1` (2019). Tested 2 Dec 2026.
- `PCv4_AddIsoToVM.ps1`: replaces `AddISOToExistingVMwithWildCard.ps1` (2019). Tested 4 Dec 2026.
- `PCv4_GPU-Inventory.ps1`: replaces `Find_VMwGPUv2.ps1` (2019). Tested 2 Dec 2026.
- `PCv4_VM-Inventory.ps1`: replaces `nutanix_inventory.ps1` (2017 to 2019). AHV VMs only. No working set size columns. Counts CD-ROMs instead of naming the ISO. Tested 2 Dec 2026.
- `PCv4_VM-Check.ps1`: replaces the 2019 power settings check. Tested 2 Dec 2026.
- `PCv4_Documentation.ps1`: replaces `Nutanix_Documentation_Script_v5.0_PC_API.ps1` (May 2026). Collects through v4. Recovery plans fall back to the legacy list when the v4 list is empty. Tested 3 Dec 2026. On 7 Dec `Get-WmiObject` was replaced by `Get-CimInstance` for the OS name; that change was not rerun in the lab.

### Citrix on Nutanix

- `PCv4_DesktopUtilization.ps1`: replaces `desktop_ultil_v1.ps1` (2017). Looks only at assigned desktops. Moves an idle desktop one step per run: mail, maintenance mode, then removal only with `-RemoveMachines`. Mails through Microsoft Graph instead of Send-MailMessage. AHV report tested 2 Dec 2026.
- `PCv4_AddPersistentDisk.ps1`: replaces both 2019 persistent disk scripts, including the in-guest step. Tested 4 Dec 2026.

### Windows

- `Change-CdromDriveLetter_2026.ps1`: replaces the 2011 script. Tested 4 Dec 2026.
- `Get-InstalledWindowsUpdates_2026.ps1`: replaces the 2011 script. Uses Get-CimInstance. Tested 4 Dec 2026.
- `Add-MDTComputer_2026.ps1`: replaces `AddToMDTv0.1.ps1` (2011). Tested 4 Dec 2026.

### Data

- `data/cloud-desktop-hardware.csv`: the table data behind the [cloud desktop hardware reference](https://blog.myvirtualvision.com/cloud-desktop-hardware/). Updated each quarter. Each row has its own source and check date.

### Fixes since the blog versions

These two changes are in the repo copies only. The blog posts still carry the versions from the lab runs. Kees accepted both as working on 7 Dec 2026 without a Prism Central run. Report problems as a GitHub issue.

- `PCv4_Documentation.ps1`: reads the OS name with `Get-CimInstance -ClassName Win32_OperatingSystem` instead of `Get-WmiObject`. PowerShell 7 doesn't have Get-WmiObject. Same class, same `Caption` property.
- `PCv4_CreateVM-GPU.ps1`: the GPU profile variable is now `$vmProfile` instead of `$profile`, which is PowerShell's automatic `$PROFILE` variable. Renamed in all nine places it's used. Nothing else changed.

### Known issues

- `PCv4_Documentation.ps1` contains non-ASCII characters. It's saved as UTF-8 with a BOM so Windows PowerShell 5.1 reads it correctly. Keep that encoding when you edit it.
