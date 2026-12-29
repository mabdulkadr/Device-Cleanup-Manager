<div align="center">

# Device Cleanup Manager

**WPF GUI for safe Active Directory computer cleanup**

أداة WPF لتنظيف حسابات أجهزة Active Directory بأمان: تعطيل أو تفعيل أو حذف جماعي مع تأكيد وقواعد حماية للوحدات التنظيمية.

[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%2B-5391FE?style=for-the-badge&logo=powershell&logoColor=white)](https://learn.microsoft.com/en-us/powershell/)
[![Platform](https://img.shields.io/badge/Platform-Windows-0F172A?style=for-the-badge)](https://www.microsoft.com/windows)
[![License](https://img.shields.io/badge/License-MIT-F59E0B?style=for-the-badge)](LICENSE)
[![CI](https://github.com/mabdulkadr/Device-Cleanup-Manager/actions/workflows/ci.yml/badge.svg)](https://github.com/mabdulkadr/Device-Cleanup-Manager/actions/workflows/ci.yml)

</div>

## Overview

Device Cleanup Manager is a WPF tool for managing Active Directory computer objects. It finds inactive devices using `LastLogonDate` and a configurable Days Inactive value, finds disabled computers where `Enabled = False`, limits a search to one OU (picked from a searchable browser) or the whole domain, reads a list of device names from CSV, and disables, enables, or deletes the selected devices after confirmation and protected-OU checks — with results exportable to CSV and every step shown in a live Message Center.

## Features

- **Search modes** — Inactive Devices by days: compares `LastLogonDate` with a cutoff date, optionally including devices that have no logon timestamp. Disabled Computers: uses the server-side filter `Enabled -eq $false`.
- **OU scope selector** — an LDAP picker with a search box for finding OUs; search the entire domain or one OU.
- **Results dashboard** — a grid with a checkbox on each row and a Select All option. Columns: Computer Name, Enabled, Last Logon Date, Inactive Days, OU Path, Distinguished Name, and Source (Search or CSV).
- **Bulk actions** — Disable / Enable / Delete on checked rows, each protected by a confirmation dialog and protected DN rules; objects under a protected OU or DN are skipped before the action runs.
- **CSV import (bulk list mode)** — import a names-only list (`ComputerName` or `Name` header); imported rows are marked `Source = CSV`, and if the DN is missing the tool looks the device up in AD when the action runs.
- **Export & Message Center** — export results to CSV (ComputerName, Enabled, LastLogonDate, InactiveDays, OUPath, DistinguishedName, Source); a live log at INFO, SUCCESS, WARNING, and ERROR level covers searches, scope changes, imports, exports, action results, and LDAP or RSAT errors.

## Screenshots

![Device Cleanup Manager main window with search modes, results grid, and Message Center](Screenshot.png)

*Main window with the search mode controls, OU scope, results grid, and Message Center.*

## Requirements

| Requirement | Details |
| --- | --- |
| **OS** | Windows 10 / 11 |
| **PowerShell** | Windows PowerShell 5.1 |
| **Domain** | Connectivity to a domain controller is recommended |
| **Elevation** | Run as Administrator when your role requires it |
| **Module** | `ActiveDirectory` (RSAT) |

Install RSAT on Windows 10 or 11:

```powershell
Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0
```

Data & logs:

```text
C:\ProgramData\DeviceCleanupManager\
`-- Logs\
```

## Installation

```powershell
git clone https://github.com/mabdulkadr/Device-Cleanup-Manager.git
```

This repository ships source scripts only. Run `Run-GUI.bat` from File Explorer, or start the `.ps1` file from an elevated PowerShell session. If you need a standalone executable, convert the script with [PSWrap](https://github.com/mabdulkadr/PSWrap) and re-sign the result on your own machine. Prebuilt EXEs are no longer committed.

## Usage

**Option 1 — PowerShell script:**

```powershell
Set-ExecutionPolicy Bypass -Scope Process -Force
.\DeviceCleanupManager.ps1
```

**Option 2 — Batch launcher:** double-click `Run-GUI.bat`.

### Typical workflow

1. Launch the tool
2. Pick a mode: Inactive Devices with a day count, or Disabled Computers
3. Pick the OU scope. Use Browse to search for an OU
4. Click **Run Search**
5. Review the results and check the devices you want to act on
6. Run Disable, Enable, or Delete on the selection
7. Export the results if you need a record

## Examples

CSV import format:

```csv
ComputerName
PC-001
PC-002
LAB-010
```

## Safety

- The tool checks for RSAT before AD work, asks for confirmation on destructive actions, applies protected DN rules, and refreshes the grid safely afterwards.
- Review the protected DN rules before your first Delete run. They are the main safeguard.
- Try a Disable pass on a pilot OU before deleting anything. A disabled account can be re-enabled; a deleted one needs AD Recycle Bin or a restore.
- Delegate only the rights the job needs, such as deleting computer objects in target OUs. Domain Admin is not required.
- Export results before and after each action. The Message Center log records the session.

## Logging & Exit Codes

- The Message Center logs searches, actions, and errors at INFO, SUCCESS, WARNING, and ERROR level; log files are kept under `C:\ProgramData\DeviceCleanupManager\Logs\`.
- Device Cleanup Manager is a GUI tool: it runs until the window is closed; action outcomes are shown per device in the results grid and can be exported to CSV.

## Inactivity Logic

The tool runs `Get-ADComputer ... -Properties LastLogonDate`. That value comes from the replicated `lastLogonTimestamp`:

- It works for cleanup reports and for finding stale objects.
- It is not a live "last logon across all DCs" figure. A recently active device can appear behind by up to the replication tolerance.

## Troubleshooting

| Symptom | Likely Cause | Fix |
| --- | --- | --- |
| OU list doesn't load | No domain connection or no LDAP access | Check domain connectivity and firewall rules |
| "RSAT module not found" | ActiveDirectory module missing | Install RSAT with `Add-WindowsCapability` (see Requirements) |
| Search returns no results | Day count too low or wrong OU scope | Raise Days Inactive or select Entire Domain |
| Delete or Disable fails | Protected DN rule or insufficient rights | Check protected OUs and delegated AD permissions |
| CSV import shows empty | Wrong column header | Use `ComputerName` or `Name` |

## Project Structure

```text
Device-Cleanup-Manager/
|
|-- DeviceCleanupManager.ps1   # WPF application source
|-- Run-GUI.bat                # Double-click launcher
|-- Screenshot.png             # Documentation screenshot
|-- LICENSE
`-- README.md
```

## Changelog

See [CHANGELOG.md](CHANGELOG.md). Latest: documentation standardised to the unified layout (2026-12-29).

## Contributing

Contributions are welcome — see [CONTRIBUTING.md](CONTRIBUTING.md). Report issues at [github.com/mabdulkadr/Device-Cleanup-Manager/issues](https://github.com/mabdulkadr/Device-Cleanup-Manager/issues).

## License

This project is licensed under the [MIT License](LICENSE).

## Author

**Mohammad Abdelkader Omar** — [momar.tech](https://www.momar.tech/) · Tool page: [Device Cleanup Manager on momar.tech](https://www.momar.tech/p/device-cleanup-manager-tool.html) · GitHub: [@mabdulkadr](https://github.com/mabdulkadr)

---

## Disclaimer

This tool is provided as-is with no warranty of any kind. Test generated tools in a staging environment before deploying to production. The authors assume no liability for any damage or data loss resulting from their use.

<div align="center">

**If this tool saves you time, star the repo — it helps others find it.**

[![Buy Me A Coffee](https://img.shields.io/badge/Buy%20Me%20A%20Coffee-FFDD00?style=for-the-badge&logo=buy-me-a-coffee&logoColor=black)](https://www.buymeacoffee.com/mabdulkadrx)

Built with [**PowerShell Enterprise Admin**](https://github.com/mabdulkadr/powershell-enterprise-admin)

</div>
