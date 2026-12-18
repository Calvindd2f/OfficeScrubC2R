# OfficeScrubC2R

[![CI](https://github.com/Calvindd2f/OfficeScrubC2R/actions/workflows/ci.yml/badge.svg)](https://github.com/Calvindd2f/OfficeScrubC2R/actions/workflows/ci.yml)
[![PowerShell Gallery Version](https://img.shields.io/powershellgallery/v/OfficeScrubC2R?label=PSGallery&logo=powershell&color=0078D4)](https://www.powershellgallery.com/packages/OfficeScrubC2R)
[![PowerShell Gallery Downloads](https://img.shields.io/powershellgallery/dt/OfficeScrubC2R?label=Downloads&logo=powershell&color=2EA44F)](https://www.powershellgallery.com/packages/OfficeScrubC2R)
[![PowerShell](https://img.shields.io/badge/PowerShell-5.1%20%7C%207%2B-5391FE?logo=powershell&logoColor=white)](https://learn.microsoft.com/powershell/)
[![Platform](https://img.shields.io/badge/Platform-Windows%2010%20%7C%2011-0078D6?logo=windows&logoColor=white)](#requirements)
[![.NET](https://img.shields.io/badge/.NET-netstandard2.0%20%7C%20SDK%208.0%2B-512BD4?logo=dotnet&logoColor=white)](docs/BUILD.md)
[![License: LGPL v2.1](https://img.shields.io/badge/License-LGPL--2.1-blue.svg)](LICENSE)

**A fast, hardened binary PowerShell module for inspecting, planning, and scrubbing Microsoft Office Click-to-Run (C2R) installations on Windows.**

Built in C# (`netstandard2.0`) as a modern successor to Microsoft's legacy 3,800-line `OffScrubC2R.vbs`, OfficeScrubC2R v3 replaces slow VBScript COM/WMI loops with strongly typed binary cmdlets, explicit 32-bit/64-bit registry views, dry-run planning, and structured operation telemetry.

> [!WARNING]
> `Invoke-OfficeScrubC2R` is **destructive** outside `-PlanOnly` and `-WhatIf`. It terminates Office processes, deletes Click-to-Run services, scheduled tasks, registry keys, installation folders, local Teams/Copilot packages, and current-user licensing caches. Always preview with `-PlanOnly` or `-WhatIf` first, and run from an **elevated (Administrator)** PowerShell session.

---

## Quick start

### Install from PowerShell Gallery

```powershell
Install-Module -Name OfficeScrubC2R -Scope CurrentUser -Force
Import-Module OfficeScrubC2R -Force
```

### Build and import from source

```powershell
.\build.ps1 -Clean
Import-Module .\OfficeScrubC2R.psd1 -Force
```

### Inspect, preview, and scrub

```powershell
# 1. Inspect installed Click-to-Run products (non-destructive)
Get-InstalledOfficeProducts

# 2. Check elevation, running processes, services, and package paths (non-destructive)
Test-OfficeC2RState

# 3. Preview planned cleanup actions without changing the system
Invoke-OfficeScrubC2R -PlanOnly
Invoke-OfficeScrubC2R -WhatIf

# 4. Run guarded destructive cleanup (requires an elevated PowerShell session)
$result = Invoke-OfficeScrubC2R -Confirm:$false
$result.ExecutedOperations | Format-Table Step, Action, Status, Target -AutoSize
```

---

## Requirements

| Requirement | Minimum version | Notes |
| --- | --- | --- |
| Operating system | Windows 10 / Windows 11 | Windows 7 SP1 is no longer supported in v3. |
| PowerShell | Windows PowerShell 5.1 or PowerShell 7+ | Supports both `Desktop` and `Core` editions. |
| Runtime (Windows PowerShell 5.1) | .NET Framework 4.7.2+ | Required by the `netstandard2.0` binary module. |
| Build toolchain (from source) | .NET SDK 8.0+ | Required only when building or running xUnit tests. |
| Privileges | Administrator | Required for destructive `Invoke-OfficeScrubC2R` runs; read-only inspection works unprivileged. |

---

## Command reference

OfficeScrubC2R v3 exposes three binary PowerShell cmdlets:

| Command | Purpose | Modifies system |
| --- | --- | --- |
| `Get-InstalledOfficeProducts` | Enumerates Office C2R products from Click-to-Run configuration and Uninstall registry keys across explicit 64-bit and 32-bit registry views. | No |
| `Test-OfficeC2RState` | Collects elevation/SYSTEM identity, OS architecture, installed products, package paths, running Office processes, C2R services, pending reboot deletes, and preflight issues. | No |
| `Invoke-OfficeScrubC2R` | Plans (`-PlanOnly` / `-WhatIf`) or executes guarded Office Click-to-Run cleanup and returns a structured `ScrubPlan` with per-operation results. | Only when run elevated without `-PlanOnly` / `-WhatIf` |

### `Invoke-OfficeScrubC2R` parameters

| Parameter | Type | Description |
| --- | --- | --- |
| `-PlanOnly` | `Switch` | Returns the planned cleanup steps without executing any destructive operations. |
| `-WhatIf` | `Switch` | Exercises PowerShell `ShouldProcess` and returns the planning-only `ScrubPlan` (`ExecutionStatus = "WhatIf"`). |
| `-Confirm` | `Switch` | Standard PowerShell high-impact confirmation (`ConfirmImpact = High`). Pass `-Confirm:$false` or `-Force` for non-interactive runs. |
| `-Force` | `Switch` | Bypasses interactive confirmation prompts (honored alongside v2 compatibility; still respects `-WhatIf` and elevation checks). |
| `-KeepLicense` | `Switch` | Preserves current-user Office licensing caches during cleanup. |
| `-KeepTeams` | `Switch` | Preserves Microsoft Teams AppX/MSIX packages, machine-wide installer, and profile remnants. |
| `-KeepCopilot` | `Switch` | Preserves the local Microsoft Copilot AppX/provisioned package. |
| `-Quiet` | `Switch` | Legacy v2 compatibility switch (accepted without parameter-binding errors). |
| `-RemoveAll` | `Switch` | Legacy v2 compatibility switch (accepted without parameter-binding errors). |
| `-PassThru` | `Switch` | Accepted for pipeline compatibility; `Invoke-OfficeScrubC2R` returns a `ScrubPlan` object. |

---

## Common tasks

### Auditing installed Office products

```powershell
Get-InstalledOfficeProducts | Format-Table ProductId, DisplayName, DisplayVersion, Architecture, Source -AutoSize
```

### Checking elevation and preflight state

```powershell
$state = Test-OfficeC2RState
$state | Format-List IsElevated, IsSystem, Is64BitOperatingSystem, ClickToRunServices, RunningOfficeProcesses, PackagePaths
```

If you attempt destructive execution from a non-elevated session, `Invoke-OfficeScrubC2R` fails fast with the stable error ID `OfficeScrubC2R.AdminRequired` instead of partially modifying the system.

### Running an unattended scrub while keeping licenses or companion apps

```powershell
# Full scrub without confirmation prompts
Invoke-OfficeScrubC2R -Force

# Keep current-user Office licenses for faster reactivation
Invoke-OfficeScrubC2R -KeepLicense -Confirm:$false

# Keep Microsoft Teams and Copilot local apps
Invoke-OfficeScrubC2R -KeepTeams -KeepCopilot -Confirm:$false
```

### Inspecting cleanup results and reboot-scheduled deletes

```powershell
$result = Invoke-OfficeScrubC2R -Force

# Summary status
$result | Format-List ExecutionStatus, Message, CreatedAt

# Review any failed or reboot-scheduled operations
$result.ExecutedOperations |
    Where-Object Status -in 'Failed', 'Blocked', 'ScheduledForReboot' |
    Format-Table Step, Action, Status, Target, Message -AutoSize
```

---

## What gets cleaned

During an elevated run, `CleanupExecutor` executes the following stages in order and records an `OperationResult` for every target:

1. **Preflight** — Validates Administrator elevation (blocks with `OfficeScrubC2R.AdminRequired` if not elevated).
2. **Processes** — Terminates running Office and Click-to-Run processes (e.g., `WINWORD`, `EXCEL`, `OfficeClickToRun`, `AppVShNotify`).
3. **Scheduled tasks** — Removes Office Click-to-Run, telemetry, inventory, and subscription maintenance tasks.
4. **Services** — Stops and deletes Click-to-Run services (`ClickToRunSvc`, `OfficeClickToRun`, `OfficeSvc`).
5. **Companion apps** — Removes local Microsoft Teams (AppX/MSIX, provisioned packages, classic machine-wide installer, per-profile remnants) and local Microsoft Copilot packages unless `-KeepTeams` or `-KeepCopilot` is specified. Cloud/tenant Microsoft 365 Copilot licenses and policies are never touched.
6. **Multi-user registry (`LoadUsersReg`) & C2R registry** — Temporarily mounts unloaded local user `NTUSER.DAT` hives (and always unloads them afterward), then deletes C2R keys, per-user Office/Registration keys, shell extension approvals, CLSIDs, and scoped installer/Run values across explicit `RegistryView.Registry64` and `RegistryView.Registry32` views.
7. **COM TypeLib (`RegWipeTypeLib`)** — Removes dangling Office COM TypeLib version registrations under `HKLM\SOFTWARE\Classes\TypeLib` whose referenced binaries no longer exist (preserving any registration whose target file is still present).
8. **Files** — Deletes detected and known Click-to-Run package directories, falling back to `MoveFileEx` (`MOVEFILE_DELAY_UNTIL_REBOOT`) when files are locked.
9. **Shortcuts & Taskband (`CleanShortcuts` / `UnPin` / `ClearTaskBand`)** — Unpins and removes orphaned Office shortcuts from Start Menu, Desktop, and User Pinned folders across user profiles, and clears `Explorer\Taskband` pin state when Office shortcuts are removed.
10. **Licensing (`CleanOSPP` + multi-profile `ClearVNextLicCache`)** — Uninstalls Office SPP/OSPP product keys (`0ff1ce15-a989-479d-af46-f275c6370663`) and clears vNext licensing caches across all local user profiles unless `-KeepLicense` is specified.

In real-world end-to-end testing on Windows 11 with Microsoft 365 Apps for enterprise installed (see [ISSUE8.log.md](ISSUE8.log.md)), full detection, preflight, and scrub completed in **~15.7 seconds**.

---

## Structured output types

| Type | Returned by | Key properties |
| --- | --- | --- |
| `OfficeScrubC2R.OfficeProductInfo` | `Get-InstalledOfficeProducts` | `ProductId`, `DisplayName`, `DisplayVersion`, `Architecture`, `Source`, `RegistryHive`, `RegistryView`, `RegistryPath`, `UninstallString`, `IsClickToRun` |
| `OfficeScrubC2R.OfficeC2RState` | `Test-OfficeC2RState` | `IsElevated`, `IsSystem`, `Is64BitOperatingSystem`, `InstalledProducts`, `RunningOfficeProcesses`, `ClickToRunServices`, `PackagePaths`, `PendingRebootDeletes`, `PreflightResults`, `Issues` |
| `OfficeScrubC2R.ScrubPlan` | `Invoke-OfficeScrubC2R` | `CreatedAt`, `KeepLicense`, `KeepTeams`, `KeepCopilot`, `PlanOnly`, `ExecutionStatus`, `Message`, `State`, `PlannedOperations`, `ExecutedOperations` |
| `OfficeScrubC2R.OperationResult` | `PlannedOperations` / `ExecutedOperations` | `Step`, `Action`, `TargetKind`, `Target`, `RegistryHive`, `RegistryView`, `Status`, `Message`, `ExceptionType`, `HResult`, `Win32Error`, `RebootScheduled`, `ErrorId` |

`OperationStatus` values: `Completed`, `Skipped`, `WouldRun`, `Blocked`, `Failed`, `ScheduledForReboot`.

---

## Building and testing from source

```powershell
# Build Release binary module + PSGallery layout + SHA256 checksums
.\build.ps1 -Clean

# Run C# core unit tests (xUnit)
dotnet test .\tests\OfficeScrubC2R.Core.Tests\OfficeScrubC2R.Core.Tests.csproj -c Release

# Run PowerShell module contract tests (Pester 5+)
Invoke-Pester -Path .\tests\OfficeScrubC2R.Tests.ps1 -CI

# Lint PowerShell scripts
Invoke-ScriptAnalyzer -Path . -Recurse -Settings .\PSScriptAnalyzerSettings.psd1

# Validate manifest, exports, checksums, and source hygiene
.\.github\scripts\Validate-Module.ps1 -SkipBuild
```

Build outputs are written to `artifacts/module/`, `artifacts/psgallery/OfficeScrubC2R/`, and `artifacts/checksums.sha256`. Compiled DLLs and PDBs are never committed to Git. See [docs/BUILD.md](docs/BUILD.md) for packaging and PowerShell Gallery publishing details.

---

## Project status

Version **3.0.0** now covers the high-impact `OffScrubC2R.vbs` force-scrub pipeline on a clean binary architecture:

- **Included today**: C2R product detection, elevation/preflight checks, process termination, scheduled task deletion, C2R service removal, multi-user registry hive loading/unloading and explicit-view registry cleanup, dangling COM TypeLib cleanup, folder deletion with reboot-delete fallback, Start Menu/Desktop/Taskbar shortcut unpinning and Taskband reset, OSPP/SPP product key removal and multi-profile vNext license cache cleanup, and local Teams/Copilot companion app cleanup.
- **Remaining release hardening**: Authenticode-signed release artifacts, published checksums, and an automated VM destructive test matrix with clean Office reinstall verification.

---

## Documentation

- [Architecture & evolution story (docs/INFO.md)](docs/INFO.md) — Deep dive into how OfficeScrubC2R evolved from `OffScrubC2R.vbs` to a v3 binary PowerShell module, including architecture diagrams and elevation fixes (#8).
- [Build & release guide (docs/BUILD.md)](docs/BUILD.md) — Building, validating, and publishing to PowerShell Gallery.
- [Changelog (CHANGELOG.md)](CHANGELOG.md) — Version history and breaking changes.
- [Contributing (CONTRIBUTING.md)](CONTRIBUTING.md) — Development workflow and PR guidelines.
- [Security policy (SECURITY.md)](SECURITY.md) — Vulnerability reporting and trust boundaries.
- [License (LICENSE)](LICENSE) — GNU Lesser General Public License v2.1.
