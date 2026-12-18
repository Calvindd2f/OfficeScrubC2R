# OfficeScrubC2R: Architecture and Evolution

## Why OfficeScrubC2R exists

When Microsoft Office Click-to-Run (C2R) fails to uninstall cleanly, orphaned services, scheduled tasks, registry hives, and locked files routinely block upgrades, repairs, and clean reinstalls. For years, administrators relied on Microsoft's `OffScrubC2R.vbs`—a 3,803-line VBScript that works, but runs slowly in a single-threaded, interpreted COM/WMI environment and predates modern Windows 11 companion apps like Microsoft Teams (MSIX) and local Microsoft Copilot packages.

**OfficeScrubC2R v3** replaces that legacy workflow with a hardened, compiled **C# binary PowerShell module** (`netstandard2.0`) that runs natively in both Windows PowerShell 5.1 and PowerShell 7+, exposes strongly typed output objects, enforces explicit 32-bit/64-bit registry views, and validates elevation before touching the system.

---

## Evolution from v1 to v3

| Dimension | Legacy `OffScrubC2R.vbs` | OfficeScrubC2R v2 (Historical) | OfficeScrubC2R v3 (Current) |
| --- | --- | --- | --- |
| Implementation | Single 3,803-line VBScript | PowerShell scripts + `Add-Type` / checked-in DLL | SDK-style C# binary module (`OfficeScrubC2R.Core` + `OfficeScrubC2R.PowerShell`) |
| Public interface | `cscript` CLI flags | Mixed helper functions | 3 binary cmdlets: `Get-InstalledOfficeProducts`, `Test-OfficeC2RState`, `Invoke-OfficeScrubC2R` |
| Output model | Unstructured text logs | Mixed console output & objects | Strongly typed `OfficeProductInfo`, `OfficeC2RState`, `ScrubPlan`, `OperationResult` |
| Registry handling | WMI / `StdRegProv` | Manual `Wow6432Node` path rewriting | Explicit `RegistryView.Registry64` / `RegistryView.Registry32` (enforced by CI) |
| Dry-run & safety | Limited | Partial | `-PlanOnly`, `-WhatIf`, `ConfirmImpact = High`, fail-fast `OfficeScrubC2R.AdminRequired` |
| Modern companion apps | None | None | Local Teams & Copilot cleanup with `-KeepTeams` / `-KeepCopilot` |
| Build & artifact hygiene | N/A | Checked-in `OfficeScrubNative.dll` | Clean source tree; compiled DLLs/PDBs built into `artifacts/` with SHA256 checksums |

---

## Architecture overview

OfficeScrubC2R v3 separates PowerShell cmdlet binding from Windows cleanup logic across two `netstandard2.0` assemblies:

```mermaid
flowchart TD
    PS["PowerShell Host (Windows PowerShell 5.1 / PowerShell 7+)"]
    MOD["Module Entrypoint (OfficeScrubC2R.psd1 / OfficeScrubC2R.psm1)"]
    CMD1["Get-InstalledOfficeProducts"]
    CMD2["Test-OfficeC2RState"]
    CMD3["Invoke-OfficeScrubC2R"]

    DET["OfficeDetectionService"]
    PRE["PreflightService"]
    PLN["ScrubPlanner"]
    EXE["CleanupExecutor"]

    REG["RegistryAccess (Registry64 / Registry32)"]
    RUN["ProcessCommandRunner (Deadlock-free stdout/stderr)"]
    OS["Windows OS (Processes, Services, Tasks, Registry, Files, AppX/MSI)"]

    PS --> MOD
    MOD --> CMD1 & CMD2 & CMD3
    CMD1 --> DET
    CMD2 --> PRE
    CMD3 --> PRE & PLN & EXE
    PRE --> DET & REG
    DET --> REG
    EXE --> REG & RUN & OS
    REG --> OS
    RUN --> OS
```

### Repository layout

```text
OfficeScrubC2R/
├── OfficeScrubC2R.psd1               # Module manifest (3 exported binary cmdlets)
├── OfficeScrubC2R.psm1               # Loader resolving built netstandard2.0 assemblies
├── build.ps1                         # Deterministic Release build, PSGallery layout, SHA256 checksums
├── src/
│   ├── OfficeScrubC2R.Core/          # Core engine (detection, preflight, planner, executor, models)
│   └── OfficeScrubC2R.PowerShell/    # Binary PSCmdlet wrappers
├── tests/
│   ├── OfficeScrubC2R.Core.Tests/    # xUnit unit tests (net8.0-windows)
│   └── OfficeScrubC2R.Tests.ps1      # Pester 5+ module contract tests
└── docs/
    ├── BUILD.md                      # Build, validation, and PSGallery publishing guide
    ├── INFO.md                       # This document
    └── source/OfficeScrubC2R.vbs     # Original Microsoft VBScript reference
```

---

## Core engineering design

### 1. Explicit registry views (no `Wow6432Node` string hacks)

All registry reads and deletes in `src/OfficeScrubC2R.Core/RegistryAccess.cs` open hives using explicit `RegistryView.Registry64` and `RegistryView.Registry32` views on 64-bit Windows (and `RegistryView.Registry32` on 32-bit Windows). CI actively enforces this rule by failing the build if `GetWow64Key` or `Wow6432Node` appears anywhere in `src/`.

### 2. Elevation checks and Issue #8 hardening

Destructive Office removal fails silently or leaves half-removed state when executed without Administrator rights. OfficeScrubC2R enforces elevation in two layers:

- **Default model initialization (`OfficeC2RState`)**: Evaluates the current Windows token cleanly (disposing `WindowsIdentity`) for `IsElevated`, `IsSystem`, and `Is64BitOperatingSystem` so callers constructing `OfficeC2RState` directly get accurate host state by default.
- **Preflight & cmdlet gate (`PreflightService` + `InvokeOfficeScrubC2RCommand` + `CleanupExecutor`)**:
  - `Test-OfficeC2RState` reports `IsElevated`, `IsSystem`, and `Is64BitOperatingSystem` and logs a `Blocked` preflight issue when not elevated.
  - `Invoke-OfficeScrubC2R` checks elevation before starting cleanup and throws a terminating error with the stable error ID `OfficeScrubC2R.AdminRequired` if the session is not elevated.
  - `CleanupExecutor` independently re-checks `state.IsElevated` and returns `ExecutionStatus = "Blocked"` with `OfficeScrubC2R.AdminRequired` as a defense-in-depth guard.

This elevation path was verified end-to-end during [Issue #8](../ISSUE8.log.md) on Windows 11 (`10.0.26300`) running PowerShell 7.6.11.

### 3. Planning-first execution and `ShouldProcess`

`Invoke-OfficeScrubC2R` declares `SupportsShouldProcess = true` and `ConfirmImpact = ConfirmImpact.High`:

- **`-PlanOnly`**: Builds and returns a `ScrubPlan` (`ExecutionStatus = "PlanOnly"`) describing every stage that would run or be skipped.
- **`-WhatIf`**: Exercises PowerShell's `ShouldProcess` pipeline and returns the same plan (`ExecutionStatus = "WhatIf"`) without modifying the system.
- **`-Force` / `-Confirm:$false`**: Bypasses interactive confirmation for unattended automation while still honoring `-WhatIf` and mandatory elevation checks.

### 4. Structured diagnostics (`OperationResult`)

Instead of swallowing errors with VBScript's `On Error Resume Next`, every operation emits an `OperationResult` containing:

- `Step`, `Action`, `TargetKind`, and `Target`
- `RegistryHive` and `RegistryView` (for registry operations)
- `Status` (`Completed`, `Skipped`, `WouldRun`, `Blocked`, `Failed`, or `ScheduledForReboot`)
- `ExceptionType`, `HResult`, `Win32Error`, `RebootScheduled`, and `ErrorId`

When a file or directory is locked by Windows, `CleanupExecutor` schedules removal on the next reboot via Win32 `MoveFileEx` (`MOVEFILE_DELAY_UNTIL_REBOOT`) and records `RebootScheduled = true`.

### 5. Local Teams and Copilot companion app cleanup

Modern Microsoft 365 installations frequently leave behind Microsoft Teams and Microsoft Copilot local packages after Office itself is removed. By default, `CleanupExecutor` removes:

- **Microsoft Teams**: `MSTeams` AppX/MSIX packages, provisioned packages, the classic Teams machine-wide MSI (`{731F6BAA-A986-45A4-8936-7C3AAAAA760B}`), and classic per-profile remnants.
- **Microsoft Copilot**: Local `Microsoft.Copilot` AppX and provisioned packages.

Use `-KeepTeams` or `-KeepCopilot` to preserve either app. Cleanup is strictly local and never modifies tenant-side Microsoft 365 Copilot licenses, policies, or cloud data.

### 6. Resilient process and filesystem handling

- **Deadlock-free subprocess capture**: `ProcessCommandRunner` reads stdout and stderr asynchronously so external commands (`sc.exe`, `schtasks.exe`, `msiexec.exe`, `powershell.exe`) cannot deadlock on full pipe buffers.
- **Safe directory deletion**: `CleanupExecutor` avoids `SearchOption.AllDirectories` (which aborts on a single access-denied subdirectory or reparse point), walking directories defensively and recording per-target failures or reboot-delete fallbacks.

---

## Real-world benchmark (Issue #8)

During end-to-end validation recorded in [ISSUE8.log.md](../ISSUE8.log.md), OfficeScrubC2R v3.0.0 was executed against a live Microsoft 365 Apps for enterprise installation on Windows 11 (`10.0.26300`, PowerShell 7.6.11):

- **Detected before scrub**:
  - `O365ProPlusRetail - en-gb` (`16.0.20625.20232`, x64)
  - `O365ProPlusRetail - en-us` (`16.0.20625.20232`, x64)
  - `O365ProPlusRetail` (`ClickToRunConfiguration`, x64)
  - Running processes: `OfficeClickToRun`, `AppVShNotify`
  - Service: `ClickToRunSvc`
- **Commands timed**: `Get-InstalledOfficeProducts` + `Test-OfficeC2RState` + `Invoke-OfficeScrubC2R -Force`
- **Total elapsed time**: **15.68 seconds**
- **Post-scrub verification**: `winget list --name Microsoft.Office` returned empty, and `Win32_Product` reported zero remaining Microsoft Office entries.

| Operation | Legacy `OffScrubC2R.vbs` | OfficeScrubC2R v3 (Measured) |
| --- | --- | --- |
| Full Office C2R detection + scrub | ~5–10 minutes | **~15.7 seconds** |
| Structured audit output | Log file parsing required | Native PowerShell objects |
| Elevation enforcement | Runtime failures mid-scrub | Fail-fast `OfficeScrubC2R.AdminRequired` |

---

## Common scenarios

### Audit installed Office C2R products without making changes

```powershell
Get-InstalledOfficeProducts
Test-OfficeC2RState
```

### Generate a dry-run cleanup plan

```powershell
$plan = Invoke-OfficeScrubC2R -PlanOnly
$plan.PlannedOperations | Format-Table Step, Action, Status, Target -AutoSize
```

### Unattended scrub before a clean Microsoft 365 reinstall

```powershell
# Run from an elevated PowerShell prompt
$result = Invoke-OfficeScrubC2R -Force
$result.ExecutedOperations | Format-Table Step, Action, Status, Target -AutoSize
```

### Scrub Office while preserving licenses, Teams, or Copilot

```powershell
# Preserve current-user licensing cache
Invoke-OfficeScrubC2R -KeepLicense -Confirm:$false

# Preserve Teams and Copilot local apps
Invoke-OfficeScrubC2R -KeepTeams -KeepCopilot -Confirm:$false
```

---

## Roadmap toward release hardening

OfficeScrubC2R v3.0.0 now implements the core force-scrub parity set—including `CleanOSPP` + multi-profile vNext license cache cleanup, `RegWipeTypeLib`, `CleanShortcuts` / `UnPin` / `ClearTaskBand`, and multi-user registry hive cleanup (`LoadUsersReg` with guaranteed hive unloading):

- [x] `CleanOSPP` (SPP/OSPP product key removal) and multi-profile `ClearVNextLicCache`
- [x] `RegWipeTypeLib` dangling COM TypeLib cleanup across explicit 64-bit/32-bit views
- [x] `CleanShortcuts`, `UnPin`, and `ClearTaskBand` across user profiles
- [x] Multi-user registry cleanup (`LoadUsersReg` with automatic `reg unload`)
- [ ] Authenticode-signed release binaries and published checksums
- [ ] Automated VM destructive test matrix with clean Office reinstall validation

---

## Resources

- **Repository**: [https://github.com/Calvindd2f/OfficeScrubC2R](https://github.com/Calvindd2f/OfficeScrubC2R)
- **PowerShell Gallery**: [https://www.powershellgallery.com/packages/OfficeScrubC2R](https://www.powershellgallery.com/packages/OfficeScrubC2R)
- **Quick start & cmdlet reference**: [README.md](../README.md)
- **Build & release guide**: [docs/BUILD.md](BUILD.md)
- **End-to-end validation log (Issue #8)**: [ISSUE8.log.md](../ISSUE8.log.md)
- **Changelog**: [CHANGELOG.md](../CHANGELOG.md)

---

*OfficeScrubC2R is a modern C#/PowerShell successor inspired by Microsoft's `OffScrubC2R.vbs`. Original VBScript reference © Microsoft Corporation. This project is licensed under the [GNU Lesser General Public License v2.1](../LICENSE).*
