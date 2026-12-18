```
**********************
PowerShell transcript start
Start time: 20261218044726
Username: CALVIN\calvi
RunAs User: CALVIN\calvi
Configuration Name:
Machine: CALVIN (Microsoft Windows NT 10.0.26300.0)
Host Application: C:\Program Files\PowerShell\7\pwsh.dll -MTA
Process ID: 38840
PSVersion: 7.6.11
PSEdition: Core
GitCommitId: 7.6.11
OS: Microsoft Windows 10.0.26300
Platform: Win32NT
PSCompatibleVersions: 1.0, 2.0, 3.0, 4.0, 5.0, 5.1, 6.0, 7.0
PSRemotingProtocolVersion: 2.4
SerializationVersion: 1.1.0.1
WSManStackVersion: 3.0
**********************
Transcript started, output file is .\ISSUE08.log
```

---

_PS C:\Users\calvi\Source>_ clear <br>
_PS C:\Users\calvi\Source>_ $(Get-Date)<br>
December 18, 2026 04:47:44<br>
_PS C:\Users\calvi\Source>_ get-module -Name OfficeScrubC2R<br>
_PS C:\Users\calvi\Source>_ winget install Microsoft.Office<br>
_PS C:\Users\calvi\Source>_ ps WINWORD<br><br>
NPM(K) PM(M) WS(M) CPU(s) Id SI ProcessName<br>
138 227.83 377.82 5.28 39352 1 WINWORD<br>
<br>
_PS C:\Users\calvi\Source>_ ps WINWORD|spps<br>
_PS C:\Users\calvi\Source>_ [bool](<[Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()>).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)<br>
True<br>
_PS C:\Users\calvi\Source>_ echo 'Office Is Installed'<br>
Office Is Installed<br>
_PS C:\Users\calvi\Source>_ inmo OfficeScrubC2R -Scope CurrentUser -Force && ipmo OfficeScrubC2R -Version 3.0.0<br>

---

_PS C:\Users\calvi\Source>_ gmo OfficeScrubC2R | select -exp ExportedCommands<br><br>
Get-InstalledOfficeProducts<br>
Invoke-OfficeScrubC2R<br>
Test-OfficeC2RState<br><br>

_PS C:\Users\calvi\Source>_ [System.Environment]::IsPrivilegedProcess<br>
True<br>
_PS C:\Users\calvi\Source>_ [System.Environment]::Is64BitOperatingSystem<br>
True<br>
<br>

---

_PS C:\Users\calvi\Source>_ $sw = [System.Diagnostics.Stopwatch]::StartNew()<br>
_PS C:\Users\calvi\Source>_ $out = Get-InstalledOfficeProducts; $out<br>

```
ProductId : O365ProPlusRetail - en-gb
DisplayName : Microsoft 365 Apps for enterprise - en-gb
DisplayVersion : 16.0.20625.20232
Architecture : x64
Source : UninstallRegistry
RegistryHive : LocalMachine
RegistryView : Registry64
RegistryPath : SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\O365ProPlusRetail - en-gb
UninstallString : "C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe"
scenario=install scenariosubtype=ARP sourcetype=None
productstoremove=O365ProPlusRetail.16_en-gb_x-none culture=en-gb version.16=16.0
IsClickToRun : True

ProductId : O365ProPlusRetail - en-us
DisplayName : Microsoft 365 Apps for enterprise - en-us
DisplayVersion : 16.0.20625.20232
Architecture : x64
Source : UninstallRegistry
RegistryHive : LocalMachine
RegistryView : Registry64
RegistryPath : SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\O365ProPlusRetail - en-us
UninstallString : "C:\Program Files\Common Files\Microsoft Shared\ClickToRun\OfficeClickToRun.exe"
scenario=install scenariosubtype=ARP sourcetype=None
productstoremove=O365ProPlusRetail.16_en-us_x-none culture=en-us version.16=16.0
IsClickToRun : True

ProductId : O365ProPlusRetail
DisplayName : O365ProPlusRetail
DisplayVersion : 16.0.20625.20232
Architecture : x64
Source : ClickToRunConfiguration
RegistryHive : LocalMachine
RegistryView : Registry64
RegistryPath : SOFTWARE\Microsoft\Office\ClickToRun\Configuration
UninstallString :
IsClickToRun : True

```

_PS C:\Users\calvi\Source>_ $out2 = Test-OfficeC2RState; $out2<br>

```
IsElevated : True
IsSystem : False
Is64BitOperatingSystem : True
InstalledProducts : {Microsoft 365 Apps for enterprise - en-gb, Microsoft 365 Apps for enterprise -
en-us, O365ProPlusRetail}
RunningOfficeProcesses : {OfficeClickToRun, AppVShNotify}
ClickToRunServices : {ClickToRunSvc}
PackagePaths : {C:\Program Files\Common Files\Microsoft Shared\ClickToRun, C:\Program
Files\Microsoft Office}
PendingRebootDeletes : {}
PreflightResults : {}
Issues : {}
```

_PS C:\Users\calvi\Source>_ $out3 = Invoke-OfficeScrubC2R -For; $out3<br>

```
CreatedAt : 18-Dec-26 05:19:20 +00:00
KeepLicense : False
KeepTeams : False
KeepCopilot : False
PlanOnly : False
ExecutionStatus : Completed
Message : Office Click-to-Run cleanup execution finished. Review ExecutedOperations for details.
State : OfficeScrubC2R.OfficeC2RState
PlannedOperations : {, , , …}
ExecutedOperations : {, , , …}
```

<br>

_PS C:\Users\calvi\Source>_ $sw.Stop()

_PS C:\Users\calvi\Source>_ "Elapsed: $($sw.Elapsed.TotalSeconds) seconds"<br><br>
Elapsed: 15.6785999 seconds<br>
<br>
_PS C:\Users\calvi\Source>_ tree 'C:\Program Files\Microsoft Office\'
<br>
Folder PATH listing<br>
Volume serial number is F25F-9F9F<br>
C:\PROGRAM FILES\MICROSOFT OFFICE<br>
└───root<br>
└───vfs<br>
└───ProgramFilesCommonX64<br>
└───Microsoft Shared<br>
└───Office16<br>
<br>
_PS C:\Users\calvi\Source>_ winget list --name Microsoft.Office<br>
_PS C:\Users\calvi\Source>_ winget list --name Microsoft.Office --verbose<br>
_PS C:\Users\calvi\Source>_ winget list --name Microsoft.Office --details --verbose<br>
_PS C:\Users\calvi\Source>_ (gcim Win32\*Product).Name | select-string -pattern "^Microsoft"<br>

```
Microsoft .NET Toolset 6.0.428 (x64)
Microsoft GRDK x86 Common
Microsoft.NET.Workload.Emscripten.net9.Manifest-11.0.100 (x64)
Microsoft Build of OpenJDK 21.0.11+10 (x64)
Microsoft .NET AppHost Pack - 6.0.36 (x64)
Microsoft ASP.NET Core Targeting Pack - 11.0.0 (x64)
Microsoft.NET.Workload.Emscripten.net6.Manifest-10.0.100 (x64)
Microsoft Windows Desktop Runtime - 9.0.23 (x64)
Microsoft .NET Core AppHost Pack - 3.1.32 (x64)
Microsoft.NET.Sdk.Maui.Manifest-8.0.100 (x64)
Microsoft.NET.Workload.Emscripten.net8.Manifest (x64)
Microsoft Visual C++ 2022 X64 Minimum Runtime - 14.51.36247
Microsoft.NET.Workload.Mono.Toolchain.Current.Manifest-11.0.100 (x64)
Microsoft.NET.Workload.Mono.Toolchain.net8.Manifest-10.0.100 (x64)
Microsoft .NET Core AppHost Pack - 3.1.32 (x64_arm64)
Microsoft ODBC Driver 18 for SQL Server
Microsoft.NET.Workload.Emscripten.Manifest (x64)
Microsoft.NET.Workload.Mono.Toolchain.net7.Manifest-11.0.100 (x64)
Microsoft Windows Desktop Runtime - 6.0.36 (x86)
Microsoft.NET.Sdk.Maui.Manifest-6.0.300
Microsoft .NET CoreRuntime For CoreCon
Microsoft Visual C++ 2010 x64 Redistributable - 10.0.40219
Microsoft .NET AppHost Pack - 9.0.23 (x64)
Microsoft Visual C++ 2005 Redistributable (x64)
Microsoft.NET.Sdk.tvOS.Manifest-10.0.100 (x64)
Microsoft Visual C++ 2013 x86 Minimum Runtime - 12.0.40664
Microsoft .NET 9.0 Templates 9.0.321 (x64)
Microsoft.NET.Workload.Emscripten.net7.Manifest (x64)
Microsoft Visual C++ 2010 x86 Redistributable - 10.0.40219
Microsoft .NET Targeting Pack - 6.0.36 (x64)
Microsoft .NET Runtime - 6.0.36 (x86)
Microsoft .NET Core AppHost Pack - 3.1.32 (x64_x86)
Microsoft.NET.Workload.Emscripten.Current.Manifest-11.0.100 (x64)
Microsoft .NET AppHost Pack - 8.0.34 (x64_arm64)
Microsoft GameInput
Microsoft.NET.Sdk.MacCatalyst.Manifest-10.0.100 (x64)
Microsoft ASP.NET Core 6.0.36 Targeting Pack (x64)
Microsoft ASP.NET Core 8.0.34 Shared Framework (x64)
Microsoft.NET.Sdk.Android.Manifest-6.0.300
Microsoft .NET Core Host FX Resolver - 3.1.32 (x64)
Microsoft .NET 11.0 Templates 11.0.100 x64
Microsoft Build of OpenJDK 25.0.4.1+1 (x64)
Microsoft .NET Core Runtime - 3.1.32 (x64)
Microsoft .NET Core AppHost Pack - 3.1.32 (x64_arm)
Microsoft .NET Toolset 11.0.100 (x64)
Microsoft .NET Core 3.1 Templates 3.1.426 (x64)
Microsoft Windows Desktop Targeting Pack - 10.0.16 (x64)
Microsoft.NET.Workload.Emscripten.Current.Manifest (x64)
Microsoft.NET.Workload.Mono.Toolchain.net6.Manifest (x64)
Microsoft .NET Host FX Resolver - 10.0.16 (x64)
Microsoft .NET AppHost Pack - 6.0.36 (x64_arm64)
Microsoft ASP.NET Core Runtime - 10.0.16 (x64)
Microsoft.NET.Sdk.tvOS.Manifest-11.0.100-preview.6 (x64)
Microsoft.NET.Workload.Mono.Toolchain.Current.Manifest (x64)
Microsoft.NET.Workload.Mono.Toolchain.net8.Manifest-11.0.100 (x64)
Microsoft .NET Core Host - 3.1.32 (x64)
Microsoft.NET.Workload.Emscripten.net8.Manifest-11.0.100 (x64)
Microsoft.NET.Workload.Emscripten.net9.Manifest-10.0.100 (x64)
Microsoft Visual C++ 2013 x64 Minimum Runtime - 12.0.40664
Microsoft .NET 6.0 Templates 6.0.428 (x64)
Microsoft Windows Desktop Runtime - 11.0.0 (x64)
Microsoft.NET.Sdk.Aspire.Manifest-8.0.100 (x64)
Microsoft .NET 10.0 Templates 10.0.405 x64
Microsoft .NET CoreRuntime SDK
Microsoft.NET.Sdk.MacCatalyst.Manifest-9.0.100 (x64)
Microsoft Visual Studio Setup WMI Provider
Microsoft.NET.Workload.Mono.Toolchain.net9.Manifest-11.0.100 (x64)
Microsoft .NET AppHost Pack - 10.0.16 (x64)
Microsoft .NET Host FX Resolver - 6.0.36 (x64)
Microsoft .NET Toolset 10.0.405 (x64)
Microsoft .NET Targeting Pack - 9.0.23 (x64)
Microsoft .NET Runtime - 8.0.34 (x64)
Microsoft.NET.Sdk.macOS.Manifest-9.0.100 (x64)
Microsoft.NET.Sdk.iOS.Manifest-8.0.100 (x64)
Microsoft .NET Host - 8.0.34 (x64)
Microsoft.NET.Workload.Emscripten.net7.Manifest-11.0.100 (x64)
Microsoft.NET.Workload.Mono.Toolchain.Current.Manifest-10.0.100 (x64)
Microsoft.NET.Workload.Mono.Toolchain.net7.Manifest (x64)
Microsoft.NET.Sdk.Aspire.Manifest-8.0.100 (x64)
Microsoft.NET.Sdk.tvOS.Manifest-9.0.100 (x64)
Microsoft .NET AppHost Pack - 6.0.36 (x64_x86)
Microsoft Visual C++ 2008 Redistributable - x64 9.0.30729.6161
Microsoft.NET.Workload.Mono.Toolchain.net6.Manifest (x64)
Microsoft ASP.NET Core 9.0.23 Shared Framework (x64)
Microsoft.NET.Sdk.iOS.Manifest-11.0.100-preview.6 (x64)
Microsoft Visual C++ 2008 Redistributable - x86 9.0.30729.6161
Microsoft .NET Host - 9.0.23 (x64)
Microsoft .NET AppHost Pack - 9.0.23 (x64_x86)
Microsoft.NET.Sdk.macOS.Manifest-11.0.100-preview.6 (x64)
Microsoft ASP.NET Core 3.1.10 Targeting Pack (x64)
Microsoft.NET.Sdk.macOS.Manifest-8.0.100 (x64)
Microsoft.NET.Workload.Mono.Toolchain.Manifest
Microsoft Windows Desktop Runtime - 10.0.16 (x64)
Microsoft .NET Host - 6.0.36 (x64)
Microsoft.NET.Workload.Mono.Toolchain.net9.Manifest-10.0.100 (x64)
Microsoft .NET Host FX Resolver - 9.0.23 (x64)
Microsoft Visual C++ 2012 x64 Additional Runtime - 11.0.61030
Microsoft .NET Core Targeting Pack - 3.1.0 (x64)
Microsoft .NET AppHost Pack - 9.0.23 (x64_arm64)
Microsoft .NET Toolset 8.0.428 (x64)
Microsoft .NET Toolset 9.0.321 (x64)
Microsoft Visual C++ 2022 X86 Minimum Runtime - 14.51.36247
Microsoft GDK x86 Common
Microsoft.NET.Sdk.Android.Manifest-9.0.100 (x64)
Microsoft ASP.NET Core 8.0.34 Targeting Pack (x64)
Microsoft.NET.Sdk.macOS.Manifest-10.0.100 (x64)
Microsoft .NET AppHost Pack - 11.0.0 (x64)
Microsoft.NET.Workload.Emscripten.net8.Manifest-10.0.100 (x64)
Microsoft SQL Server 2019 LocalDB
Microsoft Build of OpenJDK 17.0.16+8 (x64)
Microsoft Windows Desktop Runtime - 8.0.34 (x64)
Microsoft .NET Runtime - 11.0.0 (x64)
Microsoft.NET.Sdk.MacCatalyst.Manifest-6.0.300
Microsoft Windows Desktop Targeting Pack - 11.0.0 (x64)
Microsoft.NET.Sdk.tvOS.Manifest-8.0.100 (x64)
Microsoft.NET.Sdk.MacCatalyst.Manifest-11.0.100-preview.6 (x64)
Microsoft Visual C++ 2022 X86 Additional Runtime - 14.51.36247
Microsoft .NET Host - 11.0.0 (x64)
Microsoft.NET.Sdk.macOS.Manifest-6.0.300
Microsoft .NET Host FX Resolver - 8.0.34 (x64)
Microsoft .NET Host FX Resolver - 11.0.0 (x64)
Microsoft Visual C++ 2022 X86 Debug Runtime - 14.51.36247
Microsoft.NET.Sdk.Android.Manifest-8.0.100 (x64)
Microsoft.NET.Workload.Mono.Toolchain.net8.Manifest (x64)
Microsoft Windows Desktop Targeting Pack - 8.0.34 (x64)
Microsoft Windows Desktop Targeting Pack - 9.0.23 (x64)
Microsoft.NET.Workload.Mono.Toolchain.net7.Manifest (x64)
Microsoft Visual C++ 2013 x64 Additional Runtime - 12.0.40664
Microsoft.NET.Sdk.MacCatalyst.Manifest-8.0.100 (x64)
Microsoft ASP.NET Core Runtime - 11.0.0 (x64)
Microsoft .NET Host - 10.0.16 (x64)
Microsoft .NET Targeting Pack - 11.0.0 (x64)
Microsoft.NET.Sdk.Maui.Manifest-10.0.100 (x64)
Microsoft.NET.Workload.Mono.Toolchain.net7.Manifest-10.0.100 (x64)
Microsoft Windows Desktop Runtime - 6.0.36 (x64)
Microsoft Windows Desktop Targeting Pack - 6.0.36 (x64)
Microsoft .NET Runtime - 9.0.23 (x64)
Microsoft .NET Host FX Resolver - 6.0.36 (x86)
Microsoft.NET.Workload.Emscripten.net7.Manifest (x64)
Microsoft .NET Standard Targeting Pack - 2.1.0 (x64)
Microsoft Visual C++ 2012 x86 Additional Runtime - 11.0.61030
Microsoft Visual C++ 2005 Redistributable
Microsoft.NET.Workload.Mono.Toolchain.net10.Manifest-11.0.100 (x64)
Microsoft.NET.Workload.Mono.Toolchain.net6.Manifest-10.0.100 (x64)
Microsoft Windows Desktop Targeting Pack - 3.1.0 (x64)
Microsoft Visual Studio Setup Configuration
Microsoft Visual C++ 2012 x64 Minimum Runtime - 11.0.61030
Microsoft Azure CLI (64-bit)
Microsoft .NET 8.0 Templates 8.0.428 (x64)
Microsoft.NET.Sdk.Maui.Manifest-11.0.100-preview.6 (x64)
Microsoft.NET.Workload.Emscripten.net6.Manifest (x64)
Microsoft .NET AppHost Pack - 8.0.34 (x64)
Microsoft.NET.Workload.Emscripten.Current.Manifest-10.0.100 (x64)
Microsoft.NET.Sdk.iOS.Manifest-6.0.300
Microsoft.NET.Sdk.iOS.Manifest-10.0.100 (x64)
Microsoft Visual C++ 2013 x86 Additional Runtime - 12.0.40664
Microsoft .NET Native SDK
Microsoft.NET.Sdk.Android.Manifest-11.0.100-preview.6 (x64)
Microsoft.NET.Workload.Mono.Toolchain.Current.Manifest (x64)
Microsoft ASP.NET Core 6.0.36 Shared Framework (x64)
Microsoft Visual C++ 2012 x86 Minimum Runtime - 11.0.61030
Microsoft.NET.Workload.Emscripten.net7.Manifest-10.0.100 (x64)
Microsoft.NET.Workload.Emscripten.net6.Manifest-11.0.100 (x64)
Microsoft .NET AppHost Pack - 8.0.34 (x64_x86)
Microsoft Windows Desktop Runtime - 3.1.32 (x64)
Microsoft.NET.Workload.Emscripten.net6.Manifest (x64)
Microsoft .NET Targeting Pack - 8.0.34 (x64)
Microsoft ASP.NET Core Targeting Pack - 10.0.16 (x64)
Microsoft .NET Core Toolset 3.1.426 (x64)
Microsoft .NET AppHost Pack - 6.0.36 (x64_arm)
Microsoft ASP.NET Core 3.1.32 Shared Framework (x64)
Microsoft.NET.Sdk.iOS.Manifest-9.0.100 (x64)
Microsoft .NET Host - 6.0.36 (x86)
Microsoft.NET.Sdk.Maui.Manifest-9.0.100 (x64)
Microsoft XNA Framework Redistributable 4.0 Refresh
Microsoft.NET.Workload.Emscripten.Current.Manifest (x64)
Microsoft.NET.Sdk.tvOS.Manifest-6.0.300
Microsoft .NET Runtime - 6.0.36 (x64)
Microsoft .NET Targeting Pack - 10.0.16 (x64)
Microsoft.NET.Workload.Mono.Toolchain.net6.Manifest-11.0.100 (x64)
Microsoft Visual C++ 2022 X64 Additional Runtime - 14.51.36247
Microsoft.NET.Sdk.Android.Manifest-10.0.100 (x64)
Microsoft.NET.Workload.Emscripten.net10.Manifest-11.0.100 (x64)
Microsoft .NET Runtime - 10.0.16 (x64)
Microsoft ASP.NET Core 9.0.23 Targeting Pack (x64)
Microsoft Visual C++ 2022 X64 Debug Runtime - 14.51.36247
```

_PS C:\Users\calvi\Source>_ stop-Transcript<br>
PowerShell transcript end<br>
End time: 20261218052329<br>
