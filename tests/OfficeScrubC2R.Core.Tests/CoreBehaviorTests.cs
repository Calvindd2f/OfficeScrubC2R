using System.ComponentModel;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using Microsoft.Win32;
using OfficeScrubC2R;
using Xunit;

namespace OfficeScrubC2R.Core.Tests;

public sealed class CoreBehaviorTests
{
    [Fact]
    public void OperationResult_FromExceptionPreservesDiagnosticMetadata()
    {
        var exception = new Win32Exception(5, "Access is denied.");

        var result = OperationResult.FromException(
            step: "Registry",
            action: "DeleteKey",
            targetKind: "RegistryKey",
            target: @"HKLM\Software\Microsoft\Office",
            exception: exception,
            hive: RegistryHive.LocalMachine,
            view: RegistryView.Registry64);

        Assert.Equal(OperationStatus.Failed, result.Status);
        Assert.Equal("Registry", result.Step);
        Assert.Equal("DeleteKey", result.Action);
        Assert.Equal("RegistryKey", result.TargetKind);
        Assert.Equal(@"HKLM\Software\Microsoft\Office", result.Target);
        Assert.Equal(RegistryHive.LocalMachine, result.RegistryHive);
        Assert.Equal(RegistryView.Registry64, result.RegistryView);
        Assert.Equal(nameof(Win32Exception), result.ExceptionType);
        Assert.Equal(exception.HResult, result.HResult);
        Assert.Equal(5, result.Win32Error);
        Assert.False(result.RebootScheduled);
    }

    [Fact]
    public void RegistryAccess_UsesExplicitViewsForSixtyFourBitOperatingSystems()
    {
        var access = new RegistryAccess(is64BitOperatingSystem: true);

        var views = access.GetCandidateViews().ToArray();

        Assert.Equal(new[] { RegistryView.Registry64, RegistryView.Registry32 }, views);
    }

    [Fact]
    public void RegistryAccess_UsesThirtyTwoBitViewForThirtyTwoBitOperatingSystems()
    {
        var access = new RegistryAccess(is64BitOperatingSystem: false);

        var view = Assert.Single(access.GetCandidateViews());

        Assert.Equal(RegistryView.Registry32, view);
    }

    [Fact]
    public void RegistryAccess_RecordsDiagnosticsForRegistryFailures()
    {
        var access = new RegistryAccess(is64BitOperatingSystem: true);

        var exists = access.KeyExists((RegistryHive)12345, "Software", RegistryView.Registry64);

        Assert.False(exists);
        var diagnostic = Assert.Single(access.Diagnostics);
        Assert.Equal(OperationStatus.Failed, diagnostic.Status);
        Assert.Equal("Registry", diagnostic.Step);
        Assert.Equal("KeyExists", diagnostic.Action);
        Assert.Equal(RegistryView.Registry64, diagnostic.RegistryView);
    }

    [Fact]
    public void OfficeScope_DetectsKnownC2RPathsAndProductCodes()
    {
        Assert.True(OfficeScope.IsC2RPath(@"C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE"));
        Assert.True(OfficeScope.IsInScope("{90160000-008F-0000-1000-0000000FF1CE}"));
        Assert.False(OfficeScope.IsInScope("{90140000-008F-0000-1000-0000000FF1CE}"));
    }

    [Fact]
    public void GuidHelper_RoundTripsCompressedProductCodes()
    {
        const string expanded = "{90160000-008F-0000-1000-0000000FF1CE}";

        var compressed = GuidHelper.GetCompressedGuid(expanded);
        var roundTripped = GuidHelper.GetExpandedGuid(compressed);

        Assert.Equal(expanded, roundTripped);
    }

    [Fact]
    public void ScrubPlanner_ReturnsPlanOnlyOperations()
    {
        var state = new OfficeC2RState
        {
            IsElevated = true,
            IsSystem = false,
            Is64BitOperatingSystem = true
        };
        state.InstalledProducts.Add(new OfficeProductInfo
        {
            ProductId = "O365ProPlusRetail",
            DisplayName = "Microsoft 365 Apps",
            Source = "Test"
        });

        var plan = ScrubPlanner.CreatePlan(state, keepLicense: true, planOnly: true);

        Assert.True(plan.PlanOnly);
        Assert.True(plan.KeepLicense);
        Assert.Contains(plan.PlannedOperations, item => item.Status == OperationStatus.WouldRun);
        Assert.Contains(plan.PlannedOperations, item =>
            item.Step == "CompanionApps" &&
            item.Action == "RemoveTeamsAndCopilot" &&
            item.Status == OperationStatus.WouldRun);
    }

    [Fact]
    public void ScrubPlanner_HonorsCompanionAppKeepFlags()
    {
        var state = new OfficeC2RState
        {
            IsElevated = true,
            Is64BitOperatingSystem = true
        };

        var plan = ScrubPlanner.CreatePlan(
            state,
            keepLicense: false,
            planOnly: true,
            keepTeams: true,
            keepCopilot: true);

        Assert.True(plan.KeepTeams);
        Assert.True(plan.KeepCopilot);
        Assert.Contains(plan.PlannedOperations, item =>
            item.Step == "CompanionApps" &&
            item.Action == "RemoveTeamsAndCopilot" &&
            item.Status == OperationStatus.Skipped);
    }

    [Fact]
    public void CleanupExecutor_DeletesRequestedDirectoryAndReportsResult()
    {
        var root = Path.Combine(Path.GetTempPath(), "OfficeScrubC2R.Tests", Guid.NewGuid().ToString("N"));
        var child = Path.Combine(root, "child");
        Directory.CreateDirectory(child);
        File.WriteAllText(Path.Combine(child, "sample.txt"), "delete me");

        var request = new ScrubExecutionRequest
        {
            State = new OfficeC2RState { IsElevated = true, Is64BitOperatingSystem = true },
            SkipBuiltInTargets = true,
            SkipCompanionAppTargets = true
        };
        request.ExtraFileSystemTargets.Add(root);

        var result = new CleanupExecutor().Execute(request);

        Assert.False(Directory.Exists(root));
        Assert.Contains(result.ExecutedOperations, item =>
            item.Step == "Files" &&
            item.Action == "DeleteDirectory" &&
            item.Target == root &&
            item.Status == OperationStatus.Completed);
    }

    [Fact]
    public void CleanupExecutor_DeletesRequestedRegistryKeyAndReportsExplicitView()
    {
        var subKey = @"Software\OfficeScrubC2R\Tests\" + Guid.NewGuid().ToString("N");
        using (var key = Registry.CurrentUser.CreateSubKey(subKey))
        {
            key!.SetValue("Value", "delete me");
        }

        var request = new ScrubExecutionRequest
        {
            State = new OfficeC2RState { IsElevated = true, Is64BitOperatingSystem = true },
            SkipBuiltInTargets = true,
            SkipCompanionAppTargets = true
        };
        request.ExtraRegistryTargets.Add(new RegistryTarget(RegistryHive.CurrentUser, subKey));

        var result = new CleanupExecutor().Execute(request);

        using var remaining = Registry.CurrentUser.OpenSubKey(subKey);
        Assert.Null(remaining);
        Assert.Contains(result.ExecutedOperations, item =>
            item.Step == "Registry" &&
            item.Action == "DeleteKey" &&
            item.Target.EndsWith(subKey) &&
            item.Status == OperationStatus.Completed &&
            item.RegistryView.HasValue);
    }

    [Fact]
    public void CleanupExecutor_BlocksWhenNotElevated()
    {
        var request = new ScrubExecutionRequest
        {
            State = new OfficeC2RState { IsElevated = false, Is64BitOperatingSystem = true },
            SkipBuiltInTargets = true,
            SkipCompanionAppTargets = true
        };

        var result = new CleanupExecutor().Execute(request);

        Assert.Equal("Blocked", result.ExecutionStatus);
        Assert.Contains(result.ExecutedOperations, item =>
            item.Status == OperationStatus.Blocked &&
            item.ErrorId == "OfficeScrubC2R.AdminRequired");
    }

    [Fact]
    public void CleanupExecutor_RemovesTeamsAndCopilotCompanionAppsThroughCommandRunner()
    {
        var runner = new RecordingCommandRunner();
        var request = new ScrubExecutionRequest
        {
            State = new OfficeC2RState { IsElevated = true, Is64BitOperatingSystem = true },
            SkipBuiltInTargets = true,
            SkipCompanionProfileTargets = true
        };

        var result = new CleanupExecutor(runner).Execute(request);

        Assert.Contains(result.ExecutedOperations, item =>
            item.Step == "CompanionApps" &&
            item.Action == "RemoveTeamsAppxPackage" &&
            item.Status == OperationStatus.Completed);
        Assert.Contains(result.ExecutedOperations, item =>
            item.Step == "CompanionApps" &&
            item.Action == "RemoveCopilotAppxPackage" &&
            item.Status == OperationStatus.Completed);
        Assert.Contains(runner.PowerShellScripts, script => script.Contains("MSTeams"));
        Assert.Contains(runner.PowerShellScripts, script => script.Contains("Microsoft.Copilot"));
        Assert.Contains(runner.Invocations, invocation =>
            invocation.FileName == "msiexec.exe" &&
            invocation.Arguments.Contains("{731F6BAA-A986-45A4-8936-7C3AAAAA760B}"));
    }

    [Fact]
    public void CleanupExecutor_SkipsCompanionAppsWhenKeepFlagsAreSet()
    {
        var runner = new RecordingCommandRunner();
        var request = new ScrubExecutionRequest
        {
            State = new OfficeC2RState { IsElevated = true, Is64BitOperatingSystem = true },
            KeepTeams = true,
            KeepCopilot = true,
            SkipBuiltInTargets = true,
            SkipCompanionProfileTargets = true
        };

        var result = new CleanupExecutor(runner).Execute(request);

        Assert.Contains(result.ExecutedOperations, item =>
            item.Step == "CompanionApps" &&
            item.Action == "RemoveTeams" &&
            item.Status == OperationStatus.Skipped);
        Assert.Contains(result.ExecutedOperations, item =>
            item.Step == "CompanionApps" &&
            item.Action == "RemoveCopilot" &&
            item.Status == OperationStatus.Skipped);
        Assert.Empty(runner.Invocations);
    }

    [Fact]
    public void CleanupExecutor_DoesNotUseFragileAllDirectoriesEnumeration()
    {
        var sourcePath = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "..", "src", "OfficeScrubC2R.Core", "CleanupExecutor.cs"));
        var source = File.ReadAllText(sourcePath);

        Assert.DoesNotContain("SearchOption.AllDirectories", source);
    }

    [Fact]
    public void ProcessCommandRunner_CapturesStdoutAndStderrWithoutSequentialReadDeadlock()
    {
        var script = "$stdout = 'o' * 100000; $stderr = 'e' * 100000; [Console]::Out.Write($stdout); [Console]::Error.Write($stderr)";
        var encoded = Convert.ToBase64String(Encoding.Unicode.GetBytes(script));

        var result = new ProcessCommandRunner().Run(
            "powershell.exe",
            "-NoProfile -ExecutionPolicy Bypass -EncodedCommand " + encoded,
            30000);

        Assert.Equal(0, result.ExitCode);
        Assert.Contains(new string('o', 100), result.Output);
        Assert.Contains(new string('e', 100), result.Output);
    }

    [Fact]
    public void LicensingCleaner_RunsCleanOsppAndDeletesMultiProfileLicenseCaches()
    {
        var tempRoot = Path.Combine(Path.GetTempPath(), "OfficeScrubC2R.Tests", Guid.NewGuid().ToString("N"));
        var profileA = Path.Combine(tempRoot, "UserA");
        var profileB = Path.Combine(tempRoot, "UserB");
        var licA = Path.Combine(profileA, "AppData", "Local", "Microsoft", "Office", "Licenses");
        var licB = Path.Combine(profileB, "AppData", "Local", "Microsoft", "Office", "16.0", "Licensing");
        Directory.CreateDirectory(licA);
        Directory.CreateDirectory(licB);
        File.WriteAllText(Path.Combine(licA, "token.bin"), "test");
        File.WriteAllText(Path.Combine(licB, "token.bin"), "test");

        try
        {
            var runner = new RecordingCommandRunner();
            var deleted = new List<string>();
            var cleaner = new LicensingCleaner(runner, (path, step, action) =>
            {
                if (Directory.Exists(path))
                {
                    Directory.Delete(path, recursive: true);
                    deleted.Add(path);
                    return OperationResult.Completed(step, action, "Directory", path, "Deleted");
                }

                return OperationResult.Skipped(step, action, "Directory", path, "Not present");
            });

            var results = cleaner.CleanAll(new[] { profileA, profileB }).ToList();

            Assert.Contains(results, item =>
                item.Step == "Licensing" &&
                item.Action == "CleanOSPP" &&
                item.Status == OperationStatus.Completed);
            Assert.Contains(runner.PowerShellScripts, script =>
                script.Contains("SoftwareLicensingProduct") &&
                script.Contains(LicensingCleaner.OfficeApplicationId) &&
                script.Contains("UninstallProductKey"));
            Assert.False(Directory.Exists(licA));
            Assert.False(Directory.Exists(licB));
            Assert.Contains(licA, deleted);
            Assert.Contains(licB, deleted);
        }
        finally
        {
            if (Directory.Exists(tempRoot))
            {
                Directory.Delete(tempRoot, recursive: true);
            }
        }
    }

    [Fact]
    public void TypeLibCleaner_NormalizesResourceIndexedFilePaths()
    {
        Assert.Equal(
            @"C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE",
            TypeLibCleaner.NormalizeTypeLibFilePath(@"""C:\Program Files\Microsoft Office\root\Office16\EXCEL.EXE\1"""));
        Assert.Equal(
            @"C:\Program Files\Common Files\Microsoft Shared\OFFICE16\MSO.DLL",
            TypeLibCleaner.NormalizeTypeLibFilePath(@"C:\Program Files\Common Files\Microsoft Shared\OFFICE16\MSO.DLL,2"));
    }

    [Fact]
    public void TypeLibCleaner_RemovesDanglingVersionsAndPreservesExistingTargets()
    {
        var testRoot = @"Software\OfficeScrubC2R\Tests\TypeLib_" + Guid.NewGuid().ToString("N");
        var danglingGuid = "{11111111-1111-1111-1111-111111111111}";
        var liveGuid = "{22222222-2222-2222-2222-222222222222}";
        var existingFile = Path.Combine(Path.GetTempPath(), "OfficeScrubC2R_" + Guid.NewGuid().ToString("N") + ".tlb");
        File.WriteAllText(existingFile, "live");

        try
        {
            using (var k1 = Registry.CurrentUser.CreateSubKey(testRoot + @"\" + danglingGuid + @"\1.0\0\Win64"))
            {
                k1!.SetValue(string.Empty, @"C:\NonExistent\Office16\EXCEL.EXE\1");
            }

            using (var k2 = Registry.CurrentUser.CreateSubKey(testRoot + @"\" + liveGuid + @"\2.0\0\Win64"))
            {
                k2!.SetValue(string.Empty, existingFile);
            }

            var results = new TypeLibCleaner()
                .Clean(
                    is64BitOperatingSystem: false,
                    hive: RegistryHive.CurrentUser,
                    typeLibRootPath: testRoot,
                    typeLibGuids: new[] { danglingGuid, liveGuid })
                .ToList();

            using (var danglingRemaining = Registry.CurrentUser.OpenSubKey(testRoot + @"\" + danglingGuid))
            {
                Assert.Null(danglingRemaining);
            }

            using (var liveRemaining = Registry.CurrentUser.OpenSubKey(testRoot + @"\" + liveGuid + @"\2.0"))
            {
                Assert.NotNull(liveRemaining);
            }

            Assert.Contains(results, item =>
                item.Step == "TypeLib" &&
                item.Action == "DeleteTypeLib" &&
                item.Status == OperationStatus.Completed);
            Assert.Contains(results, item =>
                item.Step == "TypeLib" &&
                item.Action == "DeleteTypeLibVersion" &&
                item.Status == OperationStatus.Skipped);
        }
        finally
        {
            Registry.CurrentUser.DeleteSubKeyTree(testRoot, throwOnMissingSubKey: false);
            if (File.Exists(existingFile))
            {
                File.Delete(existingFile);
            }
        }
    }

    [Fact]
    public void ShortcutCleaner_UnpinsAndDeletesOfficeShortcutsWhileKeepingNonOfficeShortcuts()
    {
        var tempRoot = Path.Combine(Path.GetTempPath(), "OfficeScrubC2R.Tests", Guid.NewGuid().ToString("N"));
        var recentDir = Path.Combine(tempRoot, "RecentPlaces");
        Directory.CreateDirectory(recentDir);
        var wordLnk = Path.Combine(tempRoot, "Word.lnk");
        var notepadLnk = Path.Combine(tempRoot, "Notepad.lnk");
        var recentExcelLnk = Path.Combine(recentDir, "Excel.lnk");
        File.WriteAllText(wordLnk, "lnk");
        File.WriteAllText(notepadLnk, "lnk");
        File.WriteAllText(recentExcelLnk, "lnk");

        try
        {
            var unpinned = new List<string>();
            var cleaner = new ShortcutCleaner(
                deletePath: (path, step, action) =>
                {
                    File.Delete(path);
                    return OperationResult.Completed(step, action, "File", path, "Deleted");
                },
                shortcutTargetResolver: path => path.EndsWith("Word.lnk") || path.EndsWith("Excel.lnk")
                    ? @"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"
                    : @"C:\Windows\System32\notepad.exe",
                unpinAction: path => unpinned.Add(path));

            var results = cleaner.CleanShortcuts(new[] { tempRoot }).ToList();

            Assert.True(cleaner.RemovedAnyShortcuts);
            Assert.Contains(wordLnk, unpinned);
            Assert.False(File.Exists(wordLnk));
            Assert.True(File.Exists(notepadLnk));
            Assert.True(File.Exists(recentExcelLnk));
            Assert.Single(results);
        }
        finally
        {
            if (Directory.Exists(tempRoot))
            {
                Directory.Delete(tempRoot, recursive: true);
            }
        }
    }

    [Fact]
    public void ShortcutCleaner_ClearTaskBandDeletesTaskBandValues()
    {
        var testKey = @"Software\OfficeScrubC2R\Tests\Taskband_" + Guid.NewGuid().ToString("N");
        try
        {
            using (var key = Registry.CurrentUser.CreateSubKey(testKey))
            {
                key!.SetValue("Favorites", new byte[] { 1, 2, 3 });
                key.SetValue("FavoritesResolve", new byte[] { 4, 5, 6 });
            }

            var cleaner = new ShortcutCleaner((p, s, a) => OperationResult.Skipped(s, a, "File", p, "skip"));
            var results = cleaner.ClearTaskBand(Array.Empty<string>(), is64BitOperatingSystem: false, taskBandPath: testKey).ToList();

            using (var key = Registry.CurrentUser.OpenSubKey(testKey))
            {
                Assert.NotNull(key);
                Assert.Null(key!.GetValue("Favorites"));
                Assert.Null(key.GetValue("FavoritesResolve"));
            }

            Assert.Equal(2, results.Count(item => item.Action == "ClearTaskBand" && item.Status == OperationStatus.Completed));
        }
        finally
        {
            Registry.CurrentUser.DeleteSubKeyTree(testKey, throwOnMissingSubKey: false);
        }
    }

    [Fact]
    public void UserProfileRegistryLoader_LoadsUnloadedProfileHivesAndUnloadsOnDispose()
    {
        var tempRoot = Path.Combine(Path.GetTempPath(), "OfficeScrubC2R.Tests", Guid.NewGuid().ToString("N"));
        var unloadedProfile = Path.Combine(tempRoot, "OfflineUser");
        Directory.CreateDirectory(unloadedProfile);
        File.WriteAllText(Path.Combine(unloadedProfile, "NTUSER.DAT"), "hive");

        try
        {
            var runner = new RecordingCommandRunner();
            using (var loader = new UserProfileRegistryLoader(runner))
            {
                loader.LoadUnloadedUserHives(
                    is64BitOperatingSystem: true,
                    profilesOverride: new[]
                    {
                        ("S-1-5-21-1000-1000-1000-1001", tempRoot),
                        ("S-1-5-21-1000-1000-1000-1002", unloadedProfile)
                    },
                    alreadyLoadedSidsOverride: new[] { "S-1-5-21-1000-1000-1000-1001" });

                Assert.Contains("S-1-5-21-1000-1000-1000-1001", loader.ActiveUserHiveKeys);
                Assert.Contains("OfficeScrubC2R_S-1-5-21-1000-1000-1000-1002", loader.ActiveUserHiveKeys);
                Assert.Single(loader.MountedHiveKeys);
                Assert.Contains(runner.Invocations, inv =>
                    inv.FileName == "reg.exe" &&
                    inv.Arguments.StartsWith("load \"HKU\\OfficeScrubC2R_S-1-5-21-1000-1000-1000-1002\""));
            }

            Assert.Contains(runner.Invocations, inv =>
                inv.FileName == "reg.exe" &&
                inv.Arguments == "unload \"HKU\\OfficeScrubC2R_S-1-5-21-1000-1000-1000-1002\"");
        }
        finally
        {
            if (Directory.Exists(tempRoot))
            {
                Directory.Delete(tempRoot, recursive: true);
            }
        }
    }

    private sealed class RecordingCommandRunner : ICommandRunner
    {
        public List<CommandInvocation> Invocations { get; } = new List<CommandInvocation>();

        public IEnumerable<string> PowerShellScripts =>
            Invocations
                .Where(invocation => invocation.FileName == "powershell.exe")
                .Select(invocation => DecodePowerShellScript(invocation.Arguments));

        public CommandRunResult Run(string fileName, string arguments, int timeoutMilliseconds)
        {
            Invocations.Add(new CommandInvocation(fileName, arguments, timeoutMilliseconds));
            return new CommandRunResult(0, "removed");
        }

        private static string DecodePowerShellScript(string arguments)
        {
            const string marker = "-EncodedCommand ";
            var markerIndex = arguments.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
            Assert.True(markerIndex >= 0, "PowerShell command should use -EncodedCommand.");
            var encoded = arguments.Substring(markerIndex + marker.Length).Trim().Trim('"');
            return Encoding.Unicode.GetString(Convert.FromBase64String(encoded));
        }
    }

    private sealed class CommandInvocation
    {
        public CommandInvocation(string fileName, string arguments, int timeoutMilliseconds)
        {
            FileName = fileName;
            Arguments = arguments;
            TimeoutMilliseconds = timeoutMilliseconds;
        }

        public string FileName { get; }
        public string Arguments { get; }
        public int TimeoutMilliseconds { get; }
    }
}
