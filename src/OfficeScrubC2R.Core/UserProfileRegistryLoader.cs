using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.Win32;

namespace OfficeScrubC2R
{
    public sealed class UserProfileRegistryLoader : IDisposable
    {
        public static readonly string[] PerUserOfficeRegistryKeys =
        {
            @"SOFTWARE\Microsoft\Office\15.0\ClickToRun",
            @"SOFTWARE\Microsoft\Office\16.0\ClickToRun",
            @"SOFTWARE\Microsoft\Office\ClickToRun",
            @"Software\Microsoft\Office\15.0\Registration",
            @"Software\Microsoft\Office\16.0\Registration",
            @"Software\Microsoft\Office\Registration"
        };

        public static readonly (string SubKey, string ValueName)[] PerUserOfficeRegistryValues =
        {
            (@"SOFTWARE\Microsoft\Office\15.0\CleanC2R", "Rerun")
        };

        private readonly ICommandRunner _commandRunner;
        private readonly List<string> _activeUserHiveKeys = new List<string>();
        private readonly List<string> _mountedHiveKeys = new List<string>();
        private readonly List<OperationResult> _operations = new List<OperationResult>();
        private bool _disposed;

        public UserProfileRegistryLoader(ICommandRunner commandRunner)
        {
            _commandRunner = commandRunner ?? throw new ArgumentNullException(nameof(commandRunner));
        }

        public IReadOnlyList<string> ActiveUserHiveKeys => _activeUserHiveKeys;
        public IReadOnlyList<string> MountedHiveKeys => _mountedHiveKeys;
        public IReadOnlyList<OperationResult> Operations => _operations;

        public void LoadUnloadedUserHives(
            bool is64BitOperatingSystem,
            IEnumerable<(string Sid, string ProfilePath)>? profilesOverride = null,
            IEnumerable<string>? alreadyLoadedSidsOverride = null)
        {
            var loadedSids = new HashSet<string>(
                alreadyLoadedSidsOverride ?? GetLoadedUserSids(),
                StringComparer.OrdinalIgnoreCase);

            foreach (var sid in loadedSids)
            {
                if (!_activeUserHiveKeys.Contains(sid, StringComparer.OrdinalIgnoreCase))
                {
                    _activeUserHiveKeys.Add(sid);
                }
            }

            var profiles = profilesOverride ?? DiscoverLocalUserProfiles(is64BitOperatingSystem);
            foreach (var profile in profiles)
            {
                if (string.IsNullOrWhiteSpace(profile.Sid) || string.IsNullOrWhiteSpace(profile.ProfilePath))
                {
                    continue;
                }

                if (loadedSids.Contains(profile.Sid))
                {
                    continue;
                }

                var ntUserDat = Path.Combine(profile.ProfilePath, "NTUSER.DAT");
                if (!File.Exists(ntUserDat))
                {
                    continue;
                }

                var mountKey = "OfficeScrubC2R_" + SanitizeHiveKeyName(profile.Sid);
                var result = _commandRunner.Run(
                    "reg.exe",
                    "load \"HKU\\" + mountKey + "\" \"" + ntUserDat + "\"",
                    30000);

                if (result.ExitCode == 0)
                {
                    _mountedHiveKeys.Add(mountKey);
                    _activeUserHiveKeys.Add(mountKey);
                    _operations.Add(OperationResult.Completed(
                        "UserProfiles",
                        "LoadUserRegistryHive",
                        "RegistryHive",
                        @"HKU\" + mountKey,
                        "Loaded offline user registry hive from " + ntUserDat + ".",
                        RegistryHive.Users));
                }
                else
                {
                    _operations.Add(OperationResult.Skipped(
                        "UserProfiles",
                        "LoadUserRegistryHive",
                        "RegistryHive",
                        ntUserDat,
                        string.IsNullOrWhiteSpace(result.Output)
                            ? "Could not load offline user hive (exit code " + result.ExitCode + "); skipping."
                            : result.Output.Trim(),
                        RegistryHive.Users));
                }
            }
        }

        public IEnumerable<OperationResult> UnloadMountedHives()
        {
            if (_mountedHiveKeys.Count == 0)
            {
                yield break;
            }

            // Ensure any open .NET RegistryKey handles are finalized before unloading.
            GC.Collect();
            GC.WaitForPendingFinalizers();

            var toUnload = _mountedHiveKeys.ToList();
            _mountedHiveKeys.Clear();

            foreach (var mountKey in toUnload)
            {
                var result = _commandRunner.Run(
                    "reg.exe",
                    "unload \"HKU\\" + mountKey + "\"",
                    30000);

                if (result.ExitCode == 0)
                {
                    yield return OperationResult.Completed(
                        "UserProfiles",
                        "UnloadUserRegistryHive",
                        "RegistryHive",
                        @"HKU\" + mountKey,
                        "Unloaded temporary user registry hive.",
                        RegistryHive.Users);
                }
                else
                {
                    yield return new OperationResult
                    {
                        Step = "UserProfiles",
                        Action = "UnloadUserRegistryHive",
                        TargetKind = "RegistryHive",
                        Target = @"HKU\" + mountKey,
                        RegistryHive = RegistryHive.Users,
                        Status = OperationStatus.Failed,
                        Message = string.IsNullOrWhiteSpace(result.Output)
                            ? "Failed to unload temporary user hive (exit code " + result.ExitCode + ")."
                            : result.Output.Trim(),
                        Win32Error = result.ExitCode
                    };
                }
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            foreach (var operation in UnloadMountedHives())
            {
                _operations.Add(operation);
            }
        }

        public static IReadOnlyList<string> GetLoadedUserSids()
        {
            var sids = new List<string>();
            try
            {
                using (var usersKey = RegistryKey.OpenBaseKey(RegistryHive.Users, RegistryView.Default))
                {
                    foreach (var name in usersKey.GetSubKeyNames())
                    {
                        if (name.StartsWith("S-1-5-21-", StringComparison.OrdinalIgnoreCase) &&
                            !name.EndsWith("_Classes", StringComparison.OrdinalIgnoreCase))
                        {
                            sids.Add(name);
                        }
                    }
                }
            }
            catch
            {
                // Ignore HKU enumeration errors.
            }

            return sids;
        }

        public static IReadOnlyList<(string Sid, string ProfilePath)> DiscoverLocalUserProfiles(bool is64BitOperatingSystem)
        {
            var profiles = new List<(string Sid, string ProfilePath)>();
            try
            {
                var view = is64BitOperatingSystem ? RegistryView.Registry64 : RegistryView.Registry32;
                using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                using (var profileList = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList"))
                {
                    if (profileList == null)
                    {
                        return profiles;
                    }

                    foreach (var sid in profileList.GetSubKeyNames())
                    {
                        if (!sid.StartsWith("S-1-5-21-", StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        using (var profileKey = profileList.OpenSubKey(sid))
                        {
                            var imagePath = profileKey?.GetValue("ProfileImagePath") as string;
                            if (!string.IsNullOrWhiteSpace(imagePath))
                            {
                                var expanded = Environment.ExpandEnvironmentVariables(imagePath!).Trim();
                                profiles.Add((sid, expanded));
                            }
                        }
                    }
                }
            }
            catch
            {
                // Ignore ProfileList enumeration errors.
            }

            return profiles;
        }

        private static string SanitizeHiveKeyName(string value)
        {
            var chars = value
                .Select(c => char.IsLetterOrDigit(c) || c == '-' || c == '_' ? c : '_')
                .ToArray();
            return new string(chars);
        }
    }
}
