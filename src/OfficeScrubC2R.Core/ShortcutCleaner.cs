using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Win32;

namespace OfficeScrubC2R
{
    public sealed class ShortcutCleaner
    {
        public const string TaskBandRelativePath = @"Software\Microsoft\Windows\CurrentVersion\Explorer\Taskband";

        private static readonly string[] TaskBandValueNames =
        {
            "Favorites",
            "FavoritesRemovedChanges",
            "FavoritesChanges",
            "FavoritesResolve",
            "FavoritesVersion"
        };

        private static readonly HashSet<string> UnpinVerbs = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "unpin from taskbar",
            "unpin from start menu",
            "unpin from start",
            "von taskleiste lösen",
            "vom startmenü lösen",
            "détacher de la barre des tâches",
            "désépingler du menu démarrer",
            "desanclar de la barra de tareas",
            "desanclar del menú inicio",
            "rimuovi dalla barra delle applicazioni",
            "van de taakbalk losmaken",
            "van het menu start losmaken"
        };

        private readonly Func<string, string, string, OperationResult> _deletePath;
        private readonly Func<string, string?> _shortcutTargetResolver;
        private readonly Action<string> _unpinAction;

        public ShortcutCleaner(
            Func<string, string, string, OperationResult> deletePath,
            Func<string, string?>? shortcutTargetResolver = null,
            Action<string>? unpinAction = null)
        {
            _deletePath = deletePath ?? throw new ArgumentNullException(nameof(deletePath));
            _shortcutTargetResolver = shortcutTargetResolver ?? ResolveShortcutTargetCom;
            _unpinAction = unpinAction ?? TryUnpinShortcutCom;
        }

        public bool RemovedAnyShortcuts { get; private set; }

        public IEnumerable<OperationResult> CleanShortcuts(IEnumerable<string>? roots = null)
        {
            var searchRoots = roots ?? DiscoverDefaultShortcutRoots();
            foreach (var root in searchRoots.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (string.IsNullOrWhiteSpace(root) || !Directory.Exists(root))
                {
                    continue;
                }

                foreach (var result in CleanFolderRecursive(root))
                {
                    yield return result;
                }
            }
        }

        public IEnumerable<OperationResult> ClearTaskBand(
            IEnumerable<string> userHiveKeys,
            bool is64BitOperatingSystem,
            string taskBandPath = TaskBandRelativePath)
        {
            var views = is64BitOperatingSystem
                ? new[] { RegistryView.Registry64, RegistryView.Registry32 }
                : new[] { RegistryView.Registry32 };

            foreach (var result in ClearTaskBandInHive(RegistryHive.CurrentUser, taskBandPath, views))
            {
                yield return result;
            }

            foreach (var userKey in userHiveKeys.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (string.IsNullOrWhiteSpace(userKey))
                {
                    continue;
                }

                var subKey = userKey.Trim('\\') + @"\" + taskBandPath.TrimStart('\\');
                foreach (var result in ClearTaskBandInHive(RegistryHive.Users, subKey, views))
                {
                    yield return result;
                }
            }
        }

        public static bool IsOfficeShortcutTarget(string? targetPath)
        {
            if (string.IsNullOrWhiteSpace(targetPath))
            {
                return false;
            }

            var value = targetPath!;
            var braceIndex = value.IndexOf('{');
            if (braceIndex >= 0 && value.Length >= braceIndex + 38)
            {
                var potentialGuid = value.Substring(braceIndex, 38);
                if (OfficeScope.IsInScope(potentialGuid))
                {
                    return true;
                }
            }

            return OfficeScope.IsC2RPath(value);
        }

        public static IEnumerable<string> DiscoverDefaultShortcutRoots(IEnumerable<string>? profileRoots = null)
        {
            var roots = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            var commonStartMenu = Environment.GetFolderPath(Environment.SpecialFolder.CommonPrograms);
            if (!string.IsNullOrWhiteSpace(commonStartMenu))
            {
                roots.Add(commonStartMenu);
            }

            var commonDesktop = Environment.GetFolderPath(Environment.SpecialFolder.CommonDesktopDirectory);
            if (!string.IsNullOrWhiteSpace(commonDesktop))
            {
                roots.Add(commonDesktop);
            }

            var profiles = profileRoots ?? LicensingCleaner.DiscoverUserProfileRoots();
            foreach (var profile in profiles)
            {
                if (string.IsNullOrWhiteSpace(profile))
                {
                    continue;
                }

                var trimmed = profile.Trim();
                roots.Add(Path.Combine(trimmed, "AppData", "Roaming", "Microsoft", "Windows", "Start Menu", "Programs"));
                roots.Add(Path.Combine(trimmed, "Desktop"));
                roots.Add(Path.Combine(trimmed, "AppData", "Roaming", "Microsoft", "Internet Explorer", "Quick Launch", "User Pinned", "TaskBar"));
                roots.Add(Path.Combine(trimmed, "AppData", "Roaming", "Microsoft", "Internet Explorer", "Quick Launch", "User Pinned", "StartMenu"));
            }

            return roots;
        }

        private IEnumerable<OperationResult> CleanFolderRecursive(string folderPath)
        {
            if (IsReparsePoint(folderPath))
            {
                yield break;
            }

            IEnumerable<string> subFolders;
            try
            {
                subFolders = Directory.GetDirectories(folderPath);
            }
            catch
            {
                yield break;
            }

            foreach (var subFolder in subFolders)
            {
                foreach (var result in CleanFolderRecursive(subFolder))
                {
                    yield return result;
                }
            }

            IEnumerable<string> files;
            try
            {
                files = Directory.GetFiles(folderPath, "*.lnk");
            }
            catch
            {
                yield break;
            }

            foreach (var file in files)
            {
                if (file.IndexOf("recentplaces", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    continue;
                }

                string? targetPath;
                try
                {
                    targetPath = _shortcutTargetResolver(file);
                }
                catch
                {
                    continue;
                }

                if (!IsOfficeShortcutTarget(targetPath))
                {
                    continue;
                }

                try
                {
                    _unpinAction(file);
                }
                catch
                {
                    // Unpin is best-effort; proceed to delete the shortcut file itself.
                }

                var deleteResult = _deletePath(file, "Shortcuts", "DeleteOfficeShortcut");
                if (deleteResult.Status == OperationStatus.Completed ||
                    deleteResult.Status == OperationStatus.ScheduledForReboot)
                {
                    RemovedAnyShortcuts = true;
                }

                yield return deleteResult;
            }
        }

        private static IEnumerable<OperationResult> ClearTaskBandInHive(
            RegistryHive hive,
            string subKeyPath,
            IEnumerable<RegistryView> views)
        {
            var results = new List<OperationResult>();

            foreach (var view in views)
            {
                try
                {
                    using (var baseKey = RegistryKey.OpenBaseKey(hive, view))
                    using (var key = baseKey.OpenSubKey(subKeyPath, writable: true))
                    {
                        if (key == null)
                        {
                            continue;
                        }

                        foreach (var valueName in TaskBandValueNames)
                        {
                            if (key.GetValue(valueName) == null)
                            {
                                continue;
                            }

                            key.DeleteValue(valueName, throwOnMissingValue: false);
                            results.Add(OperationResult.Completed(
                                "Shortcuts",
                                "ClearTaskBand",
                                "RegistryValue",
                                hive + @"\" + subKeyPath + ":" + valueName,
                                "Cleared pinned Taskband registry value.",
                                hive,
                                view));
                        }
                    }
                }
                catch (Exception exception)
                {
                    results.Add(OperationResult.FromException(
                        "Shortcuts",
                        "ClearTaskBand",
                        "RegistryKey",
                        hive + @"\" + subKeyPath,
                        exception,
                        hive,
                        view));
                }
            }

            return results;
        }

        private static bool IsReparsePoint(string path)
        {
            try
            {
                var attributes = File.GetAttributes(path);
                return (attributes & FileAttributes.ReparsePoint) == FileAttributes.ReparsePoint;
            }
            catch
            {
                return true;
            }
        }

        private static string? ResolveShortcutTargetCom(string lnkPath)
        {
            object? shell = null;
            object? shortcut = null;
            try
            {
                var shellType = Type.GetTypeFromProgID("WScript.Shell");
                if (shellType == null)
                {
                    return null;
                }

                shell = Activator.CreateInstance(shellType);
                if (shell == null)
                {
                    return null;
                }

                shortcut = shellType.InvokeMember(
                    "CreateShortcut",
                    BindingFlags.InvokeMethod,
                    null,
                    shell,
                    new object[] { lnkPath });

                if (shortcut == null)
                {
                    return null;
                }

                return shortcut.GetType().InvokeMember(
                    "TargetPath",
                    BindingFlags.GetProperty,
                    null,
                    shortcut,
                    null) as string;
            }
            finally
            {
                ReleaseComObject(shortcut);
                ReleaseComObject(shell);
            }
        }

        private static void TryUnpinShortcutCom(string lnkPath)
        {
            var directory = Path.GetDirectoryName(lnkPath);
            var fileName = Path.GetFileName(lnkPath);
            if (string.IsNullOrWhiteSpace(directory) || string.IsNullOrWhiteSpace(fileName))
            {
                return;
            }

            object? shellApp = null;
            object? folder = null;
            object? folderItem = null;
            object? verbs = null;
            try
            {
                var shellAppType = Type.GetTypeFromProgID("Shell.Application");
                if (shellAppType == null)
                {
                    return;
                }

                shellApp = Activator.CreateInstance(shellAppType);
                if (shellApp == null)
                {
                    return;
                }

                folder = shellAppType.InvokeMember(
                    "NameSpace",
                    BindingFlags.InvokeMethod,
                    null,
                    shellApp,
                    new object[] { directory! });
                if (folder == null)
                {
                    return;
                }

                folderItem = folder.GetType().InvokeMember(
                    "ParseName",
                    BindingFlags.InvokeMethod,
                    null,
                    folder,
                    new object[] { fileName! });
                if (folderItem == null)
                {
                    return;
                }

                verbs = folderItem.GetType().InvokeMember(
                    "Verbs",
                    BindingFlags.InvokeMethod,
                    null,
                    folderItem,
                    null);
                if (verbs is System.Collections.IEnumerable verbList)
                {
                    foreach (var verb in verbList)
                    {
                        if (verb == null)
                        {
                            continue;
                        }

                        try
                        {
                            var rawName = verb.GetType().InvokeMember(
                                "Name",
                                BindingFlags.GetProperty,
                                null,
                                verb,
                                null) as string;
                            if (string.IsNullOrWhiteSpace(rawName))
                            {
                                continue;
                            }

                            var normalized = rawName!.Replace("&", string.Empty).Trim();
                            if (UnpinVerbs.Contains(normalized))
                            {
                                verb.GetType().InvokeMember(
                                    "DoIt",
                                    BindingFlags.InvokeMethod,
                                    null,
                                    verb,
                                    null);
                            }
                        }
                        finally
                        {
                            ReleaseComObject(verb);
                        }
                    }
                }
            }
            finally
            {
                ReleaseComObject(verbs);
                ReleaseComObject(folderItem);
                ReleaseComObject(folder);
                ReleaseComObject(shellApp);
            }
        }

        private static void ReleaseComObject(object? comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject))
            {
                try
                {
                    Marshal.FinalReleaseComObject(comObject);
                }
                catch
                {
                    // Ignore release errors during cleanup.
                }
            }
        }
    }
}
