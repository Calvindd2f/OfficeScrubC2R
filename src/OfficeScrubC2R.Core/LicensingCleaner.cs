using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using Microsoft.Win32;

namespace OfficeScrubC2R
{
    public sealed class LicensingCleaner
    {
        public const string OfficeApplicationId = "0ff1ce15-a989-479d-af46-f275c6370663";

        private readonly ICommandRunner _commandRunner;
        private readonly Func<string, string, string, OperationResult> _deletePath;

        public LicensingCleaner(
            ICommandRunner commandRunner,
            Func<string, string, string, OperationResult> deletePath)
        {
            _commandRunner = commandRunner ?? throw new ArgumentNullException(nameof(commandRunner));
            _deletePath = deletePath ?? throw new ArgumentNullException(nameof(deletePath));
        }

        public IEnumerable<OperationResult> CleanAll(IEnumerable<string>? profileRoots = null)
        {
            yield return RunCleanOspp();

            foreach (var path in GetVNextLicenseCachePaths(profileRoots))
            {
                yield return _deletePath(path, "Licensing", "DeleteLicenseCache");
            }
        }

        public OperationResult RunCleanOspp()
        {
            var script = CreateCleanOsppScript();
            var encoded = Convert.ToBase64String(Encoding.Unicode.GetBytes(script));
            var runResult = _commandRunner.Run(
                "powershell.exe",
                "-NoProfile -NonInteractive -ExecutionPolicy Bypass -EncodedCommand " + encoded,
                60000);

            if (runResult.ExitCode == 0)
            {
                var message = string.IsNullOrWhiteSpace(runResult.Output)
                    ? "Completed Office Software Protection Platform (OSPP/SPP) license cleanup."
                    : runResult.Output.Trim();
                return OperationResult.Completed(
                    "Licensing",
                    "CleanOSPP",
                    "SoftwareLicensingProduct",
                    OfficeApplicationId,
                    message);
            }

            return new OperationResult
            {
                Step = "Licensing",
                Action = "CleanOSPP",
                TargetKind = "SoftwareLicensingProduct",
                Target = OfficeApplicationId,
                Status = OperationStatus.Failed,
                Message = string.IsNullOrWhiteSpace(runResult.Output)
                    ? "OSPP/SPP license cleanup failed with exit code " + runResult.ExitCode + "."
                    : runResult.Output.Trim(),
                Win32Error = runResult.ExitCode
            };
        }

        public static IEnumerable<string> GetVNextLicenseCachePaths(IEnumerable<string>? profileRoots = null)
        {
            var targets = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            var roots = profileRoots ?? DiscoverUserProfileRoots();
            foreach (var profileRoot in roots)
            {
                if (string.IsNullOrWhiteSpace(profileRoot))
                {
                    continue;
                }

                var trimmed = profileRoot.Trim();
                targets.Add(Path.Combine(trimmed, "AppData", "Local", "Microsoft", "Office", "Licenses"));
                targets.Add(Path.Combine(trimmed, "AppData", "Local", "Microsoft", "Office", "15.0", "Licensing"));
                targets.Add(Path.Combine(trimmed, "AppData", "Local", "Microsoft", "Office", "16.0", "Licensing"));
            }

            if (profileRoots == null)
            {
                var localAppData = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (!string.IsNullOrWhiteSpace(localAppData))
                {
                    targets.Add(Path.Combine(localAppData, "Microsoft", "Office", "Licenses"));
                    targets.Add(Path.Combine(localAppData, "Microsoft", "Office", "15.0", "Licensing"));
                    targets.Add(Path.Combine(localAppData, "Microsoft", "Office", "16.0", "Licensing"));
                }

                var programData = Environment.GetFolderPath(Environment.SpecialFolder.CommonApplicationData);
                if (!string.IsNullOrWhiteSpace(programData))
                {
                    targets.Add(Path.Combine(programData, "Microsoft", "Office", "Licenses"));
                }
            }

            return targets;
        }

        public static IReadOnlyList<string> DiscoverUserProfileRoots()
        {
            var roots = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            try
            {
                var view = Environment.Is64BitOperatingSystem ? RegistryView.Registry64 : RegistryView.Registry32;
                using (var baseKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                using (var profileList = baseKey.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList"))
                {
                    if (profileList != null)
                    {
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
                                    if (Directory.Exists(expanded))
                                    {
                                        roots.Add(expanded);
                                    }
                                }
                            }
                        }
                    }
                }
            }
            catch
            {
                // Fall back to current user profile below if ProfileList cannot be read.
            }

            var currentProfile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
            if (!string.IsNullOrWhiteSpace(currentProfile) && Directory.Exists(currentProfile))
            {
                roots.Add(currentProfile);
            }

            return roots.ToList();
        }

        internal static string CreateCleanOsppScript()
        {
            return string.Join(Environment.NewLine, new[]
            {
                "$ErrorActionPreference = 'Stop'",
                "$officeAppId = '" + OfficeApplicationId + "'",
                "$removed = 0",
                "$filter = \"ApplicationId = '$officeAppId' AND PartialProductKey IS NOT NULL\"",
                "try {",
                "  $products = @(Get-CimInstance -ClassName SoftwareLicensingProduct -Filter $filter -ErrorAction Stop)",
                "} catch {",
                "  $products = @(Get-WmiObject -Class SoftwareLicensingProduct -Filter $filter -ErrorAction SilentlyContinue)",
                "}",
                "foreach ($product in $products) {",
                "  if ($null -ne $product -and -not [string]::IsNullOrWhiteSpace($product.ProductKeyID)) {",
                "    try {",
                "      if ($product.PSObject.Methods['UninstallProductKey']) {",
                "        $null = $product.UninstallProductKey($product.ProductKeyID)",
                "      } else {",
                "        $null = Invoke-CimMethod -InputObject $product -MethodName UninstallProductKey -Arguments @{ ProductKeyID = $product.ProductKeyID }",
                "      }",
                "      $removed++",
                "    } catch {",
                "      Write-Output \"Failed to uninstall product key $($product.PartialProductKey): $($_.Exception.Message)\"",
                "    }",
                "  }",
                "}",
                "if ($removed -eq 0) {",
                "  Write-Output 'No installed Office SPP/OSPP product keys were found.'",
                "} else {",
                "  Write-Output \"Uninstalled $removed Office SPP/OSPP product key(s).\"",
                "}"
            });
        }
    }
}
