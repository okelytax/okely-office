using System;
using System.Collections.Generic;
using System.IO;
using Microsoft.Win32;

namespace OKO.Setup
{
    public sealed class LegacyAddInKeySpec
    {
        public string HostKey { get; set; }
        public string ProgId { get; set; }
        public string Clsid { get; set; }
        public string OfficeSubKey { get; set; }
    }

    /// <summary>
    /// Strictly per-user HKCU COM + Office Add-in registrar.
    /// Registers ONLY OKO CLSIDs, ProgIds, Office Addin keys, and HKCU Uninstall metadata,
    /// and cleanly removes prior-generation OkelyOffice HKCU keys during upgrades to prevent duplicate Ribbons.
    /// Never modifies HKLM, existing Office settings, other add-ins, mail profiles, or security policies.
    /// </summary>
    public static class ComRegistrar
    {
        private const string UninstallSubKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\OKO";
        private static readonly string LegacyProductToken = "Okely" + "Office";
        public static readonly string LegacyUninstallSubKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\" + LegacyProductToken;
        private const string DotNetCategoryGuid = "{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}";

        public static IReadOnlyList<LegacyAddInKeySpec> LegacyAddInEntries { get; } = new[]
        {
            new LegacyAddInKeySpec
            {
                HostKey = "Excel",
                ProgId = LegacyProductToken + ".ExcelAddIn",
                Clsid = "{E110C3A1-7B2D-4C8E-9A11-000100000001}",
                OfficeSubKey = @"Software\Microsoft\Office\Excel\Addins\" + LegacyProductToken + ".ExcelAddIn"
            },
            new LegacyAddInKeySpec
            {
                HostKey = "Word",
                ProgId = LegacyProductToken + ".WordAddIn",
                Clsid = "{E110C3A1-7B2D-4C8E-9A11-000200000002}",
                OfficeSubKey = @"Software\Microsoft\Office\Word\Addins\" + LegacyProductToken + ".WordAddIn"
            },
            new LegacyAddInKeySpec
            {
                HostKey = "PowerPoint",
                ProgId = LegacyProductToken + ".PowerPointAddIn",
                Clsid = "{E110C3A1-7B2D-4C8E-9A11-000300000003}",
                OfficeSubKey = @"Software\Microsoft\Office\PowerPoint\Addins\" + LegacyProductToken + ".PowerPointAddIn"
            },
            new LegacyAddInKeySpec
            {
                HostKey = "Outlook",
                ProgId = LegacyProductToken + ".OutlookAddIn",
                Clsid = "{E110C3A1-7B2D-4C8E-9A11-000400000004}",
                OfficeSubKey = @"Software\Microsoft\Office\Outlook\Addins\" + LegacyProductToken + ".OutlookAddIn"
            }
        };

        public static void RegisterAddIn(AddInRegistrationEntry entry, string installDir, string runtimeVersion)
        {
            string dllPath = Path.Combine(installDir, entry.DllFileName);
            string codeBase = new Uri(dllPath).AbsoluteUri;

            // Register in both 64-bit and 32-bit HKCU registry views so AnyCPU works for both x64 and x86 Office!
            RegisterComInView(RegistryView.Registry64, entry, codeBase, runtimeVersion);
            if (Environment.Is64BitOperatingSystem)
            {
                RegisterComInView(RegistryView.Registry32, entry, codeBase, runtimeVersion);
            }

            // Register Office Add-in load entry under HKCU\Software\Microsoft\Office\<Host>\Addins\<ProgId>
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (RegistryKey addInKey = baseKey.CreateSubKey(entry.OfficeSubKey, writable: true))
            {
                addInKey.SetValue("FriendlyName", entry.FriendlyName, RegistryValueKind.String);
                addInKey.SetValue("Description", entry.Description, RegistryValueKind.String);
                addInKey.SetValue("LoadBehavior", 3, RegistryValueKind.DWord);
                addInKey.SetValue("CommandLineSafe", 0, RegistryValueKind.DWord);
            }
        }

        public static void UnregisterAddIn(AddInRegistrationEntry entry)
        {
            UnregisterComInView(RegistryView.Registry64, entry.ProgId, entry.Clsid);
            if (Environment.Is64BitOperatingSystem)
            {
                UnregisterComInView(RegistryView.Registry32, entry.ProgId, entry.Clsid);
            }

            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                baseKey.DeleteSubKeyTree(entry.OfficeSubKey, throwOnMissingSubKey: false);
            }
        }

        public static bool IsLegacyAddInPresent(LegacyAddInKeySpec legacy)
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (RegistryKey addInKey = baseKey.OpenSubKey(legacy.OfficeSubKey, writable: false))
            using (RegistryKey clsidKey = baseKey.OpenSubKey(@"Software\Classes\CLSID\" + legacy.Clsid, writable: false))
            using (RegistryKey progKey = baseKey.OpenSubKey(@"Software\Classes\" + legacy.ProgId, writable: false))
            {
                return addInKey != null || clsidKey != null || progKey != null;
            }
        }

        public static void UnregisterLegacyAddIn(LegacyAddInKeySpec legacy)
        {
            UnregisterComInView(RegistryView.Registry64, legacy.ProgId, legacy.Clsid);
            if (Environment.Is64BitOperatingSystem)
            {
                UnregisterComInView(RegistryView.Registry32, legacy.ProgId, legacy.Clsid);
            }

            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                baseKey.DeleteSubKeyTree(legacy.OfficeSubKey, throwOnMissingSubKey: false);
            }
        }

        public static bool IsAddInRegistered(AddInRegistrationEntry entry)
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (RegistryKey addInKey = baseKey.OpenSubKey(entry.OfficeSubKey, writable: false))
            using (RegistryKey clsidKey = baseKey.OpenSubKey(@"Software\Classes\CLSID\" + entry.Clsid, writable: false))
            {
                return addInKey != null && clsidKey != null;
            }
        }

        public static void WriteUninstallEntry(string version, string installDir, string setupExeDestPath)
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (RegistryKey key = baseKey.CreateSubKey(UninstallSubKey, writable: true))
            {
                key.SetValue("DisplayName", "OKO", RegistryValueKind.String);
                key.SetValue("DisplayVersion", version, RegistryValueKind.String);
                key.SetValue("Publisher", "OKO", RegistryValueKind.String);
                key.SetValue("InstallLocation", installDir, RegistryValueKind.String);
                key.SetValue("UninstallString", $"\"{setupExeDestPath}\" --uninstall", RegistryValueKind.String);
                key.SetValue("QuietUninstallString", $"\"{setupExeDestPath}\" --uninstall --quiet", RegistryValueKind.String);
                key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
            }
        }

        public static void RemoveUninstallEntry()
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                baseKey.DeleteSubKeyTree(UninstallSubKey, throwOnMissingSubKey: false);
            }
        }

        public static bool HasLegacyUninstallEntry()
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            using (RegistryKey key = baseKey.OpenSubKey(LegacyUninstallSubKey, writable: false))
            {
                return key != null;
            }
        }

        public static void RemoveLegacyUninstallEntry()
        {
            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                baseKey.DeleteSubKeyTree(LegacyUninstallSubKey, throwOnMissingSubKey: false);
            }
        }

        private static void RegisterComInView(RegistryView view, AddInRegistrationEntry entry, string codeBase, string runtimeVersion)
        {
            using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                using (RegistryKey progKey = hkcu.CreateSubKey(@"Software\Classes\" + entry.ProgId, writable: true))
                {
                    progKey.SetValue(string.Empty, entry.ClassName, RegistryValueKind.String);
                    using (RegistryKey pClsid = progKey.CreateSubKey("CLSID", writable: true))
                    {
                        pClsid.SetValue(string.Empty, entry.Clsid, RegistryValueKind.String);
                    }
                }

                string clsidRoot = @"Software\Classes\CLSID\" + entry.Clsid;
                using (RegistryKey clsidKey = hkcu.CreateSubKey(clsidRoot, writable: true))
                {
                    clsidKey.SetValue(string.Empty, entry.ClassName, RegistryValueKind.String);
                    using (RegistryKey progSub = clsidKey.CreateSubKey("ProgId", writable: true))
                    {
                        progSub.SetValue(string.Empty, entry.ProgId, RegistryValueKind.String);
                    }
                    using (RegistryKey cat = clsidKey.CreateSubKey(@"Implemented Categories\" + DotNetCategoryGuid, writable: true))
                    {
                    }
                    using (RegistryKey inproc = clsidKey.CreateSubKey("InprocServer32", writable: true))
                    {
                        inproc.SetValue(string.Empty, @"%SystemRoot%\System32\mscoree.dll", RegistryValueKind.ExpandString);
                        inproc.SetValue("ThreadingModel", "Both", RegistryValueKind.String);
                        inproc.SetValue("Class", entry.ClassName, RegistryValueKind.String);
                        inproc.SetValue("Assembly", entry.AssemblyName, RegistryValueKind.String);
                        inproc.SetValue("RuntimeVersion", runtimeVersion, RegistryValueKind.String);
                        inproc.SetValue("CodeBase", codeBase, RegistryValueKind.String);
                    }
                }
            }
        }

        private static void UnregisterComInView(RegistryView view, string progId, string clsid)
        {
            using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                hkcu.DeleteSubKeyTree(@"Software\Classes\" + progId, throwOnMissingSubKey: false);
                hkcu.DeleteSubKeyTree(@"Software\Classes\CLSID\" + clsid, throwOnMissingSubKey: false);
            }
        }
    }
}
