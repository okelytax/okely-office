using System;
using System.IO;
using Microsoft.Win32;

namespace OkelyOffice.Setup
{
    /// <summary>
    /// Strictly per-user HKCU COM + Office Add-in registrar.
    /// Registers ONLY OkelyOffice CLSIDs, ProgIds, Office Addin keys, and HKCU Uninstall metadata.
    /// Never modifies HKLM, existing Office settings, other add-ins, mail profiles, or security policies.
    /// </summary>
    public static class ComRegistrar
    {
        private const string UninstallSubKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\OkelyOffice";
        private const string DotNetCategoryGuid = "{62C8FE65-4EBB-45E7-B440-6E39B2CDBF29}";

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
            UnregisterComInView(RegistryView.Registry64, entry);
            if (Environment.Is64BitOperatingSystem)
            {
                UnregisterComInView(RegistryView.Registry32, entry);
            }

            using (RegistryKey baseKey = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry64))
            {
                baseKey.DeleteSubKeyTree(entry.OfficeSubKey, throwOnMissingSubKey: false);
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
                key.SetValue("DisplayName", "Okely Office", RegistryValueKind.String);
                key.SetValue("DisplayVersion", version, RegistryValueKind.String);
                key.SetValue("Publisher", "Okely Office", RegistryValueKind.String);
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
                        inproc.SetValue(string.Empty, "mscoree.dll", RegistryValueKind.String);
                        inproc.SetValue("ThreadingModel", "Both", RegistryValueKind.String);
                        inproc.SetValue("Class", entry.ClassName, RegistryValueKind.String);
                        inproc.SetValue("Assembly", entry.AssemblyName, RegistryValueKind.String);
                        inproc.SetValue("RuntimeVersion", runtimeVersion, RegistryValueKind.String);
                        inproc.SetValue("CodeBase", codeBase, RegistryValueKind.String);
                    }
                }
            }
        }

        private static void UnregisterComInView(RegistryView view, AddInRegistrationEntry entry)
        {
            using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            {
                hkcu.DeleteSubKeyTree(@"Software\Classes\" + entry.ProgId, throwOnMissingSubKey: false);
                hkcu.DeleteSubKeyTree(@"Software\Classes\CLSID\" + entry.Clsid, throwOnMissingSubKey: false);
            }
        }
    }
}
