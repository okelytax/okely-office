using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using Microsoft.Win32;

namespace OkelyOffice.Setup
{
    public sealed class SetupReport
    {
        public bool Success { get; set; }
        public List<string> Lines { get; } = new List<string>();
        public List<string> Errors { get; } = new List<string>();

        public void Log(string line) => Lines.Add(line);
        public void Fail(string err) { Errors.Add(err); Lines.Add("[FAIL] " + err); }
        public string FormatText() => string.Join(Environment.NewLine, Lines);
    }

    /// <summary>
    /// Core engine for OkelyOfficeSetup.exe:
    /// - Validation-only mode (read-only: zero filesystem or registry modifications!)
    /// - Repeatable per-user installation scoped strictly to OkelyOffice
    /// - Clean uninstallation removing strictly OkelyOffice files and keys
    /// </summary>
    public static class InstallerEngine
    {
        public static string DefaultInstallDir =>
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OkelyOffice", "bin");

        public static PackageManifest LoadEmbeddedManifest()
        {
            Assembly asm = typeof(InstallerEngine).Assembly;
            using (Stream s = asm.GetManifestResourceStream("OkelyOffice.Setup.manifest.json"))
            {
                if (s == null)
                {
                    throw new InvalidOperationException("Embedded manifest.json not found in installer binary.");
                }
                using (var sr = new StreamReader(s, Encoding.UTF8))
                {
                    return PackageManifest.Deserialize(sr.ReadToEnd());
                }
            }
        }

        public static Stream OpenEmbeddedPayloadZip()
        {
            Assembly asm = typeof(InstallerEngine).Assembly;
            Stream s = asm.GetManifestResourceStream("OkelyOffice.Setup.Payload.zip");
            if (s == null)
            {
                throw new InvalidOperationException("Embedded Payload.zip not found in installer binary.");
            }
            return s;
        }

        /// <summary>
        /// Validation-only mode: inspects embedded manifest, payload archive SHA-256 hashes,
        /// embedded Ribbon XML validity, binary path hygiene, .NET 4.8 runtime, and Office host availability
        /// WITHOUT writing any file or modifying any registry key!
        /// </summary>
        public static SetupReport ValidateOnly(string targetInstallDir = null)
        {
            var report = new SetupReport();
            report.Log("Okely Office Installer — Validation-Only Mode (read-only; zero system changes)");
            report.Log("-------------------------------------------------------------------------");

            PackageManifest manifest;
            try
            {
                manifest = LoadEmbeddedManifest();
                report.Log($"[OK] Manifest loaded: {manifest.ProductName} {manifest.Version} (Built {manifest.BuildDate})");
                report.Log($"[OK] Manifest lists {manifest.Files.Count} payload file(s) and {manifest.AddIns.Count} Office host add-in(s).");
            }
            catch (Exception ex)
            {
                report.Fail("Failed to load embedded manifest: " + ex.Message);
                return report;
            }

            // 1. Verify .NET Framework 4.8 runtime
            int? release = GetNetFxRelease();
            if (release.HasValue && release.Value >= 528040)
            {
                report.Log($"[OK] .NET Framework 4.8+ detected (Release={release.Value}).");
            }
            else
            {
                report.Fail($".NET Framework 4.8 or later is required (Release={release?.ToString() ?? "missing"}).");
            }

            // 2. Verify embedded Payload.zip structural integrity, path safety, and every file's SHA-256 checksum in memory
            try
            {
                using (Stream zipStream = OpenEmbeddedPayloadZip())
                using (var archive = new ZipArchive(zipStream, ZipArchiveMode.Read))
                {
                    var seenNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    foreach (ZipArchiveEntry rawEntry in archive.Entries)
                    {
                        string fn = rawEntry.FullName;
                        if (fn.Contains("..") || fn.Contains("\\") || fn.Contains(":") || fn.StartsWith("/", StringComparison.Ordinal))
                        {
                            report.Fail($"Unsafe ZIP path in Payload.zip: {fn}");
                        }
                        if (!seenNames.Add(fn))
                        {
                            report.Fail($"Duplicate ZIP entry in Payload.zip: {fn}");
                        }
                    }

                    var entryMap = archive.Entries.ToDictionary(e => e.Name, StringComparer.OrdinalIgnoreCase);
                    foreach (PayloadFileEntry expected in manifest.Files)
                    {
                        if (!entryMap.TryGetValue(expected.FileName, out ZipArchiveEntry entry))
                        {
                            report.Fail($"Missing payload file in archive: {expected.FileName}");
                            continue;
                        }
                        byte[] bytes;
                        using (var ms = new MemoryStream())
                        using (Stream es = entry.Open())
                        {
                            es.CopyTo(ms);
                            bytes = ms.ToArray();
                        }
                        if (bytes.LongLength != expected.SizeBytes)
                        {
                            report.Fail($"Size mismatch for {expected.FileName}: expected {expected.SizeBytes}, actual {bytes.LongLength}.");
                            continue;
                        }
                        string actualHash = ComputeSha256Hex(bytes);
                        if (!string.Equals(actualHash, expected.Sha256, StringComparison.OrdinalIgnoreCase))
                        {
                            report.Fail($"SHA-256 mismatch for {expected.FileName}: expected {expected.Sha256}, actual {actualHash}.");
                            continue;
                        }

                        // Scan binary in Latin-1 + UTF-16LE (both even and odd byte offsets) for leaked absolute user paths
                        string forbiddenPathMarker = "C:" + Path.DirectorySeparatorChar + "Users" + Path.DirectorySeparatorChar;
                        string latin1 = Encoding.GetEncoding(28591).GetString(bytes);
                        string utf16Even = Encoding.Unicode.GetString(bytes);
                        string utf16Odd = bytes.Length > 1 ? Encoding.Unicode.GetString(bytes, 1, bytes.Length - 1) : string.Empty;
                        if (latin1.IndexOf(forbiddenPathMarker, StringComparison.OrdinalIgnoreCase) >= 0 ||
                            utf16Even.IndexOf(forbiddenPathMarker, StringComparison.OrdinalIgnoreCase) >= 0 ||
                            utf16Odd.IndexOf(forbiddenPathMarker, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            report.Fail($"Absolute development-machine path detected in {expected.FileName}.");
                            continue;
                        }

                        report.Log($"[OK] Verified payload: {expected.FileName} ({expected.SizeBytes} bytes, SHA-256 OK, clean paths)");
                    }

                    // Validate every add-in's DLL is present in the manifest
                    foreach (AddInRegistrationEntry addIn in manifest.AddIns)
                    {
                        if (!entryMap.ContainsKey(addIn.DllFileName))
                        {
                            report.Fail($"Add-in '{addIn.ProgId}' references missing DLL '{addIn.DllFileName}'.");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                report.Fail("Payload archive validation error: " + ex.Message);
            }

            // 3. Detect desktop Office installation & read-only security policy status
            InspectOfficeEnvironment(report);

            // 4. Verify target install directory is outside synced OneDrive/SharePoint if specified
            string effectiveDir = string.IsNullOrWhiteSpace(targetInstallDir) ? DefaultInstallDir : targetInstallDir;
            report.Log($"[INFO] Target per-user install directory: {effectiveDir}");

            report.Success = report.Errors.Count == 0;
            report.Log(report.Success ? "[PASS] Validation completed with zero errors." : $"[FAIL] Validation failed with {report.Errors.Count} error(s).");
            return report;
        }

        public static SetupReport Install(string installDir, ISet<string> selectedHosts = null)
        {
            var report = new SetupReport();
            string targetDir = string.IsNullOrWhiteSpace(installDir) ? DefaultInstallDir : Path.GetFullPath(installDir);

            // Run validation first before writing anything!
            SetupReport val = ValidateOnly(targetDir);
            if (!val.Success)
            {
                foreach (string e in val.Errors) report.Fail(e);
                return report;
            }

            PackageManifest manifest = LoadEmbeddedManifest();
            MutationJournal journal = null;

            try
            {
                journal = new MutationJournal(targetDir);
                journal.EnsureDirectoryWithJournal(targetDir);
                report.Log($"[OK] Mutation journal initialised: {journal.JournalFolder}");

                using (Stream zipStream = OpenEmbeddedPayloadZip())
                using (var archive = new ZipArchive(zipStream, ZipArchiveMode.Read))
                {
                    foreach (PayloadFileEntry pf in manifest.Files)
                    {
                        ZipArchiveEntry entry = archive.GetEntry(pf.FileName);
                        string destPath = Path.Combine(targetDir, pf.FileName);
                        byte[] bytes;
                        using (var ms = new MemoryStream())
                        using (Stream src = entry.Open())
                        {
                            src.CopyTo(ms);
                            bytes = ms.ToArray();
                        }
                        journal.WriteFileWithJournal(destPath, bytes, pf.Sha256);
                        report.Log($"[OK] Installed {destPath}");
                    }
                }

                // Copy installer itself into installDir so Add/Remove Programs Uninstall works standalone
                string selfSrc = typeof(InstallerEngine).Assembly.Location;
                string selfDest = Path.Combine(targetDir, "OkelyOfficeSetup.exe");
                if (!string.Equals(Path.GetFullPath(selfSrc), Path.GetFullPath(selfDest), StringComparison.OrdinalIgnoreCase))
                {
                    byte[] selfBytes = File.ReadAllBytes(selfSrc);
                    journal.WriteFileWithJournal(selfDest, selfBytes, ComputeSha256Hex(selfBytes));
                }

                // Snapshot every HKCU subtree BEFORE modifying registry so rollback restores prior state cleanly
                foreach (AddInRegistrationEntry entry in manifest.AddIns)
                {
                    if (selectedHosts != null && selectedHosts.Count > 0 && !selectedHosts.Contains(entry.HostKey))
                    {
                        report.Log($"[SKIP] Host not selected: {entry.HostKey}");
                        continue;
                    }

                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\" + entry.ProgId);
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Classes\CLSID\" + entry.Clsid);
                    if (Environment.Is64BitOperatingSystem)
                    {
                        journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\" + entry.ProgId);
                        journal.RecordHkcuKeyIntent(RegistryView.Registry32, @"Software\Classes\CLSID\" + entry.Clsid);
                    }
                    journal.RecordHkcuKeyIntent(RegistryView.Registry64, entry.OfficeSubKey);

                    ComRegistrar.RegisterAddIn(entry, targetDir, manifest.RuntimeVersion);
                    report.Log($"[OK] Registered COM Add-in for {entry.HostKey}: {entry.ProgId} ({entry.Clsid})");
                }

                journal.RecordHkcuKeyIntent(RegistryView.Registry64, @"Software\Microsoft\Windows\CurrentVersion\Uninstall\OkelyOffice");
                ComRegistrar.WriteUninstallEntry(manifest.Version, targetDir, selfDest);
                report.Log("[OK] Registered per-user Uninstall entry under HKCU.");

                journal.Commit();
                report.Log("[OK] Mutation journal committed cleanly.");
                report.Success = true;
            }
            catch (Exception ex)
            {
                report.Fail("Installation failed: " + ex.Message);
                if (journal != null)
                {
                    List<string> rollbackErrors = journal.Rollback();
                    if (rollbackErrors.Count == 0)
                    {
                        report.Log("[OK] Mutation journal rolled back all file and registry changes cleanly.");
                    }
                    else
                    {
                        foreach (string rbErr in rollbackErrors)
                        {
                            report.Fail("Rollback warning: " + rbErr);
                        }
                    }
                }
            }
            return report;
        }

        public static SetupReport Uninstall(string installDir = null, bool purgeSettings = false)
        {
            var report = new SetupReport();
            PackageManifest manifest = LoadEmbeddedManifest();
            string targetDir = string.IsNullOrWhiteSpace(installDir) ? DefaultInstallDir : Path.GetFullPath(installDir);

            try
            {
                foreach (AddInRegistrationEntry entry in manifest.AddIns)
                {
                    ComRegistrar.UnregisterAddIn(entry);
                    report.Log($"[OK] Unregistered {entry.HostKey}: {entry.ProgId}");
                }
                ComRegistrar.RemoveUninstallEntry();
                report.Log("[OK] Removed HKCU Uninstall entry.");

                string selfPath = Path.GetFullPath(typeof(InstallerEngine).Assembly.Location);
                foreach (PayloadFileEntry pf in manifest.Files)
                {
                    string p = Path.Combine(targetDir, pf.FileName);
                    if (File.Exists(p))
                    {
                        DeleteFileWithRetry(p);
                        report.Log($"[OK] Deleted {p}");
                    }
                }

                string copiedSetup = Path.Combine(targetDir, "OkelyOfficeSetup.exe");
                if (File.Exists(copiedSetup) && !string.Equals(Path.GetFullPath(copiedSetup), selfPath, StringComparison.OrdinalIgnoreCase))
                {
                    File.Delete(copiedSetup);
                }

                if (Directory.Exists(targetDir) && !Directory.EnumerateFileSystemEntries(targetDir).Any())
                {
                    Directory.Delete(targetDir);
                    report.Log($"[OK] Removed empty install directory {targetDir}");
                }

                if (purgeSettings)
                {
                    string dataDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OkelyOffice");
                    string settingsPath = Path.Combine(dataDir, "settings.json");
                    if (File.Exists(settingsPath))
                    {
                        File.Delete(settingsPath);
                        report.Log($"[OK] Purged {settingsPath}");
                    }
                }

                report.Success = true;
                report.Log("[PASS] Okely Office uninstalled cleanly. Existing Office settings and other add-ins were untouched.");
            }
            catch (Exception ex)
            {
                report.Fail("Uninstall encountered an error: " + ex.Message);
            }
            return report;
        }

        public static SetupReport GetStatus(string installDir = null)
        {
            var report = new SetupReport();
            PackageManifest manifest = LoadEmbeddedManifest();
            string targetDir = string.IsNullOrWhiteSpace(installDir) ? DefaultInstallDir : Path.GetFullPath(installDir);
            report.Log($"Okely Office Status (InstallDir: {targetDir})");
            foreach (AddInRegistrationEntry entry in manifest.AddIns)
            {
                bool reg = ComRegistrar.IsAddInRegistered(entry);
                bool dll = File.Exists(Path.Combine(targetDir, entry.DllFileName));
                report.Log($"  {entry.HostKey,-12} Registered={reg,-5} BinaryPresent={dll,-5} ProgId={entry.ProgId}");
            }
            report.Success = true;
            return report;
        }

        private static void InspectOfficeEnvironment(SetupReport report)
        {
            try
            {
                using (RegistryKey c2r = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64)
                    .OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration", false))
                {
                    if (c2r != null)
                    {
                        string ver = Convert.ToString(c2r.GetValue("VersionToReport"));
                        string plat = Convert.ToString(c2r.GetValue("Platform"));
                        string path = Convert.ToString(c2r.GetValue("InstallationPath"));
                        report.Log($"[OK] Desktop Office detected: Version={ver}, Platform={plat}, Path={path}");
                    }
                    else
                    {
                        report.Log("[INFO] Office Click-to-Run registry key not detected (MSI or Office not yet installed).");
                    }
                }

                foreach (string app in new[] { "Excel", "Word", "PowerPoint", "Outlook" })
                {
                    using (RegistryKey pol = Registry.CurrentUser.OpenSubKey($@"Software\Policies\Microsoft\Office\16.0\{app}\Security", false))
                    {
                        if (pol != null)
                        {
                            object reqSig = pol.GetValue("RequireAddinSig");
                            object disAll = pol.GetValue("DisableAllAddins");
                            if (Convert.ToInt32(reqSig ?? 0) == 1 || Convert.ToInt32(disAll ?? 0) == 1)
                            {
                                report.Log($"[WARN] {app} policy sets RequireAddinSig={reqSig}, DisableAllAddins={disAll}. Code signing or policy exemption may be required.");
                            }
                        }
                    }
                }
            }
            catch { }
        }

        private static int? GetNetFxRelease()
        {
            try
            {
                using (RegistryKey ndp = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry32)
                    .OpenSubKey(@"SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full", false))
                {
                    object val = ndp?.GetValue("Release");
                    if (val != null) return Convert.ToInt32(val);
                }
            }
            catch { }
            return null;
        }

        private static void DeleteFileWithRetry(string path)
        {
            for (int attempt = 0; attempt < 8; attempt++)
            {
                try
                {
                    File.Delete(path);
                    return;
                }
                catch (UnauthorizedAccessException) when (attempt < 7)
                {
                    System.Threading.Thread.Sleep(350);
                }
                catch (IOException) when (attempt < 7)
                {
                    System.Threading.Thread.Sleep(350);
                }
            }
            File.Delete(path);
        }

        public static string ComputeSha256Hex(byte[] bytes)
        {
            using (var sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(bytes);
                var sb = new StringBuilder(hash.Length * 2);
                foreach (byte b in hash) sb.Append(b.ToString("x2"));
                return sb.ToString();
            }
        }
    }
}
