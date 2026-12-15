using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Web.Script.Serialization;
using Microsoft.Win32;

namespace OKO.Setup
{
    public sealed class JournalFileRecord
    {
        public string TargetPath { get; set; }
        public bool Existed { get; set; }
        public string OriginalSha256 { get; set; }
        public string ExpectedSha256 { get; set; }
        public string BackupPath { get; set; }
        public bool BackupReady { get; set; }
        public string Status { get; set; }
    }

    public sealed class JournalRegistryValue
    {
        public string Name { get; set; }
        public string Kind { get; set; }
        public object Value { get; set; }
    }

    public sealed class JournalRegistryKeySnapshot
    {
        public string RelativeSubKeyPath { get; set; }
        public List<JournalRegistryValue> Values { get; set; } = new List<JournalRegistryValue>();
    }

    public sealed class JournalRegistryRecord
    {
        public string ViewName { get; set; }
        public string RootSubKey { get; set; }
        public bool Existed { get; set; }
        public bool Ready { get; set; }
        public List<JournalRegistryKeySnapshot> Keys { get; set; } = new List<JournalRegistryKeySnapshot>();
    }

    public sealed class JournalState
    {
        public string RunId { get; set; }
        public string Status { get; set; }
        public string JournalFolder { get; set; }
        public List<string> CreatedDirectories { get; set; } = new List<string>();
        public List<JournalFileRecord> Files { get; set; } = new List<JournalFileRecord>();
        public List<JournalRegistryRecord> Registry { get; set; } = new List<JournalRegistryRecord>();
    }

    /// <summary>
    /// Transactional file and HKCU registry backup/rollback journal for OKOSetup.exe.
    /// Records durable intent and verified backups BEFORE every mutation so any mid-install error
    /// restores the user's machine cleanly to its pre-install state.
    /// </summary>
    public sealed class MutationJournal
    {
        private readonly string _allowedRoot;
        private readonly JournalState _state;

        public MutationJournal(string targetInstallDir, string journalBaseDir = null)
        {
            _allowedRoot = Path.GetFullPath(targetInstallDir).TrimEnd('\\');
            AssertNotReparsePointChain(_allowedRoot);

            string runId = DateTime.UtcNow.ToString("yyyyMMdd_HHmmss_") + Guid.NewGuid().ToString("N").Substring(0, 8);
            string baseDir = string.IsNullOrWhiteSpace(journalBaseDir)
                ? Path.Combine(InstallerEngine.DefaultDataDir, "Journals")
                : journalBaseDir;
            string folder = Path.Combine(baseDir, runId);
            Directory.CreateDirectory(folder);

            _state = new JournalState
            {
                RunId = runId,
                Status = "Preparing",
                JournalFolder = folder
            };
            Persist();
        }

        public string JournalFolder => _state.JournalFolder;
        public string Status => _state.Status;

        public void EnsureDirectoryWithJournal(string directoryPath)
        {
            string full = Path.GetFullPath(directoryPath).TrimEnd('\\');
            AssertWithinAllowedRoot(full);
            if (Directory.Exists(full))
            {
                AssertNotReparsePointChain(full);
                return;
            }

            // Record every missing ancestor inside allowedRoot so rollback removes only what we created
            var toCreate = new Stack<string>();
            string cursor = full;
            while (!string.IsNullOrEmpty(cursor) && !Directory.Exists(cursor))
            {
                toCreate.Push(cursor);
                string parent = Path.GetDirectoryName(cursor);
                if (string.Equals(parent, cursor, StringComparison.OrdinalIgnoreCase)) break;
                cursor = parent;
            }
            if (!string.IsNullOrEmpty(cursor))
            {
                AssertNotReparsePointChain(cursor);
            }

            while (toCreate.Count > 0)
            {
                string dir = toCreate.Pop();
                Directory.CreateDirectory(dir);
                if (!_state.CreatedDirectories.Contains(dir, StringComparer.OrdinalIgnoreCase))
                {
                    _state.CreatedDirectories.Add(dir);
                }
            }
            Persist();
        }

        public void WriteFileWithJournal(string targetPath, byte[] bytes, string expectedSha256)
        {
            string full = Path.GetFullPath(targetPath);
            AssertWithinAllowedRoot(full);
            AssertNotReparsePointChain(Path.GetDirectoryName(full));

            JournalFileRecord record = _state.Files.FirstOrDefault(f => string.Equals(f.TargetPath, full, StringComparison.OrdinalIgnoreCase));
            if (record == null)
            {
                bool existed = File.Exists(full);
                record = new JournalFileRecord
                {
                    TargetPath = full,
                    Existed = existed,
                    ExpectedSha256 = expectedSha256,
                    BackupPath = Path.Combine(_state.JournalFolder, Guid.NewGuid().ToString("N") + ".original"),
                    Status = "Intent"
                };
                if (existed)
                {
                    AssertNotReparsePoint(full);
                    record.OriginalSha256 = InstallerEngine.ComputeSha256Hex(File.ReadAllBytes(full));
                    File.Copy(full, record.BackupPath, overwrite: true);
                    string backupHash = InstallerEngine.ComputeSha256Hex(File.ReadAllBytes(record.BackupPath));
                    if (!string.Equals(backupHash, record.OriginalSha256, StringComparison.OrdinalIgnoreCase))
                    {
                        try { if (File.Exists(record.BackupPath)) File.Delete(record.BackupPath); } catch { }
                        throw new IOException("Backup verification hash mismatch for " + full);
                    }
                    record.BackupReady = true;
                }
                _state.Files.Add(record);
                Persist();
            }
            else if (!string.IsNullOrEmpty(expectedSha256))
            {
                record.ExpectedSha256 = expectedSha256;
            }

            record.Status = "Writing";
            Persist();

            try
            {
                File.WriteAllBytes(full, bytes);
                string writtenHash = InstallerEngine.ComputeSha256Hex(File.ReadAllBytes(full));
                if (!string.IsNullOrEmpty(expectedSha256) &&
                    !string.Equals(writtenHash, expectedSha256, StringComparison.OrdinalIgnoreCase))
                {
                    record.Status = "HashMismatch";
                    Persist();
                    throw new IOException($"Post-write hash mismatch for {full}: expected {expectedSha256}, actual {writtenHash}.");
                }
                record.Status = "Written";
                Persist();
            }
            catch
            {
                if (record.Status == "Writing")
                {
                    record.Status = "WriteFailed";
                    Persist();
                }
                throw;
            }
        }

        public void RecordHkcuKeyIntent(RegistryView view, string rootSubKey)
        {
            string viewName = view.ToString();
            if (_state.Registry.Any(r =>
                string.Equals(r.ViewName, viewName, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(r.RootSubKey, rootSubKey, StringComparison.OrdinalIgnoreCase)))
            {
                return;
            }

            var rec = new JournalRegistryRecord
            {
                ViewName = viewName,
                RootSubKey = rootSubKey,
                Existed = false,
                Ready = false
            };

            using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
            using (RegistryKey existing = hkcu.OpenSubKey(rootSubKey, writable: false))
            {
                if (existing != null)
                {
                    rec.Existed = true;
                    SnapshotSubtree(existing, string.Empty, rec.Keys);
                }
            }

            rec.Ready = true;
            _state.Registry.Add(rec);
            Persist();
        }

        public void Commit()
        {
            _state.Status = "Committed";
            Persist();

            // Clean up the committed run's journal directory and binary backup blobs so Journals\ never accumulates on disk.
            try
            {
                if (!string.IsNullOrEmpty(_state.JournalFolder) && Directory.Exists(_state.JournalFolder))
                {
                    Directory.Delete(_state.JournalFolder, recursive: true);
                }
            }
            catch
            {
                foreach (JournalFileRecord file in _state.Files)
                {
                    try
                    {
                        if (!string.IsNullOrEmpty(file.BackupPath) && File.Exists(file.BackupPath))
                        {
                            File.Delete(file.BackupPath);
                        }
                    }
                    catch { }
                }
            }
        }

        public List<string> Rollback()
        {
            var failures = new List<string>();
            _state.Status = "RollingBack";
            Persist();

            // 1. Restore files in reverse order
            for (int i = _state.Files.Count - 1; i >= 0; i--)
            {
                JournalFileRecord rec = _state.Files[i];
                try
                {
                    if (rec.Existed)
                    {
                        if (!rec.BackupReady || !File.Exists(rec.BackupPath))
                        {
                            throw new IOException("Verified original backup file is unavailable.");
                        }
                        File.Copy(rec.BackupPath, rec.TargetPath, overwrite: true);
                        string restoredHash = InstallerEngine.ComputeSha256Hex(File.ReadAllBytes(rec.TargetPath));
                        if (!string.Equals(restoredHash, rec.OriginalSha256, StringComparison.OrdinalIgnoreCase))
                        {
                            throw new IOException("Restored file hash differs from original.");
                        }
                    }
                    else if (File.Exists(rec.TargetPath))
                    {
                        File.Delete(rec.TargetPath);
                    }
                    rec.Status = "Restored";
                    Persist();
                }
                catch (Exception ex)
                {
                    failures.Add($"{rec.TargetPath}: {ex.Message}");
                }
            }

            // 2. Restore HKCU registry keys in reverse order
            for (int i = _state.Registry.Count - 1; i >= 0; i--)
            {
                JournalRegistryRecord rec = _state.Registry[i];
                if (!rec.Ready) continue;
                try
                {
                    RegistryView view = (RegistryView)Enum.Parse(typeof(RegistryView), rec.ViewName);
                    using (RegistryKey hkcu = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, view))
                    {
                        hkcu.DeleteSubKeyTree(rec.RootSubKey, throwOnMissingSubKey: false);
                        if (rec.Existed)
                        {
                            foreach (JournalRegistryKeySnapshot snap in rec.Keys)
                            {
                                string fullSub = string.IsNullOrEmpty(snap.RelativeSubKeyPath)
                                    ? rec.RootSubKey
                                    : rec.RootSubKey + "\\" + snap.RelativeSubKeyPath;
                                using (RegistryKey key = hkcu.CreateSubKey(fullSub, writable: true))
                                {
                                    foreach (JournalRegistryValue val in snap.Values)
                                    {
                                        RegistryValueKind kind = (RegistryValueKind)Enum.Parse(typeof(RegistryValueKind), val.Kind);
                                        object converted = ConvertRestoredRegistryValue(val.Value, kind);
                                        if (converted != null)
                                        {
                                            key.SetValue(val.Name ?? string.Empty, converted, kind);
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    failures.Add($"HKCU\\{rec.RootSubKey} ({rec.ViewName}): {ex.Message}");
                }
            }

            // 3. Remove empty newly created directories deepest-first
            foreach (string dir in _state.CreatedDirectories.OrderByDescending(d => d.Length))
            {
                try
                {
                    if (Directory.Exists(dir) && !Directory.EnumerateFileSystemEntries(dir).Any())
                    {
                        Directory.Delete(dir);
                    }
                }
                catch (Exception ex)
                {
                    failures.Add($"{dir}: {ex.Message}");
                }
            }

            _state.Status = failures.Count == 0 ? "RolledBackAndVerified" : "RollbackIncomplete";
            Persist();
            if (failures.Count == 0)
            {
                foreach (JournalFileRecord file in _state.Files)
                {
                    try
                    {
                        if (!string.IsNullOrEmpty(file.BackupPath) && File.Exists(file.BackupPath))
                        {
                            File.Delete(file.BackupPath);
                        }
                    }
                    catch { }
                }
            }
            return failures;
        }

        private static void SnapshotSubtree(RegistryKey key, string relativePath, List<JournalRegistryKeySnapshot> output)
        {
            var snap = new JournalRegistryKeySnapshot { RelativeSubKeyPath = relativePath };
            foreach (string valName in key.GetValueNames())
            {
                RegistryValueKind kind = key.GetValueKind(valName);
                object raw = key.GetValue(valName, null, RegistryValueOptions.DoNotExpandEnvironmentNames);
                if (raw is byte[] bytes)
                {
                    raw = Convert.ToBase64String(bytes);
                }
                snap.Values.Add(new JournalRegistryValue
                {
                    Name = valName,
                    Kind = kind.ToString(),
                    Value = raw
                });
            }
            output.Add(snap);

            foreach (string childName in key.GetSubKeyNames())
            {
                using (RegistryKey child = key.OpenSubKey(childName, writable: false))
                {
                    if (child == null) continue;
                    string childRel = string.IsNullOrEmpty(relativePath) ? childName : relativePath + "\\" + childName;
                    SnapshotSubtree(child, childRel, output);
                }
            }
        }

        private static object ConvertRestoredRegistryValue(object raw, RegistryValueKind kind)
        {
            if (raw == null) return null;
            switch (kind)
            {
                case RegistryValueKind.DWord:
                    return Convert.ToInt32(raw);
                case RegistryValueKind.QWord:
                    return Convert.ToInt64(raw);
                case RegistryValueKind.Binary:
                    return raw is string b64 ? Convert.FromBase64String(b64) : raw as byte[];
                case RegistryValueKind.MultiString:
                    if (raw is object[] arr) return arr.Select(x => Convert.ToString(x) ?? string.Empty).ToArray();
                    if (raw is string[] sArr) return sArr;
                    return new[] { Convert.ToString(raw) ?? string.Empty };
                default:
                    return Convert.ToString(raw) ?? string.Empty;
            }
        }

        private void Persist()
        {
            var serializer = new JavaScriptSerializer { MaxJsonLength = 8 * 1024 * 1024 };
            string json = serializer.Serialize(_state);
            string pending = Path.Combine(_state.JournalFolder, "journal.pending.json");
            string finalPath = Path.Combine(_state.JournalFolder, "journal.json");
            File.WriteAllText(pending, json);
            if (File.Exists(finalPath))
            {
                File.Replace(pending, finalPath, null, ignoreMetadataErrors: true);
            }
            else
            {
                File.Move(pending, finalPath);
            }
        }

        private void AssertWithinAllowedRoot(string fullPath)
        {
            string norm = Path.GetFullPath(fullPath).TrimEnd('\\');
            if (!string.Equals(norm, _allowedRoot, StringComparison.OrdinalIgnoreCase) &&
                !norm.StartsWith(_allowedRoot + "\\", StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("Out-of-scope install path rejected by MutationJournal: " + norm);
            }
        }

        private static void AssertNotReparsePoint(string path)
        {
            if (File.Exists(path) || Directory.Exists(path))
            {
                FileAttributes attrs = File.GetAttributes(path);
                if ((attrs & FileAttributes.ReparsePoint) != 0)
                {
                    throw new InvalidOperationException("Refusing to write through symlink or junction: " + path);
                }
            }
        }

        private static void AssertNotReparsePointChain(string path)
        {
            string cursor = path;
            while (!string.IsNullOrEmpty(cursor))
            {
                AssertNotReparsePoint(cursor);
                string parent = Path.GetDirectoryName(cursor);
                if (string.Equals(parent, cursor, StringComparison.OrdinalIgnoreCase)) break;
                cursor = parent;
            }
        }
    }
}
