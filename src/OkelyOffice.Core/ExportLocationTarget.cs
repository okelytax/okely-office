using System;
using System.IO;

namespace OkelyOffice.Core
{
    public sealed class ExportLocationTarget
    {
        public string Path { get; private set; }
        public bool SelectFile { get; private set; }

        public static ExportLocationTarget Resolve(string folder, string file,
            Func<string, bool> directoryExists = null, Func<string, bool> fileExists = null)
        {
            if (string.IsNullOrWhiteSpace(folder) || !(directoryExists ?? Directory.Exists)(folder))
                throw new DirectoryNotFoundException("The export folder is no longer available.");
            bool select = !string.IsNullOrEmpty(file) && (fileExists ?? File.Exists)(file);
            return new ExportLocationTarget { Path = select ? file : folder, SelectFile = select };
        }
    }
}
