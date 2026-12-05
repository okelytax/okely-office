using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;

namespace OkelyOffice.Setup
{
    public static class Program
    {
        [STAThread]
        public static int Main(string[] args)
        {
            if (args.Length == 0)
            {
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                using (var form = new SetupForm())
                {
                    Application.Run(form);
                }
                return 0;
            }

            bool validate = false;
            bool install = false;
            bool uninstall = false;
            bool status = false;
            bool removeProfile = false;
            bool purgeSettings = false;
            bool quiet = false;
            string installDir = null;
            string importProfilePath = null;
            string dataDir = null;
            HashSet<string> hosts = null;

            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i];
                if (a.Equals("--validate", StringComparison.OrdinalIgnoreCase) || a.Equals("/validate", StringComparison.OrdinalIgnoreCase)) validate = true;
                else if (a.Equals("--install", StringComparison.OrdinalIgnoreCase) || a.Equals("/install", StringComparison.OrdinalIgnoreCase)) install = true;
                else if (a.Equals("--uninstall", StringComparison.OrdinalIgnoreCase) || a.Equals("/uninstall", StringComparison.OrdinalIgnoreCase)) uninstall = true;
                else if (a.Equals("--status", StringComparison.OrdinalIgnoreCase)) status = true;
                else if (a.Equals("--import-profile", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) importProfilePath = args[++i];
                else if (a.Equals("--remove-profile", StringComparison.OrdinalIgnoreCase)) removeProfile = true;
                else if (a.Equals("--data-dir", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) dataDir = args[++i];
                else if (a.Equals("--purge-settings", StringComparison.OrdinalIgnoreCase)) purgeSettings = true;
                else if (a.Equals("--quiet", StringComparison.OrdinalIgnoreCase) || a.Equals("-q", StringComparison.OrdinalIgnoreCase)) quiet = true;
                else if (a.Equals("--install-dir", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length) installDir = args[++i];
                else if (a.Equals("--hosts", StringComparison.OrdinalIgnoreCase) && i + 1 < args.Length)
                {
                    hosts = new HashSet<string>(
                        args[++i].Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries).Select(x => x.Trim()),
                        StringComparer.OrdinalIgnoreCase);
                }
                else if (a.Equals("--help", StringComparison.OrdinalIgnoreCase) || a.Equals("-h", StringComparison.OrdinalIgnoreCase) || a.Equals("/?", StringComparison.OrdinalIgnoreCase))
                {
                    PrintUsage();
                    return 0;
                }
            }

            SetupReport report;
            if (validate)
            {
                report = InstallerEngine.ValidateOnly(installDir);
            }
            else if (install)
            {
                report = InstallerEngine.Install(installDir, hosts);
            }
            else if (uninstall)
            {
                report = InstallerEngine.Uninstall(installDir, purgeSettings);
            }
            else if (status)
            {
                report = InstallerEngine.GetStatus(installDir);
            }
            else if (!string.IsNullOrWhiteSpace(importProfilePath))
            {
                report = InstallerEngine.ImportProfile(importProfilePath, dataDir);
            }
            else if (removeProfile)
            {
                report = InstallerEngine.RemoveImportedProfile(dataDir);
            }
            else
            {
                PrintUsage();
                return 2;
            }

            if (!quiet || !report.Success)
            {
                Console.WriteLine(report.FormatText());
            }
            return report.Success ? 0 : 1;
        }

        private static void PrintUsage()
        {
            Console.WriteLine("Okely Office Windows Installer");
            Console.WriteLine("Usage:");
            Console.WriteLine("  OkelyOfficeSetup.exe                        Launch interactive GUI installer");
            Console.WriteLine("  OkelyOfficeSetup.exe --validate             Validation-only mode (read-only; zero system changes)");
            Console.WriteLine("  OkelyOfficeSetup.exe --install [options]    Install per-user COM add-ins under HKCU");
            Console.WriteLine("  OkelyOfficeSetup.exe --uninstall [options]  Remove Okely Office files and HKCU registry keys only");
            Console.WriteLine("  OkelyOfficeSetup.exe --status               Show current per-user installation and profile status");
            Console.WriteLine("  OkelyOfficeSetup.exe --import-profile <f>   Validate and import a profile.json (or OfficeProfile.ini)");
            Console.WriteLine("  OkelyOfficeSetup.exe --remove-profile       Remove local profile.json and return to Neutral Default");
            Console.WriteLine();
            Console.WriteLine("Options:");
            Console.WriteLine("  --install-dir <path>                        Override default %LOCALAPPDATA%\\OkelyOffice\\bin");
            Console.WriteLine("  --data-dir <path>                           Override default %LOCALAPPDATA%\\OkelyOffice for profile import");
            Console.WriteLine("  --hosts excel,word,powerpoint,outlook       Limit installation to selected Office hosts");
            Console.WriteLine("  --purge-settings                            Also delete %LOCALAPPDATA%\\OkelyOffice\\settings.json on uninstall");
            Console.WriteLine("  --quiet                                     Suppress standard output on success");
        }
    }
}
