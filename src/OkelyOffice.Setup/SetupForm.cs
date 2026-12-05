using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;

namespace OkelyOffice.Setup
{
    public sealed class SetupForm : Form
    {
        private readonly TextBox _txtInstallDir;
        private readonly CheckedListBox _chkHosts;
        private readonly TextBox _txtLog;
        private readonly Font _titleFont;
        private readonly Font _logFont;

        public SetupForm()
        {
            Text = "Okely Office Setup";
            Size = new Size(640, 540);
            StartPosition = FormStartPosition.CenterScreen;
            MinimizeBox = true;
            MaximizeBox = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;

            _titleFont = new Font("Segoe UI", 12f, FontStyle.Bold);
            _logFont = new Font("Consolas", 9f);

            var lblTitle = new Label
            {
                Text = "Okely Office — Per-User Desktop Office Installer",
                Font = _titleFont,
                Left = 16,
                Top = 12,
                Width = 590,
                Height = 26
            };

            var lblGuide = new Label
            {
                Text = "Close Excel, Word, PowerPoint, and Classic Outlook first, then click Install. No administrator rights required.",
                Left = 16,
                Top = 38,
                Width = 592,
                Height = 20
            };

            var lblDir = new Label { Text = "Install folder (per-user):", Left = 16, Top = 68, Width = 150 };
            _txtInstallDir = new TextBox { Left = 170, Top = 65, Width = 350, Text = InstallerEngine.DefaultInstallDir };
            var btnBrowse = new Button { Text = "Browse...", Left = 528, Top = 63, Width = 80 };
            btnBrowse.Click += (s, e) =>
            {
                using (var fbd = new FolderBrowserDialog { SelectedPath = _txtInstallDir.Text })
                {
                    if (fbd.ShowDialog() == DialogResult.OK) _txtInstallDir.Text = fbd.SelectedPath;
                }
            };

            var lblHosts = new Label { Text = "Desktop Office hosts:", Left = 16, Top = 102, Width = 150 };
            _chkHosts = new CheckedListBox { Left = 170, Top = 100, Width = 438, Height = 82, CheckOnClick = true };
            _chkHosts.Items.Add("Excel", true);
            _chkHosts.Items.Add("Word", true);
            _chkHosts.Items.Add("PowerPoint", true);
            _chkHosts.Items.Add("Outlook", true);

            var btnValidate = new Button { Text = "Validate Only", Left = 16, Top = 194, Width = 130, Height = 32 };
            var btnInstall = new Button { Text = "Install", Left = 158, Top = 194, Width = 130, Height = 32 };
            var btnUninstall = new Button { Text = "Uninstall", Left = 300, Top = 194, Width = 130, Height = 32 };
            var btnStatus = new Button { Text = "Status", Left = 442, Top = 194, Width = 166, Height = 32 };

            var btnImportProfile = new Button { Text = "Import Brand Profile (.json)...", Left = 16, Top = 234, Width = 272, Height = 30 };
            var btnResetProfile = new Button { Text = "Reset Brand Profile to Neutral", Left = 300, Top = 234, Width = 308, Height = 30 };

            _txtLog = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Both,
                WordWrap = false,
                Font = _logFont,
                Left = 16,
                Top = 276,
                Width = 592,
                Height = 208
            };

            btnValidate.Click += (s, e) => RunAndDisplay(() => InstallerEngine.ValidateOnly(_txtInstallDir.Text));
            btnInstall.Click += (s, e) => RunAndDisplay(() => InstallerEngine.Install(_txtInstallDir.Text, GetSelectedHosts()));
            btnUninstall.Click += (s, e) => RunAndDisplay(() => InstallerEngine.Uninstall(_txtInstallDir.Text));
            btnStatus.Click += (s, e) => RunAndDisplay(() => InstallerEngine.GetStatus(_txtInstallDir.Text));
            btnImportProfile.Click += (s, e) =>
            {
                using (var ofd = new OpenFileDialog
                {
                    Title = "Select an Okely Office Brand Profile (profile.json or OfficeProfile.ini)",
                    Filter = "Okely Brand Profile (*.json;*.ini)|*.json;*.ini|JSON files (*.json)|*.json|INI files (*.ini)|*.ini|All files (*.*)|*.*"
                })
                {
                    if (ofd.ShowDialog() == DialogResult.OK)
                    {
                        RunAndDisplay(() => InstallerEngine.ImportProfile(ofd.FileName));
                    }
                }
            };
            btnResetProfile.Click += (s, e) => RunAndDisplay(() => InstallerEngine.RemoveImportedProfile());

            Controls.AddRange(new Control[]
            {
                lblTitle, lblGuide, lblDir, _txtInstallDir, btnBrowse, lblHosts, _chkHosts,
                btnValidate, btnInstall, btnUninstall, btnStatus,
                btnImportProfile, btnResetProfile, _txtLog
            });
        }

        private HashSet<string> GetSelectedHosts()
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (object item in _chkHosts.CheckedItems)
            {
                set.Add(item.ToString());
            }
            return set;
        }

        private void RunAndDisplay(Func<SetupReport> op)
        {
            try
            {
                SetupReport rep = op();
                _txtLog.Text = rep.FormatText();
            }
            catch (Exception ex)
            {
                _txtLog.Text = "ERROR: " + ex.Message;
            }
        }

        protected override void Dispose(bool disposing)
        {
            base.Dispose(disposing);
            if (disposing)
            {
                _titleFont?.Dispose();
                _logFont?.Dispose();
            }
        }
    }
}
