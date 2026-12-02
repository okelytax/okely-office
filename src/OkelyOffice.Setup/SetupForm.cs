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

        public SetupForm()
        {
            Text = "Okely Office Setup";
            Size = new Size(640, 480);
            StartPosition = FormStartPosition.CenterScreen;
            MinimizeBox = true;
            MaximizeBox = false;
            FormBorderStyle = FormBorderStyle.FixedDialog;

            var lblTitle = new Label
            {
                Text = "Okely Office — Per-User Desktop Office Installer",
                Font = new Font("Segoe UI", 12f, FontStyle.Bold),
                Left = 16,
                Top = 14,
                Width = 590,
                Height = 28
            };

            var lblDir = new Label { Text = "Install folder (per-user):", Left = 16, Top = 52, Width = 150 };
            _txtInstallDir = new TextBox { Left = 170, Top = 49, Width = 350, Text = InstallerEngine.DefaultInstallDir };
            var btnBrowse = new Button { Text = "Browse...", Left = 528, Top = 47, Width = 80 };
            btnBrowse.Click += (s, e) =>
            {
                using (var fbd = new FolderBrowserDialog { SelectedPath = _txtInstallDir.Text })
                {
                    if (fbd.ShowDialog() == DialogResult.OK) _txtInstallDir.Text = fbd.SelectedPath;
                }
            };

            var lblHosts = new Label { Text = "Desktop Office hosts:", Left = 16, Top = 86, Width = 150 };
            _chkHosts = new CheckedListBox { Left = 170, Top = 84, Width = 438, Height = 82, CheckOnClick = true };
            _chkHosts.Items.Add("Excel", true);
            _chkHosts.Items.Add("Word", true);
            _chkHosts.Items.Add("PowerPoint", true);
            _chkHosts.Items.Add("Outlook", true);

            var btnValidate = new Button { Text = "Validate Only", Left = 16, Top = 180, Width = 130, Height = 32 };
            var btnInstall = new Button { Text = "Install", Left = 158, Top = 180, Width = 130, Height = 32 };
            var btnUninstall = new Button { Text = "Uninstall", Left = 300, Top = 180, Width = 130, Height = 32 };
            var btnStatus = new Button { Text = "Status", Left = 442, Top = 180, Width = 166, Height = 32 };

            _txtLog = new TextBox
            {
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Both,
                WordWrap = false,
                Font = new Font("Consolas", 9f),
                Left = 16,
                Top = 224,
                Width = 592,
                Height = 200
            };

            btnValidate.Click += (s, e) => RunAndDisplay(() => InstallerEngine.ValidateOnly(_txtInstallDir.Text));
            btnInstall.Click += (s, e) => RunAndDisplay(() => InstallerEngine.Install(_txtInstallDir.Text, GetSelectedHosts()));
            btnUninstall.Click += (s, e) => RunAndDisplay(() => InstallerEngine.Uninstall(_txtInstallDir.Text));
            btnStatus.Click += (s, e) => RunAndDisplay(() => InstallerEngine.GetStatus(_txtInstallDir.Text));

            Controls.AddRange(new Control[]
            {
                lblTitle, lblDir, _txtInstallDir, btnBrowse, lblHosts, _chkHosts,
                btnValidate, btnInstall, btnUninstall, btnStatus, _txtLog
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
    }
}
