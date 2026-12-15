using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using OKO.Core;

namespace OKO.ComInterop.Dialogs
{
    public sealed class SaveTablePresetResult
    {
        public bool Confirmed { get; set; }
        public TableFormatPreset Preset { get; set; }
        public bool OpenSetDefaultAfterSave { get; set; }
    }

    public sealed class SetDefaultTableResult
    {
        public bool Confirmed { get; set; }
        public string SelectedPresetId { get; set; } = string.Empty; // empty = Built-in OKO Default
        public bool ApplyToOutlook { get; set; }
        public bool ApplyToWord { get; set; }
        public bool ApplyToPowerPoint { get; set; }
    }

    /// <summary>
    /// Shared WinForms dialogs for saving captured table presets, assigning per-host defaults
    /// (All programs or individual Outlook/Word/PowerPoint checkboxes), and managing saved presets.
    /// </summary>
    public static class TablePresetDialogs
    {
        public static Func<TableFormatPreset, SaveTablePresetResult> AutomationSaveHandler { get; set; }
        public static Func<TablePresetLibrary, TableHostKind, SetDefaultTableResult> AutomationSetDefaultHandler { get; set; }

        public static SaveTablePresetResult PromptSaveTablePreset(
            TableFormatPreset initialPreset,
            IReadOnlyList<string> existingNames,
            TableHostKind currentHost,
            Func<TableCaptureMode, TableFormatPreset> reSniffCallback = null,
            bool isEditExisting = false,
            IWin32Window owner = null)
        {
            if (initialPreset == null) return new SaveTablePresetResult { Confirmed = false };

            if (AutomationSaveHandler != null)
            {
                return AutomationSaveHandler(initialPreset) ?? new SaveTablePresetResult { Confirmed = false };
            }
            if (UiPrompts.IsHeadlessAutomation)
            {
                return new SaveTablePresetResult { Confirmed = true, Preset = initialPreset.Clone() };
            }

            TableFormatPreset working = initialPreset.Clone();
            if (working.Options == null) working.Options = new TableApplyOptions();

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var boldFont = new Font(baseFont, FontStyle.Bold))
            using (var monoFont = new Font("Consolas", 8.5f))
            using (var form = new Form())
            {
                UiPrompts.BeginDialogLayout(form, baseFont);
                form.Text = isEditExisting ? "OKO - Edit Table Preset" : "OKO - Save Table Format to Toolbar";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MaximizeBox = false;
                form.MinimizeBox = false;
                form.StartPosition = FormStartPosition.CenterScreen;

                var lblName = new Label { Text = "Preset name:", Font = boldFont, Left = 16, Top = 14, Width = 100, Height = 20 };
                var txtName = new TextBox { Left = 120, Top = 11, Width = 492, Text = string.IsNullOrWhiteSpace(working.Name) || working.Name == "Captured Table Format" ? "My Table Format" : working.Name };

                var lblMode = new Label { Text = "Capture mode:", Left = 16, Top = 44, Width = 100, Height = 20 };
                var radEffective = new RadioButton
                {
                    Text = "Effective applied look (includes Word/PPT Table Style & theme colours)",
                    Left = 120,
                    Top = 42,
                    Width = 492,
                    Height = 22,
                    Checked = working.CaptureMode == TableCaptureMode.EffectiveApplied,
                    Enabled = !isEditExisting && reSniffCallback != null
                };
                var radDirect = new RadioButton
                {
                    Text = "Direct overrides only (ignore named Table Style definitions)",
                    Left = 120,
                    Top = 64,
                    Width = 492,
                    Height = 22,
                    Checked = working.CaptureMode == TableCaptureMode.DirectOverridesOnly,
                    Enabled = !isEditExisting && reSniffCallback != null
                };

                var lblSummary = new Label { Text = "Detected formatting (Total Row & First Column are always sniffed):", Font = boldFont, Left = 16, Top = 94, Width = 596, Height = 20 };
                var txtSummary = new TextBox
                {
                    Left = 16,
                    Top = 116,
                    Width = 596,
                    Height = 146,
                    Multiline = true,
                    ReadOnly = true,
                    ScrollBars = ScrollBars.Vertical,
                    Font = monoFont,
                    Text = working.BuildSummaryText()
                };

                var grpOpts = new GroupBox { Text = "Apply Options (choose what this preset controls)", Left = 16, Top = 270, Width = 596, Height = 212 };

                var chkBorders = new CheckBox { Text = "Borders & gridlines", Left = 14, Top = 24, Width = 265, Checked = working.Options.ApplyBorders };
                var chkShading = new CheckBox { Text = "Shading & alternating row banding", Left = 14, Top = 48, Width = 265, Checked = working.Options.ApplyShading };
                var chkPadding = new CheckBox { Text = "Cell padding & 0pt paragraph spacing", Left = 14, Top = 72, Width = 265, Checked = working.Options.ApplyPaddingAndSpacing };
                var chkTextStyle = new CheckBox { Text = "Text colour & bold/italic emphasis", Left = 14, Top = 96, Width = 265, Checked = working.Options.ApplyTextStyle };
                var chkLayout = new CheckBox { Text = "Table layout (repeat header / AutoFit)", Left = 14, Top = 120, Width = 265, Checked = working.Options.ApplyLayoutFlags };

                var chkFontFamily = new CheckBox { Text = "Enforce font family", Left = 300, Top = 24, Width = 280, Checked = working.Options.ApplyFontFamily };
                var chkFontSize = new CheckBox { Text = "Enforce font size", Left = 300, Top = 48, Width = 280, Checked = working.Options.ApplyFontSize };
                var chkSmartNum = new CheckBox { Text = "Smart numeric column right-alignment", Left = 300, Top = 72, Width = 280, Checked = working.Options.SmartNumericAlignment };
                var chkFirstCol = new CheckBox
                {
                    Text = working.HasDistinctFirstColumn ? "Apply detected First Column style" : "Apply First Column style (none detected)",
                    Left = 300,
                    Top = 96,
                    Width = 280,
                    Checked = working.HasDistinctFirstColumn && working.Options.ApplyFirstColumn,
                    Enabled = working.HasDistinctFirstColumn
                };

                var lblTotalMode = new Label { Text = "Total / last row application:", Left = 14, Top = 154, Width = 175, Height = 20 };
                var cmbTotalMode = new ComboBox
                {
                    Left = 192,
                    Top = 150,
                    Width = 386,
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Enabled = working.HasDistinctTotalRow
                };
                cmbTotalMode.Items.Add("Auto-detect on target (Total/Subtotal/Net or bold/bordered)");
                cmbTotalMode.Items.Add("Always apply to last row");
                cmbTotalMode.Items.Add("Never apply Total row style");
                cmbTotalMode.SelectedIndex = working.Options.TotalRowMode == TotalRowApplyMode.Always ? 1
                    : working.Options.TotalRowMode == TotalRowApplyMode.Never ? 2 : 0;

                var lblTotalNote = new Label
                {
                    Text = working.HasDistinctTotalRow
                        ? "Tip: Auto-detect protects non-financial tables during Outlook Paste & Format."
                        : "No distinct Total row was detected on the sampled table.",
                    ForeColor = Color.DimGray,
                    Left = 14,
                    Top = 180,
                    Width = 568,
                    Height = 20
                };

                grpOpts.Controls.AddRange(new Control[]
                {
                    chkBorders, chkShading, chkPadding, chkTextStyle, chkLayout,
                    chkFontFamily, chkFontSize, chkSmartNum, chkFirstCol,
                    lblTotalMode, cmbTotalMode, lblTotalNote
                });

                Action syncUiFromWorking = () =>
                {
                    txtSummary.Text = working.BuildSummaryText();
                    chkBorders.Checked = working.Options.ApplyBorders;
                    chkShading.Checked = working.Options.ApplyShading;
                    chkPadding.Checked = working.Options.ApplyPaddingAndSpacing;
                    chkTextStyle.Checked = working.Options.ApplyTextStyle;
                    chkLayout.Checked = working.Options.ApplyLayoutFlags;
                    chkFontFamily.Checked = working.Options.ApplyFontFamily;
                    chkFontSize.Checked = working.Options.ApplyFontSize;
                    chkSmartNum.Checked = working.Options.SmartNumericAlignment;
                    chkFirstCol.Enabled = working.HasDistinctFirstColumn;
                    chkFirstCol.Checked = working.HasDistinctFirstColumn && working.Options.ApplyFirstColumn;
                    chkFirstCol.Text = working.HasDistinctFirstColumn ? "Apply detected First Column style" : "Apply First Column style (none detected)";
                    cmbTotalMode.Enabled = working.HasDistinctTotalRow;
                    cmbTotalMode.SelectedIndex = working.Options.TotalRowMode == TotalRowApplyMode.Always ? 1
                        : working.Options.TotalRowMode == TotalRowApplyMode.Never ? 2 : 0;
                    lblTotalNote.Text = working.HasDistinctTotalRow
                        ? "Tip: Auto-detect protects non-financial tables during Outlook Paste & Format."
                        : "No distinct Total row was detected on the sampled table.";
                };

                EventHandler modeChanged = (s, e) =>
                {
                    if (reSniffCallback == null) return;
                    TableCaptureMode mode = radDirect.Checked ? TableCaptureMode.DirectOverridesOnly : TableCaptureMode.EffectiveApplied;
                    if (mode == working.CaptureMode) return;
                    try
                    {
                        TableFormatPreset refreshed = reSniffCallback(mode);
                        if (refreshed != null)
                        {
                            refreshed.Name = txtName.Text;
                            working = refreshed;
                            syncUiFromWorking();
                        }
                    }
                    catch { }
                };
                radEffective.CheckedChanged += modeChanged;
                radDirect.CheckedChanged += modeChanged;

                var chkSetDef = new CheckBox
                {
                    Text = "Open 'Set Default Table...' immediately after saving",
                    Left = 16,
                    Top = 492,
                    Width = 340,
                    Height = 22,
                    Visible = !isEditExisting
                };

                var btnSave = new Button { Text = isEditExisting ? "Save Changes" : "Save Preset", Left = 420, Top = 504, Width = 104, Height = 30 };
                var btnCancel = new Button { Text = "Cancel", Left = 530, Top = 504, Width = 82, Height = 30, DialogResult = DialogResult.Cancel };

                SaveTablePresetResult result = new SaveTablePresetResult { Confirmed = false };
                btnSave.Click += (s, e) =>
                {
                    string name = (txtName.Text ?? string.Empty).Trim();
                    if (name.Length == 0)
                    {
                        MessageBox.Show(form, "Please enter a name for this table preset.", "OKO - Table Preset", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    if (existingNames != null &&
                        existingNames.Any(n => string.Equals(n, name, StringComparison.OrdinalIgnoreCase)))
                    {
                        if (isEditExisting)
                        {
                            MessageBox.Show(form, $"Another preset named '{name}' already exists. Choose a different name.",
                                "OKO - Duplicate Preset Name", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            return;
                        }
                        if (MessageBox.Show(form, $"A preset named '{name}' already exists. Overwrite it?",
                            "OKO - Overwrite Preset", MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK)
                        {
                            return;
                        }
                    }

                    working.Name = name;
                    working.Options.ApplyBorders = chkBorders.Checked;
                    working.Options.ApplyShading = chkShading.Checked;
                    working.Options.ApplyPaddingAndSpacing = chkPadding.Checked;
                    working.Options.ApplyTextStyle = chkTextStyle.Checked;
                    working.Options.ApplyLayoutFlags = chkLayout.Checked;
                    working.Options.ApplyFontFamily = chkFontFamily.Checked;
                    working.Options.ApplyFontSize = chkFontSize.Checked;
                    working.Options.SmartNumericAlignment = chkSmartNum.Checked;
                    working.Options.ApplyFirstColumn = chkFirstCol.Enabled && chkFirstCol.Checked;
                    working.Options.TotalRowMode = cmbTotalMode.SelectedIndex == 1 ? TotalRowApplyMode.Always
                        : cmbTotalMode.SelectedIndex == 2 ? TotalRowApplyMode.Never : TotalRowApplyMode.AutoDetect;

                    result = new SaveTablePresetResult
                    {
                        Confirmed = true,
                        Preset = working,
                        OpenSetDefaultAfterSave = chkSetDef.Checked
                    };
                    form.DialogResult = DialogResult.OK;
                    form.Close();
                };

                form.Controls.AddRange(new Control[]
                {
                    lblName, txtName, lblMode, radEffective, radDirect,
                    lblSummary, txtSummary, grpOpts, chkSetDef, btnSave, btnCancel
                });
                form.AcceptButton = btnSave;
                form.CancelButton = btnCancel;
                UiPrompts.EndDialogLayout(form, new Size(628, 550));
                if (owner != null) form.ShowDialog(owner);
                else form.ShowDialog();
                return result;
            }
        }

        public static SetDefaultTableResult PromptSetDefaultTable(
            TablePresetLibrary library,
            TableHostKind currentHost,
            string preselectPresetId = null,
            IWin32Window owner = null)
        {
            TablePresetLibrary lib = library ?? new TablePresetLibrary();
            if (AutomationSetDefaultHandler != null)
            {
                return AutomationSetDefaultHandler(lib, currentHost) ?? new SetDefaultTableResult { Confirmed = false };
            }
            if (UiPrompts.IsHeadlessAutomation)
            {
                return new SetDefaultTableResult
                {
                    Confirmed = true,
                    SelectedPresetId = preselectPresetId ?? lib.GetDefaultId(currentHost),
                    ApplyToOutlook = currentHost == TableHostKind.Outlook,
                    ApplyToWord = currentHost == TableHostKind.Word,
                    ApplyToPowerPoint = currentHost == TableHostKind.PowerPoint
                };
            }

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var boldFont = new Font(baseFont, FontStyle.Bold))
            using (var monoFont = new Font("Consolas", 8.5f))
            using (var form = new Form())
            {
                UiPrompts.BeginDialogLayout(form, baseFont);
                form.Text = "OKO - Set Default Table";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MaximizeBox = false;
                form.MinimizeBox = false;
                form.StartPosition = FormStartPosition.CenterScreen;

                var lblPick = new Label { Text = "Default table format:", Font = boldFont, Left = 16, Top = 14, Width = 520, Height = 20 };
                var cmbPreset = new ComboBox { Left = 16, Top = 36, Width = 516, DropDownStyle = ComboBoxStyle.DropDownList };

                var idList = new List<string> { string.Empty };
                cmbPreset.Items.Add("Built-in OKO Default (open outer edges, profile header)");
                foreach (TableFormatPreset p in lib.Presets ?? new List<TableFormatPreset>())
                {
                    idList.Add(p.Id);
                    cmbPreset.Items.Add(p.Name);
                }

                string initialId = preselectPresetId ?? lib.GetDefaultId(currentHost);
                int selIdx = idList.FindIndex(id => string.Equals(id, initialId ?? string.Empty, StringComparison.OrdinalIgnoreCase));
                cmbPreset.SelectedIndex = selIdx >= 0 ? selIdx : 0;

                var txtPreview = new TextBox
                {
                    Left = 16,
                    Top = 68,
                    Width = 516,
                    Height = 116,
                    Multiline = true,
                    ReadOnly = true,
                    ScrollBars = ScrollBars.Vertical,
                    Font = monoFont
                };

                Action refreshPreview = () =>
                {
                    int idx = cmbPreset.SelectedIndex;
                    string pid = idx >= 0 && idx < idList.Count ? idList[idx] : string.Empty;
                    TableFormatPreset found = string.IsNullOrEmpty(pid) ? null : lib.FindById(pid);
                    txtPreview.Text = found != null
                        ? found.BuildSummaryText()
                        : "Built-in OKO Default: open outer edges, 0.5pt internal gridlines, profile primary header fill with contrasting bold text, 1.0pt header divider rule, and smart numeric column right-alignment.";
                };
                cmbPreset.SelectedIndexChanged += (s, e) => refreshPreview();
                refreshPreview();

                var grpScope = new GroupBox { Text = "Apply this default to which programs?", Left = 16, Top = 194, Width = 516, Height = 158 };

                string curOl = lib.FindById(lib.DefaultOutlookPresetId)?.Name ?? "Built-in OKO Default";
                string curWd = lib.FindById(lib.DefaultWordPresetId)?.Name ?? "Built-in OKO Default";
                string curPp = lib.FindById(lib.DefaultPowerPointPresetId)?.Name ?? "Built-in OKO Default";

                var chkAll = new CheckBox { Text = "All programs (Classic Outlook, Word & PowerPoint)", Font = boldFont, Left = 14, Top = 24, Width = 486, Height = 22 };
                var chkOutlook = new CheckBox
                {
                    Text = $"Classic Outlook (Paste & Format, Format Selection, Default Table) — now: {curOl}",
                    Left = 32,
                    Top = 54,
                    Width = 470,
                    Height = 22,
                    Checked = currentHost == TableHostKind.Outlook
                };
                var chkWord = new CheckBox
                {
                    Text = $"Microsoft Word (Apply Default Table) — now: {curWd}",
                    Left = 32,
                    Top = 82,
                    Width = 470,
                    Height = 22,
                    Checked = currentHost == TableHostKind.Word
                };
                var chkPpt = new CheckBox
                {
                    Text = $"Microsoft PowerPoint (Apply Default Table) — now: {curPp}",
                    Left = 32,
                    Top = 110,
                    Width = 470,
                    Height = 22,
                    Checked = currentHost == TableHostKind.PowerPoint
                };

                bool syncing = false;
                chkAll.CheckedChanged += (s, e) =>
                {
                    if (syncing) return;
                    syncing = true;
                    chkOutlook.Checked = chkAll.Checked;
                    chkWord.Checked = chkAll.Checked;
                    chkPpt.Checked = chkAll.Checked;
                    syncing = false;
                };
                EventHandler hostChanged = (s, e) =>
                {
                    if (syncing) return;
                    syncing = true;
                    chkAll.Checked = chkOutlook.Checked && chkWord.Checked && chkPpt.Checked;
                    syncing = false;
                };
                chkOutlook.CheckedChanged += hostChanged;
                chkWord.CheckedChanged += hostChanged;
                chkPpt.CheckedChanged += hostChanged;

                grpScope.Controls.AddRange(new Control[] { chkAll, chkOutlook, chkWord, chkPpt });

                var btnApply = new Button { Text = "Set Default", Left = 344, Top = 366, Width = 98, Height = 30 };
                var btnCancel = new Button { Text = "Cancel", Left = 448, Top = 366, Width = 84, Height = 30, DialogResult = DialogResult.Cancel };

                var result = new SetDefaultTableResult { Confirmed = false };
                btnApply.Click += (s, e) =>
                {
                    if (!chkOutlook.Checked && !chkWord.Checked && !chkPpt.Checked)
                    {
                        MessageBox.Show(form, "Select at least one program (or All programs) to update.",
                            "OKO - Set Default Table", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                        return;
                    }
                    int idx = cmbPreset.SelectedIndex;
                    result = new SetDefaultTableResult
                    {
                        Confirmed = true,
                        SelectedPresetId = idx >= 0 && idx < idList.Count ? idList[idx] : string.Empty,
                        ApplyToOutlook = chkOutlook.Checked,
                        ApplyToWord = chkWord.Checked,
                        ApplyToPowerPoint = chkPpt.Checked
                    };
                    form.DialogResult = DialogResult.OK;
                    form.Close();
                };

                form.Controls.AddRange(new Control[] { lblPick, cmbPreset, txtPreview, grpScope, btnApply, btnCancel });
                form.AcceptButton = btnApply;
                form.CancelButton = btnCancel;
                UiPrompts.EndDialogLayout(form, new Size(548, 412));
                if (owner != null) form.ShowDialog(owner);
                else form.ShowDialog();
                return result;
            }
        }

        public static void ShowManageTablePresetsDialog(TablePresetStore store, TableHostKind currentHost)
        {
            if (store == null || UiPrompts.IsHeadlessAutomation || UiPrompts.AutomationHook != null) return;

            using (var baseFont = SystemFonts.MessageBoxFont)
            using (var monoFont = new Font("Consolas", 8.5f))
            using (var form = new Form())
            {
                UiPrompts.BeginDialogLayout(form, baseFont);
                form.Text = "OKO - Manage Saved Table Presets";
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.MaximizeBox = false;
                form.MinimizeBox = false;
                form.StartPosition = FormStartPosition.CenterScreen;

                var list = new ListBox { Left = 16, Top = 16, Width = 230, Height = 326 };
                var txtDetails = new TextBox
                {
                    Left = 258,
                    Top = 16,
                    Width = 374,
                    Height = 264,
                    Multiline = true,
                    ReadOnly = true,
                    ScrollBars = ScrollBars.Vertical,
                    Font = monoFont
                };
                var lblDefaults = new Label { Left = 258, Top = 288, Width = 374, Height = 54, ForeColor = Color.DimGray };

                var btnEdit = new Button { Text = "Edit Options...", Left = 16, Top = 356, Width = 104, Height = 30 };
                var btnDefault = new Button { Text = "Set Default...", Left = 126, Top = 356, Width = 98, Height = 30 };
                var btnDelete = new Button { Text = "Delete", Left = 230, Top = 356, Width = 72, Height = 30 };
                var btnImport = new Button { Text = "Import JSON...", Left = 312, Top = 356, Width = 100, Height = 30 };
                var btnExport = new Button { Text = "Export JSON...", Left = 418, Top = 356, Width = 100, Height = 30 };
                var btnClose = new Button { Text = "Close", Left = 548, Top = 356, Width = 84, Height = 30, DialogResult = DialogResult.Cancel };

                List<TableFormatPreset> items = new List<TableFormatPreset>();

                Action refresh = () =>
                {
                    string keepId = list.SelectedIndex >= 0 && list.SelectedIndex < items.Count ? items[list.SelectedIndex].Id : null;
                    TablePresetLibrary lib = store.LoadLibrary();
                    items = lib.Presets ?? new List<TableFormatPreset>();
                    list.Items.Clear();
                    int nextSel = -1;
                    for (int i = 0; i < items.Count; i++)
                    {
                        list.Items.Add(items[i].Name);
                        if (keepId != null && string.Equals(items[i].Id, keepId, StringComparison.OrdinalIgnoreCase)) nextSel = i;
                    }
                    if (nextSel < 0 && items.Count > 0) nextSel = 0;
                    if (nextSel >= 0) list.SelectedIndex = nextSel;

                    lblDefaults.Text =
                        $"Defaults — Outlook: {store.GetDefaultPresetName(TableHostKind.Outlook)}\n" +
                        $"Word: {store.GetDefaultPresetName(TableHostKind.Word)} | PowerPoint: {store.GetDefaultPresetName(TableHostKind.PowerPoint)}";

                    bool hasSel = list.SelectedIndex >= 0 && list.SelectedIndex < items.Count;
                    btnEdit.Enabled = hasSel;
                    btnDelete.Enabled = hasSel;
                    btnExport.Enabled = hasSel;
                    txtDetails.Text = hasSel ? items[list.SelectedIndex].BuildSummaryText() : "(No saved presets yet. Select a table and click Save Selected Table to Toolbar...)";
                };

                list.SelectedIndexChanged += (s, e) =>
                {
                    bool hasSel = list.SelectedIndex >= 0 && list.SelectedIndex < items.Count;
                    btnEdit.Enabled = hasSel;
                    btnDelete.Enabled = hasSel;
                    btnExport.Enabled = hasSel;
                    txtDetails.Text = hasSel ? items[list.SelectedIndex].BuildSummaryText() : string.Empty;
                };

                btnEdit.Click += (s, e) =>
                {
                    if (list.SelectedIndex < 0 || list.SelectedIndex >= items.Count) return;
                    TableFormatPreset selected = items[list.SelectedIndex];
                    var otherNames = items
                        .Where(p => !string.Equals(p.Id, selected.Id, StringComparison.OrdinalIgnoreCase))
                        .Select(p => p.Name)
                        .ToList();
                    var res = PromptSaveTablePreset(selected, otherNames, currentHost, reSniffCallback: null, isEditExisting: true, owner: form);
                    if (res.Confirmed && res.Preset != null)
                    {
                        store.UpsertPreset(res.Preset);
                        refresh();
                    }
                };

                btnDefault.Click += (s, e) =>
                {
                    string preId = list.SelectedIndex >= 0 && list.SelectedIndex < items.Count ? items[list.SelectedIndex].Id : null;
                    var res = PromptSetDefaultTable(store.LoadLibrary(), currentHost, preId, owner: form);
                    if (res.Confirmed)
                    {
                        store.SetDefaultPreset(res.SelectedPresetId, res.ApplyToOutlook, res.ApplyToWord, res.ApplyToPowerPoint);
                        refresh();
                    }
                };

                btnDelete.Click += (s, e) =>
                {
                    if (list.SelectedIndex < 0 || list.SelectedIndex >= items.Count) return;
                    TableFormatPreset selected = items[list.SelectedIndex];
                    if (MessageBox.Show(form, $"Delete preset '{selected.Name}'? Any program using it as default will revert to Built-in OKO Default.",
                        "OKO - Delete Preset", MessageBoxButtons.OKCancel, MessageBoxIcon.Warning) == DialogResult.OK)
                    {
                        store.DeletePreset(selected.Id);
                        refresh();
                    }
                };

                btnImport.Click += (s, e) =>
                {
                    using (var ofd = new OpenFileDialog { Title = "Import Table Preset JSON", Filter = "JSON files (*.json)|*.json", CheckFileExists = true, RestoreDirectory = true })
                    {
                        if (ofd.ShowDialog(form) == DialogResult.OK)
                        {
                            if (!store.ImportPresetFromFile(ofd.FileName, out _, out string err))
                            {
                                MessageBox.Show(form, err, "OKO - Import Preset", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                            }
                            refresh();
                        }
                    }
                };

                btnExport.Click += (s, e) =>
                {
                    if (list.SelectedIndex < 0 || list.SelectedIndex >= items.Count) return;
                    TableFormatPreset selected = items[list.SelectedIndex];
                    string safeFileBase = SanitizeExportFileBase(selected.Name);
                    using (var sfd = new SaveFileDialog { Title = "Export Table Preset JSON", Filter = "JSON files (*.json)|*.json", FileName = safeFileBase + ".json", RestoreDirectory = true })
                    {
                        if (sfd.ShowDialog(form) == DialogResult.OK)
                        {
                            try
                            {
                                store.ExportPresetToFile(selected, sfd.FileName);
                            }
                            catch (Exception ex)
                            {
                                MessageBox.Show(form, "Export failed: " + ex.Message, "OKO - Export Preset", MessageBoxButtons.OK, MessageBoxIcon.Error);
                            }
                        }
                    }
                };

                refresh();
                form.Controls.AddRange(new Control[] { list, txtDetails, lblDefaults, btnEdit, btnDefault, btnDelete, btnImport, btnExport, btnClose });
                form.AcceptButton = btnClose;
                form.CancelButton = btnClose;
                UiPrompts.EndDialogLayout(form, new Size(648, 402));
                form.ShowDialog();
            }
        }

        private static string SanitizeExportFileBase(string name)
        {
            string raw = (name ?? string.Empty).Trim();
            char[] invalid = System.IO.Path.GetInvalidFileNameChars();
            var sb = new System.Text.StringBuilder(raw.Length);
            for (int i = 0; i < raw.Length; i++)
            {
                char c = raw[i];
                if (c == '\\' || c == '/' || c == ':' || Array.IndexOf(invalid, c) >= 0 || char.IsControl(c))
                {
                    sb.Append('_');
                }
                else
                {
                    sb.Append(c);
                }
            }
            string clean = sb.ToString().Trim(' ', '.', '_');
            return clean.Length > 0 ? clean : "table-preset";
        }
    }
}
