using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;

namespace OKO.Word
{
    [ComImport]
    [Guid("00020A01-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    internal interface IWordApplicationEvents4
    {
        [DispId(6)]
        void DocumentBeforeClose([MarshalAs(UnmanagedType.IDispatch)] object doc, ref bool cancel);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    internal sealed class WordAppEventsSink : IWordApplicationEvents4
    {
        public static readonly Guid AppEvents4Guid = new Guid("00020A01-0000-0000-C000-000000000046");
        private readonly WordController _controller;

        public WordAppEventsSink(WordController controller)
        {
            _controller = controller;
        }

        public void DocumentBeforeClose(object doc, ref bool cancel)
        {
            try { _controller.OnDocumentClosing(doc); } catch { }
        }
    }

    /// <summary>
    /// Coordinates all Word Ribbon commands on the active document selection,
    /// wrapping multi-step operations in native Word UndoRecord blocks.
    /// </summary>
    internal sealed class WordController
    {
        private readonly dynamic _app;
        private readonly SettingsStore _settingsStore;
        private readonly OkoSettings _settings;
        private readonly ProfileConfig _profile;
        private readonly TablePresetStore _tablePresets;
        private readonly AlignmentCycleEngine _alignmentCycle = new AlignmentCycleEngine(OfficeHostKind.Word);
        private readonly WordTableAndBulletCommands _tableAndBullet;

        private IRibbonUI _ribbon;
        private ComEventSubscription _appEventsSubscription;
        private WordAppEventsSink _appEventsSink;
        private bool _colorText = true;
        private bool _colorFill = false;

        public WordController(object application)
        {
            _app = application;
            _settingsStore = new SettingsStore();
            _settings = _settingsStore.Load();
            _profile = _settingsStore.LoadActiveProfile(_settings);
            _tablePresets = new TablePresetStore(Path.GetDirectoryName(_settingsStore.SettingsFilePath));
            _tableAndBullet = new WordTableAndBulletCommands(this);
        }

        public dynamic App => _app;
        public ProfileConfig Profile => _profile;
        public TablePresetStore TablePresets => _tablePresets;
        public TimeZoneInfo ActiveTimeZone => TimeService.ResolveTimeZone(_settings.TimeZoneId);
        public bool HasValidBulletPreset => _profile.HasValidBulletPreset;
        public bool HasBrandProfile => _profile.HasBrandProfile;

        public string GetProfileGroupLabel()
        {
            return string.IsNullOrWhiteSpace(_profile.Label) ? "Profile Colours" : _profile.Label;
        }

        public string GetSwatchLabel(string tag)
        {
            return Enum.TryParse(tag, true, out SwatchKind kind) ? _profile.GetSwatchLabel(kind) : tag;
        }
        public bool ColorTextMode => _colorText;
        public bool ColorFillMode => _colorFill;

        public void OnRibbonLoad(IRibbonUI ribbon) => _ribbon = ribbon;
        public void InvalidateRibbon() { try { _ribbon?.Invalidate(); } catch { } }
        public void InitializeHostHooks()
        {
            try
            {
                if (_appEventsSubscription == null && _app != null)
                {
                    _appEventsSink = new WordAppEventsSink(this);
                    _appEventsSubscription = ComEventSubscription.TryAdvise((object)_app, WordAppEventsSink.AppEvents4Guid, _appEventsSink);
                }
            }
            catch { }
        }

        public void OnDocumentClosing(object doc)
        {
            _tableAndBullet.OnDocumentClosing(doc);
        }

        public void CleanupHostHooks()
        {
            try
            {
                _tableAndBullet.ClearSnapshot();
                _appEventsSubscription?.Dispose();
                _appEventsSubscription = null;
                _appEventsSink = null;
                ComHelper.SafeRelease(_ribbon);
                _ribbon = null;
            }
            catch { }
        }

        public void SetColorTextMode(bool pressed) { _colorText = pressed; InvalidateRibbon(); }
        public void SetColorFillMode(bool pressed) { _colorFill = pressed; InvalidateRibbon(); }

        public bool TryGetSelection(out dynamic selection, out dynamic document)
        {
            selection = null;
            document = null;
            try
            {
                if (_app == null || Convert.ToInt32(_app.Documents.Count) == 0) return false;
                dynamic win = _app.ActiveWindow;
                if (win == null) return false;
                selection = win.Selection;
                document = win.Document;
                return selection != null && document != null;
            }
            catch
            {
                return false;
            }
        }

        public void RunWithUndo(string recordName, Action action)
        {
            dynamic undo = null;
            bool started = false;
            try
            {
                undo = _app.UndoRecord;
                if (undo != null)
                {
                    undo.StartCustomRecord(recordName);
                    started = true;
                }
            }
            catch { }

            try
            {
                action();
            }
            finally
            {
                if (started && undo != null)
                {
                    try { undo.EndCustomRecord(); } catch { }
                }
            }
        }

        // ---- Paragraph ----

        public void ExecuteParagraphAction(string tag)
        {
            if (!TryGetSelection(out dynamic sel, out _))
            {
                UiPrompts.ShowWarning("OKO - Word", "Open a document and place the selection first.");
                return;
            }

            RunWithUndo("OKO " + tag, () =>
            {
                if (TryGetSelectedTextShapes((object)sel, out List<dynamic> shapes))
                {
                    foreach (dynamic shp in shapes)
                    {
                        ApplyParagraphSpacingOrIndent(shp.TextFrame.TextRange.Paragraphs, clearIndents: tag == "Indent0");
                    }
                    return;
                }

                ApplyParagraphSpacingOrIndent(sel.Paragraphs, clearIndents: tag == "Indent0");
            });
        }

        private static void ApplyParagraphSpacingOrIndent(dynamic paragraphs, bool clearIndents)
        {
            foreach (dynamic para in paragraphs)
            {
                dynamic pf = para.Format;
                pf.SpaceBefore = 0f;
                pf.SpaceAfter = 0f;
                pf.SpaceBeforeAuto = 0;
                pf.SpaceAfterAuto = 0;
                pf.LineSpacingRule = 0; // wdLineSpaceSingle
                if (clearIndents)
                {
                    pf.LeftIndent = 0f;
                    pf.RightIndent = 0f;
                    pf.FirstLineIndent = 0f;
                }
            }
        }

        // ---- Margins / Bullets / Tables ----

        public void ExecuteMarginAction(string tag) => _tableAndBullet.ExecuteMarginAction(tag);
        public void ExecuteBulletAction(string tag) => _tableAndBullet.ExecuteBulletAction(tag);

        // ---- Alignment ----

        public void ExecuteAlignmentAction(string tag)
        {
            if (!TryGetSelection(out dynamic sel, out _))
            {
                UiPrompts.ShowWarning("OKO - Word", "Open a document and place the selection first.");
                return;
            }

            string targetKey = BuildSelectionTargetKey(sel);
            AlignmentButtonKind btn = tag == "TopLeft"
                ? AlignmentButtonKind.TopLeft
                : tag == "Centre"
                    ? AlignmentButtonKind.Centre
                    : AlignmentButtonKind.TopRight;

            bool hasShapes = TryGetSelectedTextShapes((object)sel, out List<dynamic> shapes);
            List<dynamic> cells = null;
            bool hasCells = !hasShapes && _tableAndBullet.TryResolveTargetCells((object)sel, out cells);

            VerticalAlign? currentUniformV = null;
            bool matchesH = false;
            if (hasShapes)
            {
                currentUniformV = InspectUniformShapeVerticalAnchor(shapes);
                matchesH = shapes.All(shape => MatchesParagraphAlignment(shape.TextFrame.TextRange.ParagraphFormat.Alignment, btn));
            }
            else if (hasCells)
            {
                currentUniformV = InspectUniformCellVerticalAlign(cells);
                matchesH = cells.All(cell => MatchesParagraphAlignment(cell.Range.ParagraphFormat.Alignment, btn));
            }

            AlignmentDecision dec = _alignmentCycle.Next(
                btn,
                targetKey,
                currentUniformVertical: currentUniformV,
                inspectLiveState: hasShapes || hasCells,
                currentMatchesHorizontal: matchesH);

            int wdAlignH = dec.Horizontal == HorizontalAlign.Left ? 0 // wdAlignParagraphLeft
                         : dec.Horizontal == HorizontalAlign.Center ? 1 // wdAlignParagraphCenter
                         : 2; // wdAlignParagraphRight
            int wdCellV = dec.Vertical == VerticalAlign.Top ? 0 // wdCellAlignVerticalTop
                        : dec.Vertical == VerticalAlign.Middle ? 1 // wdCellAlignVerticalCenter
                        : 3; // wdCellAlignVerticalBottom
            int msoAnchor = dec.Vertical == VerticalAlign.Top ? 1 // msoAnchorTop
                          : dec.Vertical == VerticalAlign.Middle ? 3 // msoAnchorMiddle
                          : 4; // msoAnchorBottom

            int savedStart = -1, savedEnd = -1;
            try { savedStart = Convert.ToInt32(sel.Start); savedEnd = Convert.ToInt32(sel.End); } catch { }

            RunWithUndo("OKO Alignment", () =>
            {
                if (hasShapes)
                {
                    foreach (dynamic shp in shapes)
                    {
                        try { shp.TextFrame.TextRange.ParagraphFormat.Alignment = wdAlignH; } catch { }
                        try { shp.TextFrame.VerticalAnchor = msoAnchor; } catch { }
                    }
                    return;
                }

                if (hasCells)
                {
                    foreach (dynamic cell in cells)
                    {
                        try
                        {
                            cell.Range.ParagraphFormat.Alignment = wdAlignH;
                            cell.VerticalAlignment = wdCellV;
                        }
                        catch { }
                    }
                    return;
                }

                // Ordinary paragraphs: horizontal alignment only
                sel.ParagraphFormat.Alignment = wdAlignH;
            });

            if (!hasShapes && savedStart >= 0 && savedEnd >= savedStart)
            {
                try { sel.SetRange(savedStart, savedEnd); } catch { }
            }
        }

        private static bool MatchesParagraphAlignment(object actual, AlignmentButtonKind button)
        {
            int expected = button == AlignmentButtonKind.TopLeft ? 0 : button == AlignmentButtonKind.Centre ? 1 : 2;
            return Convert.ToInt32(actual) == expected;
        }

        private static VerticalAlign? InspectUniformCellVerticalAlign(List<dynamic> cells)
        {
            VerticalAlign? uniform = null;
            foreach (dynamic cell in cells)
            {
                try
                {
                    int v = Convert.ToInt32(cell.VerticalAlignment);
                    VerticalAlign mapped = v == 0 ? VerticalAlign.Top : v == 1 ? VerticalAlign.Middle : VerticalAlign.Bottom;
                    if (!uniform.HasValue) uniform = mapped;
                    else if (uniform.Value != mapped) return null; // Mixed
                }
                catch { }
            }
            return uniform;
        }

        private static VerticalAlign? InspectUniformShapeVerticalAnchor(List<dynamic> shapes)
        {
            VerticalAlign? uniform = null;
            foreach (dynamic shp in shapes)
            {
                try
                {
                    int v = Convert.ToInt32(shp.TextFrame.VerticalAnchor);
                    VerticalAlign mapped = v == 1 ? VerticalAlign.Top : v == 3 ? VerticalAlign.Middle : VerticalAlign.Bottom;
                    if (!uniform.HasValue) uniform = mapped;
                    else if (uniform.Value != mapped) return null; // Mixed
                }
                catch { }
            }
            return uniform;
        }

        // ---- Profile Colours (11 controls) ----

        public void ApplySwatch(string swatchTag)
        {
            if (!Enum.TryParse(swatchTag, true, out SwatchKind kind)) return;
            ColorApplicationResult res = _profile.Palette.ResolveApplication(kind, _colorText, _colorFill);
            if (!res.Applied)
            {
                UiPrompts.ShowInfo("OKO - Profile Colours", res.Message);
                return;
            }

            if (!TryGetSelection(out dynamic sel, out _))
            {
                UiPrompts.ShowWarning("OKO - Profile Colours", "Open a document and select a target first.");
                return;
            }

            RunWithUndo("OKO Profile Colour", () =>
            {
                if (TryGetSelectedTextShapes((object)sel, out List<dynamic> shapes))
                {
                    foreach (dynamic shp in shapes)
                    {
                        if (res.FillOleColor.HasValue)
                        {
                            shp.Fill.Visible = -1;
                            shp.Fill.Solid();
                            shp.Fill.ForeColor.RGB = res.FillOleColor.Value;
                        }
                        if (res.TextOleColor.HasValue)
                        {
                            shp.TextFrame.TextRange.Font.Color = res.TextOleColor.Value;
                        }
                    }
                    return;
                }

                if (_tableAndBullet.TryResolveTargetCells((object)sel, out List<dynamic> cells))
                {
                    foreach (dynamic cell in cells)
                    {
                        if (res.FillOleColor.HasValue)
                        {
                            cell.Shading.Texture = 0; // wdTextureNone
                            cell.Shading.BackgroundPatternColor = res.FillOleColor.Value;
                        }
                        if (res.TextOleColor.HasValue)
                        {
                            cell.Range.Font.Color = res.TextOleColor.Value;
                        }
                    }
                    return;
                }

                // Ordinary text selection: color ONLY selected text without disturbing surrounding objects
                if (res.FillOleColor.HasValue)
                {
                    sel.Range.Shading.Texture = 0;
                    sel.Range.Shading.BackgroundPatternColor = res.FillOleColor.Value;
                }
                if (res.TextOleColor.HasValue)
                {
                    sel.Range.Font.Color = res.TextOleColor.Value;
                }
            });
        }

        // ---- Tools ----

        public void ExecuteToolAction(string tag)
        {
            switch (tag)
            {
                case "Convert":
                    RunConvertCurrencyAmounts();
                    break;
                case "Date":
                    CopyTextWithFeedback(TimeService.FormatLocalDate(TimeService.NowUtc, ActiveTimeZone));
                    break;
                case "Time":
                    CopyTextWithFeedback(TimeService.FormatLocalTimestamp(TimeService.NowUtc, ActiveTimeZone));
                    break;
                case "CleanTable":
                    _tableAndBullet.CleanTable();
                    break;
                case "CopyTable":
                case "CopyTableFormat":
                    _tableAndBullet.CopyTableFormat();
                    break;
                case "PasteTable":
                case "PasteTableFormat":
                    _tableAndBullet.PasteTableFormat();
                    break;
                case "SetDefaultTable":
                    _tableAndBullet.SetDefaultTable();
                    break;
                case "Pane":
                    OpenNativeFormatPane();
                    break;
                case "Inspect":
                    _tableAndBullet.InspectSelection();
                    break;
                case "BuildInfo":
                    UiPrompts.ShowInfo("OKO - Build Info",
                        BuildMetadata.FormatBuildInfoText("Microsoft Word (Desktop Windows)", "Microsoft 365, Office 2024, Office 2021, Office 2019"));
                    break;
            }
        }

        /// <summary>
        /// Splits the selected Word range around any Word Fields (so field codes/results remain 100% untouched),
        /// previews converted and skipped currency-labelled amounts, and applies only upon confirmation inside one UndoRecord.
        /// </summary>
        private void RunConvertCurrencyAmounts()
        {
            if (!TryGetSelection(out dynamic sel, out dynamic doc))
            {
                UiPrompts.ShowWarning("OKO - Convert", "Select text to convert first.");
                return;
            }

            // Capture selection bounds BEFORE showing dialogs!
            dynamic selectionRange = sel.Range.Duplicate;
            int origStart = Convert.ToInt32(selectionRange.Start);
            int origEnd = Convert.ToInt32(selectionRange.End);
            if (origEnd <= origStart)
            {
                UiPrompts.ShowWarning("OKO - Convert", "Select text containing currency amounts before running Convert.");
                return;
            }

            ConvertAmountsOptions opts = UiPrompts.PromptConvertAmounts(showPlainGeneralOptIn: false);
            if (!opts.Confirmed) return;

            // Verify target document/range is still available
            dynamic fullRange;
            try
            {
                fullRange = selectionRange.Duplicate;
            }
            catch
            {
                UiPrompts.ShowWarning("OKO - Convert", "The originally selected range is no longer available.");
                return;
            }

            // Collect all field spans inside or enclosing fullRange so Word fields are NEVER overwritten!
            // Checking story-level Fields catches selections that fall strictly inside a field's Result/Code!
            var fieldSpans = new List<Tuple<int, int>>();
            int fieldSkippedCount = 0;
            bool selectionInsideField = false;
            try
            {
                dynamic storyFields = null;
                try
                {
                    dynamic story = fullRange.Duplicate;
                    story.Expand(6); // wdStory: stay in this header/footer/text-frame instance.
                    storyFields = story.Fields;
                }
                catch { throw new InvalidOperationException("The selection's field boundaries could not be inspected; no amounts were changed."); }
                dynamic fieldsToCheck = storyFields ?? fullRange.Fields;
                foreach (dynamic fld in fieldsToCheck)
                {
                    try
                    {
                        int fStart = Convert.ToInt32(fld.Code.Start) - 1;
                        int fEnd = Convert.ToInt32(fld.Result.End) + 1;
                        if (fEnd <= origStart || fStart >= origEnd) continue;
                        if (fStart <= origStart && fEnd >= origEnd)
                        {
                            selectionInsideField = true;
                        }
                        int clampedStart = Math.Max(origStart, fStart);
                        int clampedEnd = Math.Min(origEnd, fEnd);
                        if (clampedEnd > clampedStart)
                        {
                            fieldSpans.Add(Tuple.Create(clampedStart, clampedEnd));
                            fieldSkippedCount++;
                        }
                    }
                    catch (Exception ex) { throw new InvalidOperationException("A field boundary could not be inspected.", ex); }
                }
            }
            catch (Exception ex)
            {
                UiPrompts.ShowWarning("OKO - Convert", "No amounts were changed because field protection could not be verified: " + ex.Message);
                return;
            }

            if (selectionInsideField && fieldSpans.Count > 0 && fieldSpans[0].Item1 <= origStart && fieldSpans[0].Item2 >= origEnd)
            {
                UiPrompts.ShowWarning("OKO - Convert",
                    "The selection is inside a Word field. Select ordinary document text separately; field values are not converted.");
                return;
            }

            fieldSpans.Sort((a, b) => a.Item1.CompareTo(b.Item1));

            // Build non-field sub-ranges
            var safeSegments = new List<Tuple<int, int>>();
            int cursor = origStart;
            foreach (var fs in fieldSpans)
            {
                if (fs.Item1 > cursor)
                {
                    safeSegments.Add(Tuple.Create(cursor, fs.Item1));
                }
                cursor = Math.Max(cursor, fs.Item2);
            }
            if (cursor < origEnd)
            {
                safeSegments.Add(Tuple.Create(cursor, origEnd));
            }

            // Compute token-level surgical edits across all non-field segments
            int totalConverted = 0;
            int totalSkipped = fieldSkippedCount;
            var detail = new StringBuilder();
            if (fieldSkippedCount > 0)
            {
                detail.AppendLine($"Protected {fieldSkippedCount} Word field(s) by splitting selection around fields.");
            }

            var plannedEdits = new List<Tuple<int, int, string, string>>(); // segStart, segEnd, origSeg, newSeg
            foreach (var seg in safeSegments)
            {
                dynamic segRange = selectionRange.Duplicate;
                segRange.SetRange(seg.Item1, seg.Item2);
                string segText = Convert.ToString(segRange.Text) ?? string.Empty;
                var prev = CurrencyAmountConverter.PreviewTextConversion(segText, opts.ScaleUnit, opts.Decimals, $"Chars {seg.Item1}-{seg.Item2}");
                totalConverted += prev.ConvertedCount;
                totalSkipped += prev.SkippedCount;
                foreach (var ch in prev.Changes)
                {
                    if (ch.Converted)
                    {
                        detail.AppendLine($"  [CONVERT] {ch.Original}  -->  {ch.Replacement}");
                    }
                    else
                    {
                        detail.AppendLine($"  [SKIP]    {ch.Original}  ({ch.Reason})");
                    }
                }
                if (prev.ConvertedCount > 0 && !string.Equals(segText, prev.ResultText, StringComparison.Ordinal))
                {
                    plannedEdits.Add(Tuple.Create(seg.Item1, seg.Item2, segText, prev.ResultText));
                }
            }

            if (totalConverted == 0)
            {
                UiPrompts.ShowInfo("OKO - Convert",
                    $"No eligible currency-labelled amounts found to convert ({totalSkipped} item(s) skipped).");
                return;
            }

            string summary = $"Converted amounts: {totalConverted} | Skipped tokens/fields: {totalSkipped}\n" +
                             "Apply replacements? (Grouped into one Word Undo action.)";
            if (!UiPrompts.ShowPreviewConfirm("OKO - Preview Convert", summary, detail.ToString()))
            {
                return;
            }

            // Apply edits from END to START so character offsets stay exact and surrounding runs/fields are preserved!
            RunWithUndo("OKO Convert Amounts", () =>
            {
                for (int i = plannedEdits.Count - 1; i >= 0; i--)
                {
                    var edit = plannedEdits[i];
                    dynamic segRange = selectionRange.Duplicate;
                    segRange.SetRange(edit.Item1, edit.Item2);
                    // Surgical Find-and-Replace inside segRange preserves character formatting on untouched words!
                    var preview = CurrencyAmountConverter.PreviewTextConversion(edit.Item3, opts.ScaleUnit, opts.Decimals);
                    foreach (var change in preview.Changes)
                    {
                        if (!change.Converted) continue;
                        dynamic findRange = selectionRange.Duplicate;
                        findRange.SetRange(edit.Item1, edit.Item2);
                        dynamic find = findRange.Find;
                        find.ClearFormatting();
                        find.Replacement.ClearFormatting();
                        find.Text = change.Original;
                        find.Replacement.Text = change.Replacement;
                        find.Forward = true;
                        find.Wrap = 0; // wdFindStop
                        find.MatchCase = true;
                        find.MatchWildcards = false;
                        find.Execute(Replace: 1); // wdReplaceOne
                    }
                }
            });
        }

        private void OpenNativeFormatPane()
        {
            if (!TryGetSelection(out dynamic sel, out _)) return;
            try
            {
                if (TryGetSelectedTextShapes((object)sel, out _))
                {
                    if (ComHelper.TryExecuteMso(_app.CommandBars, "ObjectFormatDialog")) return;
                }
                if (_tableAndBullet.TryResolveTargetCells((object)sel, out _))
                {
                    if (ComHelper.TryExecuteMso(_app.CommandBars, "TableProperties")) return;
                }
                if (!ComHelper.TryExecuteMso(_app.CommandBars, "ObjectFormatDialog"))
                {
                    _app.Dialogs[175].Show(); // wdDialogFormatParagraph fallback
                }
            }
            catch
            {
                UiPrompts.ShowInfo("OKO - Pane", "Native formatting pane is unavailable for the current selection.");
            }
        }

        public bool TryGetSelectedTextShapes(object selObj, out List<dynamic> shapes)
        {
            dynamic sel = selObj;
            shapes = new List<dynamic>();
            try
            {
                int selType = Convert.ToInt32(sel.Type);
                if (selType == 8 && sel.ShapeRange != null && Convert.ToInt32(sel.ShapeRange.Count) > 0)
                {
                    foreach (dynamic shp in sel.ShapeRange)
                    {
                        CollectWordTextShapesRecursive(shp, shapes);
                    }
                    return shapes.Count > 0;
                }
            }
            catch { }
            return false;
        }

        private static void CollectWordTextShapesRecursive(dynamic shp, List<dynamic> target)
        {
            try
            {
                int shpType = 0;
                try { shpType = Convert.ToInt32(shp.Type); } catch { }
                if (shpType == 6) // msoGroup = 6
                {
                    foreach (dynamic child in shp.GroupItems)
                    {
                        CollectWordTextShapesRecursive(child, target);
                    }
                    return;
                }

                if (Convert.ToInt32(shp.TextFrame.HasText) != 0 || shp.TextFrame != null)
                {
                    target.Add(shp);
                }
            }
            catch { }
        }

        private string BuildSelectionTargetKey(dynamic sel)
        {
            try
            {
                return $"{sel.Document.Name}|{sel.StoryType}|{sel.Start}|{sel.End}";
            }
            catch
            {
                return "unknown";
            }
        }

        private static void CopyTextWithFeedback(string text)
        {
            if (!ClipboardHelper.TrySetUnicodeText(text, out string err))
            {
                UiPrompts.ShowError("OKO - Clipboard", err);
            }
        }

        public void ExecuteTablePresetAction(string tag) => _tableAndBullet.ExecuteTablePresetAction(tag);
        public string GetTablePresetsMenuXml(string idPrefix) =>
            WordTableFormatBridge.BuildTablePresetsMenuXml(_tablePresets, TableHostKind.Word, "OnTablePresetAction", idPrefix);

        // ---- Automation bridge for desktop integration tests ----

        public string InvokeCommandForAutomation(string commandId, string arg)
        {
            try
            {
                switch (commandId)
                {
                    case "Paragraph": ExecuteParagraphAction(arg); return "OK";
                    case "Margin": ExecuteMarginAction(arg); return "OK";
                    case "Bullet": ExecuteBulletAction(arg); return "OK";
                    case "Align": ExecuteAlignmentAction(arg); return "OK";
                    case "SetColorModes":
                        var p = arg.Split(',');
                        _colorText = bool.Parse(p[0]);
                        _colorFill = bool.Parse(p[1]);
                        return "OK";
                    case "Swatch": ApplySwatch(arg); return "OK";
                    case "Tool": ExecuteToolAction(arg); return "OK";
                    case "TablePreset": ExecuteTablePresetAction(arg); return "OK";
                    case "GetTableMenu": return GetTablePresetsMenuXml(string.IsNullOrEmpty(arg) ? "autoWd" : arg);
                    default: return "UNKNOWN:" + commandId;
                }
            }
            catch (Exception ex)
            {
                return "ERROR:" + ex.Message;
            }
        }
    }
}
