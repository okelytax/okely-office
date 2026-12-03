using System;
using System.Collections;
using System.Collections.Generic;
using System.Dynamic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using OkelyOffice.ComInterop.Dialogs;
using OkelyOffice.Core;
using OkelyOffice.Core.Excel;

namespace OkelyOffice.IntegrationTests
{
    /// <summary>Fault-injection tests through the actual host adapters, without COM registration or an Office process.</summary>
    internal static class SafeRegressionTests
    {
        private static string _payload;
        private static readonly Dictionary<string, Assembly> Assemblies = new Dictionary<string, Assembly>();

        public static int Run(string setup, bool directOffice = false, string hosts = "all")
        {
            string work = Path.Combine(Path.GetTempPath(), "OkelyOffice_Safe_" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(work);
            _payload = Path.Combine(work, "payload"); Directory.CreateDirectory(_payload);
            string previousData = Environment.GetEnvironmentVariable("OKELY_OFFICE_DATA_DIR");
            string previousHeadless = Environment.GetEnvironmentVariable("OKELY_OFFICE_HEADLESS");
            string previousProfile = Environment.GetEnvironmentVariable("OKELY_OFFICE_PROFILE_PATH");
            Environment.SetEnvironmentVariable("OKELY_OFFICE_DATA_DIR", Path.Combine(work, "data"));
            Environment.SetEnvironmentVariable("OKELY_OFFICE_HEADLESS", "1");
            Environment.SetEnvironmentVariable("OKELY_OFFICE_PROFILE_PATH", Path.Combine(work, "missing.ini"));
            Directory.CreateDirectory(Path.Combine(work, "data"));
            File.WriteAllText(Path.Combine(work, "data", "OfficeProfile.ini"), "Schema=1\nApprovalBccPlaceholder=do-not-send-test");
            var ctx = new IntegrationContext { WorkDir = work, DisposableInstallDir = _payload, DirectOffice = directOffice };
            try
            {
                Assembly setupAssembly = Assembly.Load(File.ReadAllBytes(setup));
                using (Stream stream = setupAssembly.GetManifestResourceStream("OkelyOffice.Setup.Payload.zip"))
                using (var zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    foreach (var entry in zip.Entries)
                    {
                        if (entry.Name != entry.FullName) throw new IOException("Unexpected nested payload path.");
                        using (Stream input = entry.Open())
                        using (Stream output = File.Create(Path.Combine(_payload, entry.Name))) input.CopyTo(output);
                    }
                }
                foreach (string host in new[] { "Excel", "Word", "PowerPoint", "Outlook" })
                    Assemblies[host] = Assembly.Load(File.ReadAllBytes(Path.Combine(_payload, "OkelyOffice." + host + ".dll")));
                Check(ctx, "Setup", "D1 Office process names guarded", () => { Require(Program.IsOfficeProcessName("WINWORD") && !Program.IsOfficeProcessName("test")); });
                Check(ctx, "Excel", "D2 failed replacement restored through real name adapter", NameRollback);
                Check(ctx, "Excel", "D5 backup persistence failure prevents every style write", BackupFailure);
                Check(ctx, "Excel", "D5 underline changes alter the Quick Style signature", UnderlineSignature);
                Check(ctx, "Excel", "D5 failed reset retains recovery metadata", ResetFailure);
                Check(ctx, "Excel", "D6 Show Names reads the calculated value", NameValue);
                Check(ctx, "Word", "D7 Copy Table reads supported Flat OPC style XML", CopyWordStyle);
                Check(ctx, "Word", "D7 partial transfer restores style XML and all four paddings", WordTransferRollback);
                Check(ctx, "Word", "D8 Clean Table stays in the selected story", CleanWordStory);
                Check(ctx, "Word", "D8 Convert stays in a header and protects fields", ConvertWordStory);
                Check(ctx, "Word", "D9 changing horizontal alignment starts at Top", WordAlignment);
                Check(ctx, "PowerPoint", "D10 legacy bullet update uses selected character offset", PowerPointBulletOffset);
                Check(ctx, "Outlook", "D11 configured guard reaches Outlook controller", ApprovalGuard);
                Check(ctx, "Outlook", "D12 failed inline pop-out aborts before Save or SaveAs", InlineFailure);
                Check(ctx, "Outlook", "D12 detached MSG verification checks text and attachments, then closes", DetachedDraftVerification);
                if (directOffice)
                {
                    if (hosts == "all" || hosts.Contains("excel")) ExcelIntegrationTests.Run(ctx);
                    if (hosts == "all" || hosts.Contains("word")) WordIntegrationTests.Run(ctx);
                    if (hosts == "all" || hosts.Contains("powerpoint")) PowerPointIntegrationTests.Run(ctx);
                    if (hosts == "all" || hosts.Contains("outlook"))
                    {
                        object outlook = Activator.CreateInstance(TypeFor("Outlook", "OutlookAddIn"));
                        Call(typeof(OutlookIntegrationTests), "RunWordEditorDraftFormatterVerification", ctx, outlook.GetType(), outlook);
                        ctx.Skip("Outlook", "Live Exchange/MAPI operations", "A disposable mailbox profile is required; the active mailbox was not opened.");
                    }
                }
            }
            catch (Exception ex) { ctx.Fail("Safe", "Package or adapter setup", ex.ToString()); }
            finally
            {
                UiPrompts.AutomationHook = null;
                ctx.DisconnectDirectAddIns();
                Environment.SetEnvironmentVariable("OKELY_OFFICE_DATA_DIR", previousData);
                Environment.SetEnvironmentVariable("OKELY_OFFICE_HEADLESS", previousHeadless);
                Environment.SetEnvironmentVariable("OKELY_OFFICE_PROFILE_PATH", previousProfile);
                try { Directory.Delete(work, true); } catch { }
            }
            Console.WriteLine($"Integration regressions: {ctx.Passed} passed, {ctx.Failed} failed, {ctx.Skipped} skipped. No add-ins registered; " +
                (directOffice ? "disposable Office documents used; active mailbox not opened." : "no Office or mailbox session started."));
            return ctx.Failed == 0 ? 0 : 1;
        }

        private static Type TypeFor(string host, string name) => Assemblies[host].GetType("OkelyOffice." + host + "." + name, true);
        private static object Create(string host, string name, params object[] args) => Activator.CreateInstance(TypeFor(host, name), args);
        private static object Call(object target, string name, params object[] args)
        {
            Type type = target as Type ?? target.GetType();
            return type.GetMethod(name, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static | BindingFlags.Instance).Invoke(target is Type ? null : target, args);
        }
        private static void Require(bool value) { if (!value) throw new InvalidOperationException("Regression assertion failed."); }
        private static void Check(IntegrationContext ctx, string host, string name, Action action)
        {
            try { UiPrompts.ClearLastNotification(); action(); ctx.Pass(host, name); }
            catch (Exception ex) { ctx.Fail(host, name, (ex.InnerException ?? ex).ToString()); }
        }

        private static void NameRollback()
        {
            var old = new FakeCom().Value("RefersTo", "=7").Value("Comment", "original").Value("Visible", false);
            bool fail = true;
            old.OnSet = (name, value) => { if (name == "RefersTo" && (string)value != "=7" && fail) { fail = false; throw new IOException("Injected partial failure"); } };
            var names = new FakeCom().Method("Item", args => old);
            var wb = new FakeCom().Value("Names", names);
            var before = new Dictionary<string, Tuple<string, string, bool>> { { "Okely_Check", Tuple.Create("=7", "original", false) } };
            bool success = (bool)Call(TypeFor("Excel", "ExcelLambdaCommands"), "InstallWithRollback", wb,
                new List<DefinedNameSpec> { DefinedNameCatalog.FindByName("Okely_Check") }, before);
            Require(!success && (string)old.Values["RefersTo"] == "=7" && (string)old.Values["Comment"] == "original" && !(bool)old.Values["Visible"]);
        }

        private static void BackupFailure()
        {
            int writes = 0;
            var style = Style(-4142).Value("IncludeNumber", false).Value("IncludeFont", true).Value("IncludeAlignment", false)
                .Value("IncludeBorder", true).Value("IncludePatterns", true).Value("IncludeProtection", false).Value("NumberFormat", "General");
            ((FakeCom)style.Values["Font"]).OnSet = (name, value) => writes++;
            var parts = new FakeCom().Value("Count", 0).Method("Add", args => { throw new IOException("Recovery storage unavailable"); });
            var wb = new FakeCom().Value("Styles", new FakeCom { OnIndex = args => style }).Value("CustomXMLParts", parts);
            var controller = Create("Excel", "ExcelController", new FakeCom().Value("ActiveWorkbook", wb));
            object commands = Create("Excel", "ExcelStyleCommands", controller);
            Call(commands, "ToggleProfileQuickStyles", true);
            Require(writes == 0 && (UiPrompts.LastNotification ?? "").Contains("No styles were changed"));
        }

        private static void ResetFailure()
        {
            bool deleted = false;
            var part = new FakeCom().Value("NamespaceURI", "urn:okely-office:profile-quick-styles:v1")
                .Value("XML", "<backup marker=\"OkelyProfileQuickStylesBackup\"/>").Method("Delete", args => { deleted = true; return null; });
            var parts = new FakeCom { OnIndex = args => part }; parts.Value("Count", 1);
            var wb = new FakeCom().Value("CustomXMLParts", parts).Method("Activate", args => null);
            var app = new FakeCom().Value("ActiveWorkbook", wb).Value("DisplayAlerts", true).Value("ScreenUpdating", true)
                .Value("Workbooks", new FakeCom().Method("Add", args => { throw new IOException("Injected fresh-workbook failure"); }));
            Call(Create("Excel", "ExcelStyleCommands", Create("Excel", "ExcelController", app)), "ToggleProfileQuickStyles", false);
            Require(!deleted && (UiPrompts.LastNotification ?? "").Contains("Recovery XML was retained"));
        }

        private static FakeCom Style(int underline)
        {
            var font = new FakeCom().Value("Name", "Test Font").Value("Size", 11.0).Value("Bold", false).Value("Italic", false).Value("Color", 0).Value("Underline", underline).Value("TintAndShade", 0.0);
            var border = new FakeCom().Value("LineStyle", -4142);
            var borders = new FakeCom { OnIndex = args => border };
            return new FakeCom().Value("Font", font).Value("Interior", new FakeCom().Value("Pattern", -4142)).Value("Borders", borders);
        }

        private static void UnderlineSignature()
        {
            FakeCom style = Style(-4142);
            var styles = new FakeCom { OnIndex = args => style };
            var wb = new FakeCom().Value("Styles", styles);
            string before = (string)Call(TypeFor("Excel", "ExcelStyleCommands"), "ComputeQuickStylesSignature", wb);
            ((FakeCom)style.Values["Font"]).Values["Underline"] = 2;
            string after = (string)Call(TypeFor("Excel", "ExcelStyleCommands"), "ComputeQuickStylesSignature", wb);
            Require(before != after);
        }

        private static void NameValue()
        {
            var name = new FakeCom().Value("RefersTo", "=3+4").Value("Name", "TestValue").Value("Value", "=3+4");
            var sheet = new FakeCom().Method("Evaluate", args => 7.0);
            var wb = new FakeCom().Value("Worksheets", new FakeList(sheet));
            Require((string)Call(TypeFor("Excel", "ExcelLambdaCommands"), "ReadNameValuePreview", wb, name) == "7");
        }

        private static object WordController(FakeCom selection, FakeCom doc)
        {
            var app = new FakeCom().Value("Documents", new FakeList(doc)).Value("ActiveWindow", new FakeCom().Value("Selection", selection).Value("Document", doc));
            return Create("Word", "WordController", app);
        }

        private static void CopyWordStyle()
        {
            const string xml = "<root xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:styles><w:style w:type=\"table\" w:styleId=\"Test\"><w:name w:val=\"Test Table\"/></w:style></w:styles><w:tblStyle w:val=\"Test\"/></root>";
            var table = new FakeCom().Value("Style", new FakeCom().Value("NameLocal", "Test Table"))
                .Value("Range", new FakeCom().Value("WordOpenXML", xml).Value("Document", new FakeCom()))
                .Value("TopPadding", 1f).Value("BottomPadding", 2f).Value("LeftPadding", 3f).Value("RightPadding", 4f);
            var selection = SelectionForCell(null, table);
            object commands = Create("Word", "WordTableAndBulletCommands", WordController(selection, new FakeCom()));
            Call(commands, "CopyTable");
            object snapshot = commands.GetType().GetField("_tableSnapshot", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(commands);
            Require(snapshot != null && ((Dictionary<string, string>)snapshot.GetType().GetProperty("Definitions").GetValue(snapshot)).Count == 1);
        }

        private static void CleanWordStory()
        {
            var story = new FakeStory { Text = "   Header text\r" };
            var range = new FakeRange(story, 0, story.Text.Length);
            Call(TypeFor("Word", "WordTableAndBulletCommands"), "CleanSingleCell", new FakeCom().Value("Range", range));
            Require(story.Text == "Header text\r");
        }

        private static void WordTransferRollback()
        {
            const string sourceXml = "<root xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:styles><w:style w:type=\"table\" w:styleId=\"Test\"><w:name w:val=\"Test Table\"/><w:tblPr><w:tblInd w:w=\"20\"/></w:tblPr></w:style></w:styles><w:tblStyle w:val=\"Test\"/></root>";
            string beforeXml = sourceXml.Replace("w:w=\"20\"", "w:w=\"0\"");
            string currentXml = beforeXml;
            string file = Path.Combine(Path.GetDirectoryName(_payload), "target.docx"); File.WriteAllText(file, "Synthetic saved target");
            var sourceDoc = new FakeCom();
            var targetDoc = new FakeCom().Value("FullName", file).Value("Saved", true).Value("ReadOnly", false)
                .Value("Content", new FakeCom { OnGet = name => name == "WordOpenXML" ? currentXml : null });
            FakeCom MakeTable(FakeCom doc, string xml, float padding) => new FakeCom()
                .Value("Style", new FakeCom().Value("NameLocal", "Test Table"))
                .Value("Range", new FakeCom().Value("WordOpenXML", xml).Value("Document", doc).Value("Start", 0).Value("End", 10))
                .Value("TopPadding", padding).Value("BottomPadding", padding).Value("LeftPadding", padding).Value("RightPadding", padding);
            FakeCom source = MakeTable(sourceDoc, sourceXml, 4f), target = MakeTable(targetDoc, beforeXml, 1f);
            bool fail = true;
            target.OnSet = (name, value) =>
            {
                if (name == "Style") target.Values[name] = new FakeCom().Value("NameLocal", value);
                if (name == "TopPadding" && Convert.ToSingle(value) == 4f && fail) { fail = false; throw new IOException("Injected padding failure after transfer"); }
            };
            int transfers = 0, restores = 0;
            var staging = new FakeCom().Value("Content", new FakeCom().Value("WordOpenXML", sourceXml).Method("InsertXML", args => null))
                .Method("SaveAs2", args => { File.WriteAllText((string)args[0], "Synthetic staged source"); return null; }).Method("Close", args => null);
            var window = new FakeCom().Value("Selection", SelectionForCell(null, source)).Value("Document", sourceDoc);
            var app = new FakeCom().Value("Documents", new FakeCom().Value("Count", 2).Method("Add", args => staging)).Value("ActiveWindow", window)
                .Method("OrganizerCopy", args =>
                {
                    if (((string)args[0]).Contains("target-before")) { restores++; currentXml = beforeXml; }
                    else { transfers++; currentXml = sourceXml; }
                    return null;
                });
            var commands = Create("Word", "WordTableAndBulletCommands", Create("Word", "WordController", app));
            Call(commands, "CopyTable");
            window.Value("Selection", SelectionForCell(null, target)).Value("Document", targetDoc);
            Call(commands, "PasteTable");
            Require(transfers == 1 && restores == 1 && currentXml == beforeXml &&
                new[] { "TopPadding", "BottomPadding", "LeftPadding", "RightPadding" }.All(n => Convert.ToSingle(target.Values[n]) == 1f) &&
                (UiPrompts.LastNotification ?? "").Contains("restored and verified"));
        }

        private static void ConvertWordStory()
        {
            var story = new FakeStory { Text = "$1,250,000 and $900,000" };
            var range = new FakeRange(story, 0, story.Text.Length);
            story.Fields = new FakeList(new FakeCom().Value("Code", new FakeRange(story, 15, 16)).Value("Result", new FakeRange(story, 16, story.Text.Length - 1)));
            var selection = new FakeCom().Value("Range", range);
            UiPrompts.AutomationHook = new ConfirmHook();
            try { Call(WordController(selection, new FakeCom()), "RunConvertCurrencyAmounts"); }
            finally { UiPrompts.AutomationHook = null; }
            Require(story.Text == "$1.3m and $900,000");
        }

        private static FakeCom SelectionForCell(FakeCom cell, FakeCom table)
        {
            return new FakeCom().Value("Type", 1).Value("Information", new FakeCom { OnIndex = args => true })
                .Value("Tables", new FakeList(table)).Value("Cells", cell == null ? new FakeList() : new FakeList(cell))
                .Value("Range", new FakeCom().Value("Start", 1).Value("End", 1)).Value("Start", 1).Value("End", 1)
                .Method("SetRange", args => null);
        }

        private static void WordAlignment()
        {
            var paragraph = new FakeCom().Value("Alignment", 2);
            var cell = new FakeCom().Value("VerticalAlignment", 0).Value("Range", new FakeCom().Value("ParagraphFormat", paragraph));
            var table = new FakeCom().Value("Range", new FakeCom().Value("Start", 0).Value("End", 10));
            Call(WordController(SelectionForCell(cell, table), new FakeCom()), "ExecuteAlignmentAction", "TopLeft");
            Require(Convert.ToInt32(cell.Values["VerticalAlignment"]) == 0 && Convert.ToInt32(paragraph.Values["Alignment"]) == 0);
        }

        private static void PowerPointBulletOffset()
        {
            int capturedStart = 0;
            var bullet = new FakeCom().Value("Visible", -1);
            var legacy = new FakeCom().Method("Characters", args => { capturedStart = Convert.ToInt32(args[0]); return new FakeCom().Value("ParagraphFormat", new FakeCom().Value("Bullet", bullet)); });
            var shape = new FakeCom().Value("TextFrame", new FakeCom().Value("TextRange", legacy));
            Call(TypeFor("PowerPoint", "PowerPointTableAndBulletCommands"), "SetLegacyBullet", shape, new FakeCom().Value("Start", 27).Value("Length", 8), 0);
            Require(capturedStart == 27 && Convert.ToInt32(bullet.Values["Visible"]) == 0);
        }

        private static void ApprovalGuard()
        {
            object controller = Create("Outlook", "OutlookController", new FakeCom());
            var profile = (ProfileConfig)controller.GetType().GetProperty("Profile").GetValue(controller);
            Require(profile.ApprovalBccPlaceholder == "do-not-send-test");
        }

        private static void InlineFailure()
        {
            int saved = 0;
            var mail = new FakeCom().Value("Class", 43).Value("Subject", "Synthetic draft").Value("Sent", false).Value("Submitted", false)
                .Value("Parent", new FakeCom().Value("Name", "Drafts").Value("EntryID", "drafts").Value("Store", new FakeCom().Method("GetDefaultFolder", args => new FakeCom().Value("EntryID", "outbox"))))
                .Method("Display", args => { throw new IOException("Injected pop-out failure"); })
                .Method("Save", args => { saved++; return null; }).Method("SaveAs", args => { saved++; return null; });
            var context = new FakeCom().Value("Class", 34).Value("ActiveInlineResponse", mail)
                .Value("ActiveInlineResponseWordEditor", new FakeCom().Value("Content", new FakeCom().Value("Text", "Latest draft")));
            object controller = Create("Outlook", "OutlookController", new FakeCom());
            controller.GetType().GetProperty("SessionExportFolder").SetValue(controller, _payload);
            Call(Create("Outlook", "OutlookExportAndApprovalCommands", controller), "RunSaveEmail", context, false);
            Require(saved == 0 && (UiPrompts.LastNotification ?? "").Contains("Injected pop-out failure"));
        }

        private static void DetachedDraftVerification()
        {
            int closed = 0;
            var attachments = new FakeCom().Value("Count", 2);
            var detached = new FakeCom().Value("Class", 43).Value("Body", "Latest draft\r\n").Value("Attachments", attachments)
                .Method("Close", args => { Require(Convert.ToInt32(args[0]) == 1); closed++; return null; });
            var app = new FakeCom().Value("Session", new FakeCom().Method("OpenSharedItem", args => detached));
            object commands = Create("Outlook", "OutlookExportAndApprovalCommands", Create("Outlook", "OutlookController", app));
            Call(commands, "VerifySavedDraftExport", "synthetic.msg", "Latest draft\r", 2);
            Require(closed == 1);
            foreach (bool changeText in new[] { true, false })
            {
                detached.Values["Body"] = changeText ? "Old draft\r" : "Latest draft\r";
                attachments.Values["Count"] = changeText ? 2 : 1;
                bool rejected = false;
                try { Call(commands, "VerifySavedDraftExport", "synthetic.msg", "Latest draft\r", 2); }
                catch (TargetInvocationException ex) { rejected = ex.InnerException is InvalidOperationException; }
                Require(rejected);
            }
            Require(closed == 3);
        }
    }

    public sealed class FakeCom : DynamicObject
    {
        public readonly Dictionary<string, object> Values = new Dictionary<string, object>();
        public readonly Dictionary<string, Func<object[], object>> Methods = new Dictionary<string, Func<object[], object>>();
        public Action<string, object> OnSet;
        public Func<string, object> OnGet;
        public Func<object[], object> OnIndex;
        public FakeCom Value(string name, object value) { Values[name] = value; return this; }
        public FakeCom Method(string name, Func<object[], object> method) { Methods[name] = method; return this; }
        public override bool TryGetMember(GetMemberBinder binder, out object result)
        {
            if (Values.TryGetValue(binder.Name, out result)) return true;
            result = OnGet?.Invoke(binder.Name); return result != null;
        }
        public override bool TrySetMember(SetMemberBinder binder, object value) { Values[binder.Name] = value; OnSet?.Invoke(binder.Name, value); return true; }
        public override bool TryInvokeMember(InvokeMemberBinder binder, object[] args, out object result)
        {
            if (Methods.TryGetValue(binder.Name, out var method)) { result = method(args); return true; }
            result = null; return false;
        }
        public override bool TryGetIndex(GetIndexBinder binder, object[] indexes, out object result)
        {
            if (OnIndex != null) { result = OnIndex(indexes); return true; }
            result = null; return false;
        }
    }

    public sealed class FakeList : IEnumerable
    {
        private readonly object[] _items;
        public FakeList(params object[] items) { _items = items; }
        public int Count => _items.Length;
        public object this[int index] => _items[index - 1];
        public IEnumerator GetEnumerator() => _items.GetEnumerator();
    }

    public sealed class FakeStory { public string Text; public FakeList Fields = new FakeList(); }
    public sealed class FakeRange
    {
        private readonly FakeStory _story;
        public int Start { get; set; }
        public int End { get; set; }
        public int StoryType => 7;
        public FakeRange(FakeStory story, int start, int end) { _story = story; Start = start; End = end; }
        public FakeRange Duplicate => new FakeRange(_story, Start, End);
        public FakeList Fields => _story.Fields;
        public FakeCom Format => new FakeCom();
        public string Text => _story.Text.Substring(Start, Math.Min(End, _story.Text.Length) - Start);
        public FakeList Paragraphs => new FakeList(new FakeCom().Value("Range", this).Value("Format", new FakeCom()));
        public FakeCom ListFormat => new FakeCom().Value("ListType", 0);
        public FakeFind Find => new FakeFind(this, _story);
        public void SetRange(int start, int end) { Start = start; End = Math.Min(end, _story.Text.Length); }
        public void Expand(int unit) { Start = 0; End = _story.Text.Length; }
        public void Delete() { _story.Text = _story.Text.Remove(Start, End - Start); }
    }
    public sealed class FakeFind
    {
        private readonly FakeRange _range; private readonly FakeStory _story;
        public FakeFind(FakeRange range, FakeStory story) { _range = range; _story = story; }
        public string Text { get; set; }
        public FakeReplacement Replacement { get; } = new FakeReplacement();
        public bool Forward { get; set; } public int Wrap { get; set; } public bool MatchCase { get; set; } public bool MatchWildcards { get; set; }
        public void ClearFormatting() { }
        public bool Execute(int Replace = 0)
        {
            int index = _story.Text.IndexOf(Text, _range.Start, _range.End - _range.Start, StringComparison.Ordinal);
            if (index < 0) return false;
            _story.Text = _story.Text.Remove(index, Text.Length).Insert(index, Replacement.Text); return true;
        }
    }
    public sealed class FakeReplacement { public string Text { get; set; } public void ClearFormatting() { } }
    internal sealed class ConfirmHook : IUiAutomationHook
    {
        public bool? Confirm(string title, string message) => true;
        public string PromptText(string title, string prompt, string initial) => initial;
        public ConvertAmountsOptions PromptConvertAmounts(bool showPlainGeneralOptIn) => new ConvertAmountsOptions { Confirmed = true, ScaleUnit = AmountScaleUnit.M, Decimals = 1 };
        public BasisPointsChoice PromptBasisPoints() => BasisPointsChoice.Cancel;
        public List<string> PromptNamePicker(IReadOnlyList<DefinedNameSpec> names) => null;
        public SaveFolderChoice PromptSaveFolder(string currentFolder, string defaultDownloads) => null;
        public void Notify(string level, string title, string message) { }
    }
}
