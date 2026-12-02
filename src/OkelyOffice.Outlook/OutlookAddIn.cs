using System;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using OkelyOffice.ComInterop;

namespace OkelyOffice.Outlook
{
    /// <summary>
    /// COM Add-in entry point for Classic Outlook on Windows (ProgId: OkelyOffice.OutlookAddIn).
    /// Keeps OnConnection ultra-fast (&lt;50 ms) to satisfy Outlook's Resiliency startup budget.
    /// </summary>
    [ComVisible(true)]
    [Guid("E110C3A1-7B2D-4C8E-9A11-000400000004")]
    [ProgId("OkelyOffice.OutlookAddIn")]
    [ClassInterface(ClassInterfaceType.AutoDual)]
    public class OutlookAddIn : IDTExtensibility2, IRibbonExtensibility
    {
        private static bool _resolverHooked;
        private object _application;
        private object _controllerObj;

        static OutlookAddIn()
        {
            EnsureResolver();
        }

        private static void EnsureResolver()
        {
            if (_resolverHooked) return;
            _resolverHooked = true;
            string loc = typeof(OutlookAddIn).Assembly.Location;
            if (string.IsNullOrEmpty(loc)) return;
            string baseDir = Path.GetDirectoryName(loc);
            AppDomain.CurrentDomain.AssemblyResolve += (sender, args) =>
            {
                if (string.IsNullOrEmpty(baseDir)) return null;
                try
                {
                    string name = new AssemblyName(args.Name).Name;
                    string path = Path.Combine(baseDir, name + ".dll");
                    if (File.Exists(path)) return Assembly.LoadFrom(path);
                }
                catch { }
                return null;
            };
        }

        private OutlookController Controller
        {
            get
            {
                if (_controllerObj == null)
                {
                    _controllerObj = new OutlookController(_application);
                }
                return (OutlookController)_controllerObj;
            }
        }

        public void OnConnection(object Application, ext_ConnectMode ConnectMode, object AddInInst, ref Array custom)
        {
            EnsureResolver();
            _application = Application;
            try
            {
                dynamic addIn = AddInInst;
                addIn.Object = this;
            }
            catch { }
        }

        public void OnStartupComplete(ref Array custom)
        {
            Controller.InitializeHostHooks();
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnBeginShutdown(ref Array custom)
        {
            if (_controllerObj != null)
            {
                ((OutlookController)_controllerObj).CleanupHostHooks();
            }
        }

        public void OnDisconnection(ext_DisconnectMode RemoveMode, ref Array custom)
        {
            if (_controllerObj != null)
            {
                ((OutlookController)_controllerObj).CleanupHostHooks();
                _controllerObj = null;
            }
            ComHelper.SafeRelease(_application);
            _application = null;
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        public string GetCustomUI(string RibbonID)
        {
            switch (RibbonID)
            {
                case "Microsoft.Outlook.Mail.Compose":
                    return ComHelper.ReadEmbeddedResource(typeof(OutlookAddIn).Assembly, "MailComposeRibbon.xml");
                case "Microsoft.Outlook.Mail.Read":
                    return ComHelper.ReadEmbeddedResource(typeof(OutlookAddIn).Assembly, "MailReadRibbon.xml");
                case "Microsoft.Outlook.Explorer":
                    return ComHelper.ReadEmbeddedResource(typeof(OutlookAddIn).Assembly, "ExplorerRibbon.xml");
                case "Microsoft.Outlook.Appointment":
                case "Microsoft.Outlook.MeetingRequest.Read":
                case "Microsoft.Outlook.MeetingRequest.Send":
                    return ComHelper.ReadEmbeddedResource(typeof(OutlookAddIn).Assembly, "AppointmentRibbon.xml");
                default:
                    return null;
            }
        }

        // ---- Automation entry points for desktop integration tests ----
        public string InvokeCommand(string commandId, string arg = "", object contextObj = null)
            => Controller.InvokeCommandForAutomation(commandId, arg, contextObj);
        public string GetRibbonXmlForId(string ribbonId) => GetCustomUI(ribbonId) ?? string.Empty;
        public string FormatWordEditorDocumentForTest(object wordDoc)
            => Controller.FormatWordEditorDocumentForTest(wordDoc);

        // ---- Ribbon Callbacks (every callback preserves exact invoking control.Context!) ----
        public void OnRibbonLoad(IRibbonUI ribbon) => Controller.OnRibbonLoad(ribbon);

        public void OnDraftAction(IRibbonControl control) => Controller.ExecuteDraftAction(control.Tag, control.Context);
        public bool GetDraftFormatEnabled(IRibbonControl control) => Controller.IsEditableDraftAvailable(control.Context);
        public bool GetInlineEditorEnabled(IRibbonControl control) => Controller.IsInlineDraftAvailable(control.Context);

        public void OnEditorAction(IRibbonControl control) => Controller.ExecuteEditorAction(control.Tag, control.Context);
        public void OnMarginAction(IRibbonControl control) => Controller.ExecuteMarginAction(control.Tag, control.Context);
        public void OnBulletAction(IRibbonControl control) => Controller.ExecuteBulletAction(control.Tag, control.Context);
        public bool GetBulletProfileEnabled(IRibbonControl control) => Controller.HasValidBulletPreset;
        public void OnAlignAction(IRibbonControl control) => Controller.ExecuteAlignmentAction(control.Tag, control.Context);

        public bool GetBrandProfileVisible(IRibbonControl control) => Controller.HasBrandProfile;
        public string GetProfileGroupLabel(IRibbonControl control) => Controller.GetProfileGroupLabel();
        public string GetSwatchLabel(IRibbonControl control) => Controller.GetSwatchLabel(control.Tag);
        public bool GetColorTextPressed(IRibbonControl control) => Controller.ColorTextMode;
        public void OnColorTextToggle(IRibbonControl control, bool pressed) => Controller.SetColorTextMode(pressed);
        public bool GetColorFillPressed(IRibbonControl control) => Controller.ColorFillMode;
        public void OnColorFillToggle(IRibbonControl control, bool pressed) => Controller.SetColorFillMode(pressed);
        public void OnSwatchAction(IRibbonControl control) => Controller.ApplySwatch(control.Tag, control.Context);

        public void OnExportAction(IRibbonControl control) => Controller.ExecuteExportOrApprovalAction(control.Tag, control.Context);
        public string GetSaveFolderSupertip(IRibbonControl control) => Controller.GetSaveFolderSupertip();
        public bool GetApprovalBccGuardPressed(IRibbonControl control) => Controller.ApprovalBccGuard;
        public void OnApprovalBccGuardToggle(IRibbonControl control, bool pressed) => Controller.SetApprovalBccGuard(pressed);

        public void OnCopyDetailAction(IRibbonControl control) => Controller.ExecuteCopyDetailAction(control.Tag, control.Context);

        public string GetItemTimeButtonLabel(IRibbonControl control) => Controller.GetExplorerCopyLabel(control.Context, "Email time", "Meeting time");
        public string GetPersonDayButtonLabel(IRibbonControl control) => Controller.GetExplorerCopyLabel(control.Context, "Sender + day", "Organiser + day");
        public string GetPersonTimeButtonLabel(IRibbonControl control) => Controller.GetExplorerCopyLabel(control.Context, "Sender + time", "Organiser + time");

        public bool GetZuluPressed(IRibbonControl control) => Controller.ZuluUtc;
        public void OnZuluToggle(IRibbonControl control, bool pressed) => Controller.SetZuluUtc(pressed);
        public string GetTimeButtonLabel(IRibbonControl control) => Controller.ZuluUtc ? "Time (UTC)" : "Time (Perth)";
        public string GetBuildIndicatorLabel(IRibbonControl control) => Controller.GetBuildIndicatorLabel();
        public void OnTimeAction(IRibbonControl control) => Controller.ExecuteTimeOrAboutAction(control.Tag);
    }
}
