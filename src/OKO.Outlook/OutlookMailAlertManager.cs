using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;
using OKO.Core;
using OKO.Core.Outlook;

namespace OKO.Outlook
{
    /// <summary>
    /// Microsoft Outlook ApplicationEvents_11 ({0006302C-0000-0000-C000-000000000046}) zero-PIA dispinterface.
    /// NewMailEx = DispId 64181 (0xFAB5).
    /// </summary>
    [ComImport]
    [Guid("0006302C-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    internal interface IOutlookApplicationEvents11
    {
        [DispId(64181)]
        void NewMailEx([MarshalAs(UnmanagedType.BStr)] string entryIDCollection);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    internal sealed class OutlookApplicationMailSink : IOutlookApplicationEvents11
    {
        public static readonly Guid ApplicationEvents11Guid = new Guid("0006302C-0000-0000-C000-000000000046");
        private readonly OutlookMailAlertManager _manager;

        public OutlookApplicationMailSink(OutlookMailAlertManager manager)
        {
            _manager = manager;
        }

        public void NewMailEx(string entryIDCollection)
        {
            try { _manager.OnNewMailEx(entryIDCollection); } catch { }
        }
    }

    [ComImport]
    [Guid("00000114-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface IOleWindow
    {
        [PreserveSig]
        int GetWindow(out IntPtr phwnd);

        [PreserveSig]
        int ContextSensitiveHelp([MarshalAs(UnmanagedType.Bool)] bool fEnterMode);
    }

    [ComImport]
    [Guid("56FDF344-FD6D-11d0-958A-006097C9A090")]
    internal class TaskbarListComClass
    {
    }

    /// <summary>
    /// Exact Windows SDK ShObjIdl_core.h ITaskbarList3 vtable (slots 3..20).
    /// Used exclusively for documented SetOverlayIcon calls on Outlook's own Explorer HWNDs.
    /// </summary>
    [ComImport]
    [Guid("ea1afb91-9e28-4b86-90e9-9e9f8a5eefaf")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    internal interface ITaskbarList3
    {
        // ITaskbarList
        [PreserveSig] int HrInit();
        [PreserveSig] int AddTab(IntPtr hwnd);
        [PreserveSig] int DeleteTab(IntPtr hwnd);
        [PreserveSig] int ActivateTab(IntPtr hwnd);
        [PreserveSig] int SetActiveAlt(IntPtr hwnd);

        // ITaskbarList2
        [PreserveSig] int MarkFullscreenWindow(IntPtr hwnd, [MarshalAs(UnmanagedType.Bool)] bool fFullscreen);

        // ITaskbarList3
        [PreserveSig] int SetProgressValue(IntPtr hwnd, ulong ullCompleted, ulong ullTotal);
        [PreserveSig] int SetProgressState(IntPtr hwnd, int tbpFlags);
        [PreserveSig] int RegisterTab(IntPtr hwndTab, IntPtr hwndMDI);
        [PreserveSig] int UnregisterTab(IntPtr hwndTab);
        [PreserveSig] int SetTabOrder(IntPtr hwndTab, IntPtr hwndInsertBefore);
        [PreserveSig] int SetTabActive(IntPtr hwndTab, IntPtr hwndMDI, uint dwReserved);
        [PreserveSig] int ThumbBarAddButtons(IntPtr hwnd, uint cButtons, IntPtr pButton);
        [PreserveSig] int ThumbBarUpdateButtons(IntPtr hwnd, uint cButtons, IntPtr pButton);
        [PreserveSig] int ThumbBarSetImageList(IntPtr hwnd, IntPtr himl);
        [PreserveSig] int SetOverlayIcon(IntPtr hwnd, IntPtr hIcon, [MarshalAs(UnmanagedType.LPWStr)] string pszDescription);
        [PreserveSig] int SetThumbnailTooltip(IntPtr hwnd, [MarshalAs(UnmanagedType.LPWStr)] string pszTip);
        [PreserveSig] int SetThumbnailClip(IntPtr hwnd, IntPtr prcClip);
    }

    /// <summary>
    /// Abstraction over Windows Taskbar overlay + system tray NotifyIcon so safe regression tests can
    /// verify full Clear / NewMailEx / Toggle / Shutdown lifecycles without mutating the host desktop shell.
    /// </summary>
    internal interface IMailAlertShellBridge : IDisposable
    {
        void SetTaskbarOverlay(IList<IntPtr> explorerHwnds, bool showEnvelope);
        void SetTrayIcon(bool showEnvelope, string tooltip, Action onDismiss, Action onActivateOutlook);
    }

    internal sealed class WindowsMailAlertShellBridge : IMailAlertShellBridge
    {
        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool DestroyIcon(IntPtr hIcon);

        private Icon _overlayIcon;
        private Icon _trayIconBitmap;
        private NotifyIcon _notifyIcon;
        private ContextMenuStrip _trayMenu;
        private Action _onDismiss;
        private Action _onActivateOutlook;
        private bool _disposed;

        public void SetTaskbarOverlay(IList<IntPtr> explorerHwnds, bool showEnvelope)
        {
            if (_disposed || UiPrompts.IsHeadlessAutomation || explorerHwnds == null || explorerHwnds.Count == 0)
            {
                return;
            }

            ITaskbarList3 taskbar = null;
            try
            {
                taskbar = (ITaskbarList3)new TaskbarListComClass();
                if (taskbar.HrInit() < 0) return;

                IntPtr hIcon = IntPtr.Zero;
                string desc = string.Empty;
                if (showEnvelope)
                {
                    if (_overlayIcon == null) _overlayIcon = CreateEnvelopeIcon(16);
                    hIcon = _overlayIcon.Handle;
                    desc = "New mail";
                }

                for (int i = 0; i < explorerHwnds.Count; i++)
                {
                    IntPtr hwnd = explorerHwnds[i];
                    if (hwnd == IntPtr.Zero) continue;
                    try { taskbar.SetOverlayIcon(hwnd, hIcon, desc); } catch { }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease(taskbar);
            }
        }

        public void SetTrayIcon(bool showEnvelope, string tooltip, Action onDismiss, Action onActivateOutlook)
        {
            if (_disposed || UiPrompts.IsHeadlessAutomation)
            {
                return;
            }

            _onDismiss = onDismiss;
            _onActivateOutlook = onActivateOutlook;

            if (!showEnvelope)
            {
                if (_notifyIcon != null)
                {
                    try { _notifyIcon.Visible = false; } catch { }
                }
                return;
            }

            try
            {
                EnsureNotifyIcon();
                if (_notifyIcon != null)
                {
                    string safeTip = tooltip ?? "OKO: New email arrived";
                    if (safeTip.Length > MailAlertState.MaxTrayTooltipLength)
                    {
                        safeTip = safeTip.Substring(0, MailAlertState.MaxTrayTooltipLength);
                    }
                    _notifyIcon.Text = safeTip;
                    _notifyIcon.Visible = true;
                }
            }
            catch { }
        }

        private void EnsureNotifyIcon()
        {
            if (_notifyIcon != null) return;
            if (_trayIconBitmap == null) _trayIconBitmap = CreateEnvelopeIcon(32);

            _trayMenu = new ContextMenuStrip();
            var itemClear = new ToolStripMenuItem("Clear Mail Alert");
            itemClear.Click += (s, e) => { try { _onDismiss?.Invoke(); } catch { } };
            var itemOpen = new ToolStripMenuItem("Open Outlook");
            itemOpen.Click += (s, e) => { try { _onActivateOutlook?.Invoke(); } catch { } };
            _trayMenu.Items.Add(itemClear);
            _trayMenu.Items.Add(new ToolStripSeparator());
            _trayMenu.Items.Add(itemOpen);

            _notifyIcon = new NotifyIcon
            {
                Icon = _trayIconBitmap,
                ContextMenuStrip = _trayMenu,
                Visible = false
            };
            _notifyIcon.MouseClick += (s, e) =>
            {
                if (e.Button == MouseButtons.Left)
                {
                    try { _onActivateOutlook?.Invoke(); } catch { }
                }
            };
            _notifyIcon.DoubleClick += (s, e) =>
            {
                try { _onActivateOutlook?.Invoke(); } catch { }
            };
        }

        internal static Icon CreateEnvelopeIcon(int size)
        {
            using (var bmp = new Bitmap(size, size, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                int padX = size >= 24 ? 2 : 1;
                int padY = size >= 24 ? 5 : 2;
                var rect = new Rectangle(padX, padY, size - padX * 2 - 1, size - padY * 2 - 1);

                using (var bodyBrush = new SolidBrush(Color.FromArgb(255, 251, 191, 36)))
                using (var flapBrush = new SolidBrush(Color.FromArgb(255, 254, 240, 138)))
                using (var outlinePen = new Pen(Color.FromArgb(255, 30, 58, 95), size >= 24 ? 1.8f : 1.25f))
                {
                    g.FillRectangle(bodyBrush, rect);
                    var flap = new[]
                    {
                        new Point(rect.Left, rect.Top),
                        new Point(rect.Left + rect.Width / 2, rect.Top + (rect.Height * 58) / 100),
                        new Point(rect.Right, rect.Top)
                    };
                    g.FillPolygon(flapBrush, flap);
                    g.DrawRectangle(outlinePen, rect);
                    g.DrawLines(outlinePen, flap);
                }

                IntPtr hIcon = bmp.GetHicon();
                try
                {
                    using (Icon temp = Icon.FromHandle(hIcon))
                    {
                        return (Icon)temp.Clone();
                    }
                }
                finally
                {
                    DestroyIcon(hIcon);
                }
            }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            try
            {
                if (_notifyIcon != null)
                {
                    _notifyIcon.Visible = false;
                    _notifyIcon.Dispose();
                    _notifyIcon = null;
                }
            }
            catch { }
            try { _trayMenu?.Dispose(); _trayMenu = null; } catch { }
            try { _overlayIcon?.Dispose(); _overlayIcon = null; } catch { }
            try { _trayIconBitmap?.Dispose(); _trayIconBitmap = null; } catch { }
        }
    }

    /// <summary>
    /// Manages OKO's taskbar button envelope overlay and system tray envelope icon in Classic Outlook:
    /// - Listens to documented <c>Application.NewMailEx</c> without opening or mutating any email.
    /// - Shows OKO's taskbar overlay + system tray envelope on incoming mail when enabled.
    /// - Clears both the taskbar button badge (via <c>ITaskbarList3::SetOverlayIcon</c>) and tray icon
    ///   instantly on click until the next email arrives — never altering Read/Unread flags.
    /// </summary>
    internal sealed class OutlookMailAlertManager : IDisposable
    {
        private delegate bool EnumWindowsProc(IntPtr hwnd, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll")]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentProcessId();

        private readonly OutlookController _controller;
        private readonly MailAlertState _state;
        private readonly IMailAlertShellBridge _shell;
        private readonly object _sync = new object();

        /// <summary>Optional test probe receiving (hwndCount, showTaskbarOverlay, showTrayIcon, trayTooltip).</summary>
        internal static Action<int, bool, bool, string> TestShellCallback { get; set; }

        private dynamic _app;
        private ComEventSubscription _appEventsSub;
        private OutlookApplicationMailSink _appEventsSink;
        private bool _disposed;

        public OutlookMailAlertManager(OutlookController controller, bool managedEnabled, IMailAlertShellBridge shellBridge = null)
        {
            _controller = controller;
            _state = new MailAlertState(managedEnabled);
            _shell = shellBridge ?? new WindowsMailAlertShellBridge();
        }

        public bool ManagedAlertEnabled
        {
            get { lock (_sync) return _state.ManagedAlertEnabled; }
        }

        public bool AlertActive
        {
            get { lock (_sync) return _state.AlertActive; }
        }

        public int NewMailCount
        {
            get { lock (_sync) return _state.NewMailCount; }
        }

        public string GetClearButtonSupertip()
        {
            lock (_sync) return _state.GetClearButtonSupertip();
        }

        public void Start(dynamic application)
        {
            if (application == null || _disposed) return;
            lock (_sync)
            {
                _app = application;
                if (_appEventsSub == null)
                {
                    _appEventsSink = new OutlookApplicationMailSink(this);
                    _appEventsSub = ComEventSubscription.TryAdvise((object)application, OutlookApplicationMailSink.ApplicationEvents11Guid, _appEventsSink);
                }
            }
        }

        public void SetManagedAlertEnabled(bool enabled)
        {
            bool shouldClearShell;
            lock (_sync)
            {
                if (_disposed) return;
                shouldClearShell = _state.SetManagedAlertEnabled(enabled) || !enabled;
            }
            if (shouldClearShell)
            {
                ApplyShellState(showEnvelope: false, tooltip: string.Empty);
            }
            _controller.InvalidateAllRibbons();
        }

        public void OnNewMailEx(string entryIdCollection)
        {
            bool show;
            string tooltip;
            lock (_sync)
            {
                if (_disposed) return;
                show = _state.OnNewMailArrived(entryIdCollection, TimeService.NowUtc);
                tooltip = show ? _state.GetTrayTooltip() : string.Empty;
            }
            if (show)
            {
                ApplyShellState(showEnvelope: true, tooltip: tooltip);
                _controller.InvalidateAllRibbons();
            }
        }

        public void ClearAlert()
        {
            lock (_sync)
            {
                if (_disposed) return;
                _state.ClearAlert();
            }
            // Always clear both taskbar overlay (including any native Outlook badge) and OKO tray envelope!
            ApplyShellState(showEnvelope: false, tooltip: string.Empty);
            _controller.InvalidateAllRibbons();
        }

        public void RefreshExplorerOverlays()
        {
            bool active;
            lock (_sync)
            {
                if (_disposed) return;
                active = _state.ManagedAlertEnabled && _state.AlertActive;
            }
            if (active)
            {
                var hwnds = ResolveExplorerWindows();
                _shell.SetTaskbarOverlay(hwnds, showEnvelope: true);
            }
        }

        private void ApplyShellState(bool showEnvelope, string tooltip)
        {
            var hwnds = ResolveExplorerWindows();
            _shell.SetTaskbarOverlay(hwnds, showEnvelope);
            _shell.SetTrayIcon(showEnvelope, tooltip, ClearAlert, ActivateOutlookWindow);
            TestShellCallback?.Invoke(hwnds.Count, showEnvelope, showEnvelope, tooltip);
        }

        private void ActivateOutlookWindow()
        {
            try
            {
                dynamic exp = _app?.ActiveExplorer();
                if (exp != null)
                {
                    try { exp.Activate(); } catch { }
                    ComHelper.SafeRelease((object)exp);
                }
            }
            catch { }
        }

        private List<IntPtr> ResolveExplorerWindows()
        {
            var hwnds = new List<IntPtr>();
            var seen = new HashSet<IntPtr>();

            // 1. Primary path: query IOleWindow::GetWindow on every Outlook Explorer
            dynamic explorers = null;
            try
            {
                explorers = _app?.Explorers;
                if (explorers != null)
                {
                    int count = Convert.ToInt32(explorers.Count);
                    for (int i = 1; i <= count; i++)
                    {
                        object expObj = null;
                        try
                        {
                            expObj = explorers[i];
                            if (expObj is IOleWindow oleWin && oleWin.GetWindow(out IntPtr hwnd) == 0 && hwnd != IntPtr.Zero)
                            {
                                if (seen.Add(hwnd)) hwnds.Add(hwnd);
                            }
                            else if (expObj != null)
                            {
                                // Support test fakes exposing Hwnd property cleanly
                                try
                                {
                                    dynamic d = expObj;
                                    long raw = Convert.ToInt64(d.Hwnd);
                                    IntPtr fakeHwnd = new IntPtr(raw);
                                    if (fakeHwnd != IntPtr.Zero && seen.Add(fakeHwnd)) hwnds.Add(fakeHwnd);
                                }
                                catch { }
                            }
                        }
                        finally
                        {
                            ComHelper.SafeRelease(expObj);
                        }
                    }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease((object)explorers);
            }

            // 2. Fallback inside live OUTLOOK.EXE: visible rctrl_renwnd32 top-level windows belonging to this process
            if (hwnds.Count == 0 && !UiPrompts.IsHeadlessAutomation)
            {
                try
                {
                    uint pid = GetCurrentProcessId();
                    var sb = new StringBuilder(64);
                    EnumWindows((h, lParam) =>
                    {
                        try
                        {
                            if (!IsWindowVisible(h)) return true;
                            GetWindowThreadProcessId(h, out uint winPid);
                            if (winPid != pid) return true;
                            sb.Clear();
                            int len = GetClassName(h, sb, sb.Capacity);
                            if (len > 0 && string.Equals(sb.ToString(), "rctrl_renwnd32", StringComparison.OrdinalIgnoreCase))
                            {
                                if (seen.Add(h)) hwnds.Add(h);
                            }
                        }
                        catch { }
                        return true;
                    }, IntPtr.Zero);
                }
                catch { }
            }

            return hwnds;
        }

        public void Dispose()
        {
            lock (_sync)
            {
                if (_disposed) return;
                _disposed = true;
                _state.ClearAlert();
            }

            try
            {
                var hwnds = ResolveExplorerWindows();
                _shell.SetTaskbarOverlay(hwnds, showEnvelope: false);
            }
            catch { }

            try { _shell.Dispose(); } catch { }
            try { _appEventsSub?.Dispose(); } catch { }
            _appEventsSub = null;
            _appEventsSink = null;
            _app = null;
        }
    }
}
