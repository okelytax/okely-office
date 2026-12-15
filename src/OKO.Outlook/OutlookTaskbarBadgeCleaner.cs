using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using OKO.ComInterop;
using OKO.ComInterop.Dialogs;

namespace OKO.Outlook
{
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
    /// Used exclusively for on-demand SetOverlayIcon(hwnd, IntPtr.Zero, "") calls on Outlook windows.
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
    /// Stateless, on-demand helper that clears a stuck unread-mail overlay badge from Classic Outlook's
    /// taskbar button(s) using the documented Windows <c>ITaskbarList3::SetOverlayIcon</c> API.
    /// Holds zero persistent COM sinks, zero tray icons, zero background hooks, and never touches mailbox items
    /// or Outlook settings. Outlook restores its native taskbar badge normally when the next email arrives.
    /// </summary>
    internal static class OutlookTaskbarBadgeCleaner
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

        /// <summary>Optional test probe receiving the resolved HWND list without mutating the desktop shell.</summary>
        internal static Action<IList<IntPtr>> TestClearCallback { get; set; }

        public static int Clear(dynamic application, object invokingContext)
        {
            List<IntPtr> hwnds = ResolveOutlookWindows(application, invokingContext);
            Action<IList<IntPtr>> testProbe = TestClearCallback;
            if (testProbe != null)
            {
                testProbe(hwnds);
                return hwnds.Count;
            }

            if (UiPrompts.IsHeadlessAutomation || hwnds.Count == 0)
            {
                return 0;
            }

            int cleared = 0;
            ITaskbarList3 taskbar = null;
            try
            {
                taskbar = (ITaskbarList3)new TaskbarListComClass();
                if (taskbar.HrInit() < 0)
                {
                    return 0;
                }

                for (int i = 0; i < hwnds.Count; i++)
                {
                    IntPtr hwnd = hwnds[i];
                    if (hwnd == IntPtr.Zero) continue;
                    try
                    {
                        if (taskbar.SetOverlayIcon(hwnd, IntPtr.Zero, string.Empty) >= 0)
                        {
                            cleared++;
                        }
                    }
                    catch { }
                }
            }
            catch { }
            finally
            {
                ComHelper.SafeRelease(taskbar);
            }
            return cleared;
        }

        private static List<IntPtr> ResolveOutlookWindows(dynamic application, object invokingContext)
        {
            var hwnds = new List<IntPtr>();
            var seen = new HashSet<IntPtr>();

            // 1. Invoking Explorer window via IOleWindow (never ReleaseComObject on caller-owned Ribbon Context)
            TryAddWindowHandle(invokingContext, seen, hwnds);

            // 2. Live OUTLOOK.EXE: enumerate visible top-level rctrl_renwnd32 windows in this process.
            //    Avoids COM Explorers collection enumeration and shared-RCW refcount churn altogether.
            if (!UiPrompts.IsHeadlessAutomation && TestClearCallback == null)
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
                return hwnds;
            }

            // 3. Headless / deterministic test fakes: collect HWNDs from application.Explorers without touching Session/Selection
            dynamic explorers = null;
            try
            {
                explorers = application?.Explorers;
                if (explorers != null)
                {
                    int count = Convert.ToInt32(explorers.Count);
                    for (int i = 1; i <= count; i++)
                    {
                        try { TryAddWindowHandle(explorers[i], seen, hwnds); } catch { }
                    }
                }
            }
            catch { }
            return hwnds;
        }

        private static void TryAddWindowHandle(object windowObj, HashSet<IntPtr> seen, List<IntPtr> hwnds)
        {
            if (windowObj == null) return;
            try
            {
                if (windowObj is IOleWindow oleWin && oleWin.GetWindow(out IntPtr hwnd) == 0 && hwnd != IntPtr.Zero)
                {
                    if (seen.Add(hwnd)) hwnds.Add(hwnd);
                    return;
                }
            }
            catch { }

            // Deterministic fake support for headless adapter tests
            if (UiPrompts.IsHeadlessAutomation || TestClearCallback != null)
            {
                try
                {
                    dynamic d = windowObj;
                    long raw = Convert.ToInt64(d.Hwnd);
                    IntPtr fakeHwnd = new IntPtr(raw);
                    if (fakeHwnd != IntPtr.Zero && seen.Add(fakeHwnd))
                    {
                        hwnds.Add(fakeHwnd);
                    }
                }
                catch { }
            }
        }
    }
}
