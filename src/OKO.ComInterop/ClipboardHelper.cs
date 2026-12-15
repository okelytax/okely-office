using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Windows.Forms;

namespace OKO.ComInterop
{
    /// <summary>
    /// Win32 Unicode clipboard helper backed by a message-only NativeWindow and retry loop.
    /// Avoids Outlook/Office OLE thread flush hangs during Ribbon callbacks and never wipes
    /// prior clipboard content if OpenClipboard cannot be acquired.
    /// </summary>
    public static class ClipboardHelper
    {
        private const uint CfUnicodeText = 13;
        private const uint GmemMoveable = 0x0002;
        private const int ClipboardAttempts = 15;
        private const int ClipboardRetryDelayMs = 50;

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool OpenClipboard(IntPtr hWndNewOwner);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool EmptyClipboard();

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetClipboardData(uint uFormat, IntPtr hMem);

        [DllImport("user32.dll")]
        private static extern bool CloseClipboard();

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalAlloc(uint uFlags, UIntPtr dwBytes);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalLock(IntPtr hMem);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern bool GlobalUnlock(IntPtr hMem);

        [DllImport("kernel32.dll", SetLastError = true)]
        private static extern IntPtr GlobalFree(IntPtr hMem);

        private sealed class MessageOnlyOwnerWindow : NativeWindow, IDisposable
        {
            public MessageOnlyOwnerWindow()
            {
                // HWND_MESSAGE (-3) creates a real message-only clipboard owner without showing any UI.
                CreateHandle(new CreateParams { Parent = new IntPtr(-3) });
            }

            public void Dispose()
            {
                DestroyHandle();
            }
        }

        public static bool TrySetUnicodeText(string text, out string error)
        {
            error = null;
            if (text == null)
            {
                error = "Nothing to copy to the clipboard.";
                return false;
            }

            byte[] utf16Bytes = Encoding.Unicode.GetBytes(text + "\0");
            IntPtr hGlobal = GlobalAlloc(GmemMoveable, (UIntPtr)utf16Bytes.Length);
            if (hGlobal == IntPtr.Zero)
            {
                error = "Unable to allocate clipboard memory: " + new Win32Exception(Marshal.GetLastWin32Error()).Message;
                return false;
            }

            try
            {
                IntPtr locked = GlobalLock(hGlobal);
                if (locked == IntPtr.Zero)
                {
                    error = "Unable to lock clipboard memory: " + new Win32Exception(Marshal.GetLastWin32Error()).Message;
                    return false;
                }
                try
                {
                    Marshal.Copy(utf16Bytes, 0, locked, utf16Bytes.Length);
                }
                finally
                {
                    GlobalUnlock(hGlobal);
                }

                using (var owner = new MessageOnlyOwnerWindow())
                {
                    bool opened = false;
                    for (int attempt = 0; attempt < ClipboardAttempts; attempt++)
                    {
                        if (OpenClipboard(owner.Handle))
                        {
                            opened = true;
                            break;
                        }
                        if (attempt < ClipboardAttempts - 1)
                        {
                            Thread.Sleep(ClipboardRetryDelayMs);
                        }
                    }

                    if (!opened)
                    {
                        error = "Windows could not open the clipboard. Wait a moment and try again.";
                        return false;
                    }

                    try
                    {
                        if (!EmptyClipboard())
                        {
                            error = "Windows could not empty the clipboard: " + new Win32Exception(Marshal.GetLastWin32Error()).Message;
                            return false;
                        }
                        if (SetClipboardData(CfUnicodeText, hGlobal) == IntPtr.Zero)
                        {
                            error = "Windows could not publish Unicode text to the clipboard: " + new Win32Exception(Marshal.GetLastWin32Error()).Message;
                            return false;
                        }
                        // Ownership transferred to Windows once SetClipboardData succeeds.
                        hGlobal = IntPtr.Zero;
                        return true;
                    }
                    finally
                    {
                        CloseClipboard();
                    }
                }
            }
            catch (Exception ex)
            {
                error = "Unable to access the Windows clipboard: " + ex.Message;
                return false;
            }
            finally
            {
                if (hGlobal != IntPtr.Zero)
                {
                    GlobalFree(hGlobal);
                }
            }
        }

        /// <summary>
        /// Optional deterministic hook for automated safe regression tests so they never read or mutate the host clipboard.
        /// Returns Tuple(hasRichOrHtml, hasPlainText).
        /// </summary>
        public static Func<Tuple<bool, bool>> AutomationPasteProbe { get; set; }

        public static bool HasAnyPasteableContent(out bool hasRichOrHtml, out bool hasPlainText)
        {
            hasRichOrHtml = false;
            hasPlainText = false;
            Func<Tuple<bool, bool>> probe = AutomationPasteProbe;
            if (probe != null)
            {
                Tuple<bool, bool> result = probe();
                if (result == null) return false;
                hasRichOrHtml = result.Item1;
                hasPlainText = result.Item2;
                return hasRichOrHtml || hasPlainText;
            }
            try
            {
                hasRichOrHtml = Clipboard.ContainsData(DataFormats.Html) || Clipboard.ContainsData(DataFormats.Rtf);
                hasPlainText = Clipboard.ContainsText(TextDataFormat.UnicodeText) || Clipboard.ContainsText(TextDataFormat.Text);
                return hasRichOrHtml || hasPlainText;
            }
            catch
            {
                return false;
            }
        }
    }
}
