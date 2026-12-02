using System;
using System.Threading;
using System.Windows.Forms;

namespace OkelyOffice.ComInterop
{
    /// <summary>
    /// Unicode clipboard helper with retry for transient Windows clipboard locks.
    /// Reports errors cleanly without silently wiping prior clipboard content.
    /// </summary>
    public static class ClipboardHelper
    {
        public static bool TrySetUnicodeText(string text, out string error)
        {
            error = null;
            if (text == null)
            {
                error = "Nothing to copy to the clipboard.";
                return false;
            }

            string capturedError = null;
            bool ok = false;

            void DoCopy()
            {
                for (int attempt = 0; attempt < 5; attempt++)
                {
                    try
                    {
                        Clipboard.SetText(text, TextDataFormat.UnicodeText);
                        ok = true;
                        return;
                    }
                    catch (Exception ex)
                    {
                        capturedError = ex.Message;
                        Thread.Sleep(40);
                    }
                }
            }

            if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
            {
                DoCopy();
            }
            else
            {
                var thread = new Thread(DoCopy);
                thread.SetApartmentState(ApartmentState.STA);
                thread.Start();
                thread.Join(3000);
            }

            if (!ok)
            {
                error = "Unable to access the Windows clipboard" +
                        (string.IsNullOrEmpty(capturedError) ? "." : ": " + capturedError);
            }
            return ok;
        }

        public static bool HasAnyPasteableContent(out bool hasRichOrHtml, out bool hasPlainText)
        {
            hasRichOrHtml = false;
            hasPlainText = false;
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
