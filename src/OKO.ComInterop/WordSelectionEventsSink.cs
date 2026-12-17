using System;
using System.Runtime.InteropServices;

namespace OKO.ComInterop
{
    /// <summary>
    /// Zero-PIA COM dispinterface matching Word's documented ApplicationEvents4 IID
    /// {00020A01-0000-0000-C000-000000000046} (shared by Word and Classic Outlook's WordEditor).
    /// Declares only WindowSelectionChange (DispId 12) for transient one-shot painter capture.
    /// </summary>
    [ComVisible(true)]
    [ComImport]
    [Guid("00020A01-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IWordApplicationEvents4
    {
        [DispId(12)]
        void WindowSelectionChange([MarshalAs(UnmanagedType.IDispatch)] object sel);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class WordSelectionEventsSink : IWordApplicationEvents4
    {
        public static readonly Guid ApplicationEvents4Guid = new Guid("00020A01-0000-0000-C000-000000000046");

        private readonly Action<object> _onSelectionChanged;

        public WordSelectionEventsSink(Action<object> onSelectionChanged)
        {
            _onSelectionChanged = onSelectionChanged ?? throw new ArgumentNullException(nameof(onSelectionChanged));
        }

        public void WindowSelectionChange(object sel)
        {
            try { _onSelectionChanged(sel); } catch { }
        }
    }
}
