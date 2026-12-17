using System;
using System.Runtime.InteropServices;

namespace OKO.PowerPoint
{
    /// <summary>
    /// Zero-PIA COM dispinterface matching PowerPoint's documented EApplication IID
    /// {914934C2-5A91-11CF-8700-00AA0060263B}.
    /// Declares only WindowSelectionChange (DispId 2001) for transient one-shot cell painter capture.
    /// </summary>
    [ComVisible(true)]
    [ComImport]
    [Guid("914934C2-5A91-11CF-8700-00AA0060263B")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IPowerPointEApplication
    {
        [DispId(2001)]
        void WindowSelectionChange([MarshalAs(UnmanagedType.IDispatch)] object sel);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class PowerPointAppEventsSink : IPowerPointEApplication
    {
        public static readonly Guid EApplicationGuid = new Guid("914934C2-5A91-11CF-8700-00AA0060263B");

        private readonly Action<object> _onSelectionChanged;

        public PowerPointAppEventsSink(Action<object> onSelectionChanged)
        {
            _onSelectionChanged = onSelectionChanged ?? throw new ArgumentNullException(nameof(onSelectionChanged));
        }

        public void WindowSelectionChange(object sel)
        {
            try { _onSelectionChanged(sel); } catch { }
        }
    }
}
