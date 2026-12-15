using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using OKO.ComInterop;

namespace OKO.Outlook
{
    [ComImport]
    [Guid("00063078-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    internal interface IOutlookExplorersEvents
    {
        [DispId(61441)]
        void NewExplorer([MarshalAs(UnmanagedType.IDispatch)] object explorer);
    }

    /// <summary>
    /// DispIds verified directly against Microsoft Outlook ExplorerEvents_10 ({0006300F-0000-0000-C000-000000000046}):
    /// FolderSwitch=61442 (0xF002), SelectionChange=61447 (0xF007), Close=61448 (0xF008),
    /// InlineResponse=64658 (0xFC92), InlineResponseClose=64662 (0xFC96).
    /// </summary>
    [ComImport]
    [Guid("0006300F-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    internal interface IOutlookExplorerEvents10
    {
        [DispId(61442)]
        void FolderSwitch();

        [DispId(61447)]
        void SelectionChange();

        [DispId(61448)]
        void Close();

        [DispId(64658)]
        void InlineResponse([MarshalAs(UnmanagedType.IDispatch)] object item);

        [DispId(64662)]
        void InlineResponseClose();
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    internal sealed class OutlookExplorersSink : IOutlookExplorersEvents
    {
        public static readonly Guid ExplorersEventsGuid = new Guid("00063078-0000-0000-C000-000000000046");
        private readonly OutlookExplorerEventManager _manager;

        public OutlookExplorersSink(OutlookExplorerEventManager manager)
        {
            _manager = manager;
        }

        public void NewExplorer(object explorer)
        {
            try { _manager.HookExplorer(explorer); } catch { }
        }
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    internal sealed class OutlookExplorerSink : IOutlookExplorerEvents10
    {
        public static readonly Guid ExplorerEvents10Guid = new Guid("0006300F-0000-0000-C000-000000000046");
        private readonly OutlookExplorerEventManager _manager;
        private readonly OutlookController _controller;
        private ComEventSubscription _subscription;

        public OutlookExplorerSink(OutlookExplorerEventManager manager, OutlookController controller)
        {
            _manager = manager;
            _controller = controller;
        }

        public void Attach(ComEventSubscription subscription) => _subscription = subscription;

        public void FolderSwitch()
        {
            try { _controller.InvalidateAllRibbons(); } catch { }
        }

        public void SelectionChange()
        {
            // No Outlook Ribbon callback depends on Explorer.Selection; avoid cross-window invalidation churn on arrow-key navigation.
        }

        public void InlineResponse(object item)
        {
            try { _controller.InvalidateAllRibbons(); } catch { }
        }

        public void InlineResponseClose()
        {
            try { _controller.InvalidateAllRibbons(); } catch { }
        }

        public void Close()
        {
            try
            {
                _subscription?.Dispose();
                _subscription = null;
                _manager.OnExplorerClosed(this);
            }
            catch { }
        }

        public void Detach()
        {
            try
            {
                _subscription?.Dispose();
                _subscription = null;
            }
            catch { }
        }
    }

    internal sealed class OutlookExplorerEventManager : IDisposable
    {
        private readonly OutlookController _controller;
        private ComEventSubscription _explorersSub;
        private OutlookExplorersSink _explorersSink;
        private object _explorersObj;
        private readonly List<OutlookExplorerSink> _explorerSinks = new List<OutlookExplorerSink>();

        public OutlookExplorerEventManager(OutlookController controller)
        {
            _controller = controller;
        }

        public void Start(dynamic application)
        {
            if (application == null || _explorersSub != null) return;
            try
            {
                dynamic explorers = application.Explorers;
                if (explorers == null) return;
                _explorersObj = explorers;
                _explorersSink = new OutlookExplorersSink(this);
                _explorersSub = ComEventSubscription.TryAdvise(_explorersObj, OutlookExplorersSink.ExplorersEventsGuid, _explorersSink);

                int count = Convert.ToInt32(explorers.Count);
                for (int i = 1; i <= count; i++)
                {
                    try { HookExplorer(explorers[i]); } catch { }
                }
            }
            catch { }
        }

        public void HookExplorer(object explorer)
        {
            if (explorer == null) return;
            var sink = new OutlookExplorerSink(this, _controller);
            var sub = ComEventSubscription.TryAdvise(explorer, OutlookExplorerSink.ExplorerEvents10Guid, sink);
            if (sub != null)
            {
                sink.Attach(sub);
                _explorerSinks.Add(sink);
            }
        }

        public void OnExplorerClosed(OutlookExplorerSink sink)
        {
            _explorerSinks.Remove(sink);
        }

        public void Dispose()
        {
            foreach (var sink in _explorerSinks.ToArray())
            {
                sink.Detach();
            }
            _explorerSinks.Clear();
            _explorersSub?.Dispose();
            _explorersSub = null;
            _explorersSink = null;
            ComHelper.SafeRelease(_explorersObj);
            _explorersObj = null;
        }
    }
}
