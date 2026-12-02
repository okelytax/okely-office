using System;
using System.Collections.Generic;
using OkelyOffice.ComInterop;

namespace OkelyOffice.Excel
{
    /// <summary>
    /// Manages the reversible "Full right-click menus" toggle in Excel.
    /// Right-click reference copy commands themselves are declared cleanly via RibbonX &lt;contextMenus&gt;
    /// so they never pollute Excel's persistent CommandBar state.
    /// Compact mode tracks ONLY the exact built-in controls it hides and restores them faithfully on revert.
    /// </summary>
    internal sealed class ExcelContextMenuManager
    {
        private static readonly string[] TargetBars =
        {
            "Cell",
            "Row",
            "Column",
            "List Range Popup",
            "PivotTable Context Menu"
        };

        private static readonly HashSet<int> CompactKeepBuiltInIds = new HashSet<int>
        {
            21,   // Cut
            19,   // Copy
            22,   // Paste
            755,  // Paste Special
            3181, // Insert
            292,  // Delete
            3125, // Clear Contents
            855,  // Format Cells
            1589, // Filter
            210,  // Sort
            1592  // Hyperlink / Link
        };

        private readonly ExcelController _ctrl;
        private readonly List<dynamic> _hiddenByCompactMode = new List<dynamic>();

        public ExcelContextMenuManager(ExcelController ctrl)
        {
            _ctrl = ctrl;
        }

        public void InstallCustomMenuItems()
        {
            // Custom right-click buttons are declared natively in ExcelRibbon.xml <contextMenus>.
        }

        public void ApplyCompactMenuMode(bool compact)
        {
            if (!compact)
            {
                // Restore ONLY controls hidden by Okely Office; never reset user or third-party changes!
                foreach (dynamic ctl in _hiddenByCompactMode)
                {
                    try { ctl.Visible = true; } catch { }
                    ComHelper.SafeRelease(ctl);
                }
                _hiddenByCompactMode.Clear();
                return;
            }

            if (_hiddenByCompactMode.Count > 0) return;

            foreach (string barName in TargetBars)
            {
                try
                {
                    dynamic bar = _ctrl.App.CommandBars[barName];
                    if (bar == null) continue;
                    foreach (dynamic ctl in bar.Controls)
                    {
                        try
                        {
                            bool isBuiltIn = Convert.ToBoolean(ctl.BuiltIn);
                            if (!isBuiltIn) continue; // Never hide personal or third-party add-in controls
                            int id = Convert.ToInt32(ctl.ID);
                            string caption = Convert.ToString(ctl.Caption) ?? string.Empty;
                            if (CompactKeepBuiltInIds.Contains(id) ||
                                caption.IndexOf("Search", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                caption.IndexOf("Link", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                caption.IndexOf("Copy sheet", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                caption.IndexOf("Copy formula", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                continue;
                            }
                            if (Convert.ToBoolean(ctl.Visible))
                            {
                                ctl.Visible = false;
                                _hiddenByCompactMode.Add(ctl);
                            }
                        }
                        catch { }
                    }
                }
                catch { }
            }
        }

        public void RestoreAllAndRemoveCustomItems()
        {
            ApplyCompactMenuMode(false);
        }
    }
}
