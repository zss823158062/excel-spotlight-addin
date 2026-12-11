using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Core;
using stdole;
using Excel = Microsoft.Office.Interop.Excel;

namespace XdExcelSpotlight
{
    [ComImport]
    [Guid("B65AD801-ABAF-11D0-BB8B-00A0C90F2744")]
    [InterfaceType(ComInterfaceType.InterfaceIsDual)]
    public interface IDTExtensibility2
    {
        void OnConnection(
            [MarshalAs(UnmanagedType.IDispatch)] object application,
            int connectMode,
            [MarshalAs(UnmanagedType.IDispatch)] object addInInst,
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnDisconnection(
            int removeMode,
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnAddInsUpdate(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnStartupComplete(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);

        void OnBeginShutdown(
            [MarshalAs(UnmanagedType.SafeArray, SafeArraySubType = VarEnum.VT_VARIANT)] ref Array custom);
    }

    internal sealed class Win32WindowWrapper : IWin32Window
    {
        public IntPtr Handle { get; private set; }
        public Win32WindowWrapper(IntPtr handle) { Handle = handle; }
    }

    [ComVisible(true)]
    [Guid("9A4F6B21-7D38-4E12-B5C9-3F81A2E4C601")]
    [ProgId("XdExcelSpotlight.Connect")]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Connect : IDTExtensibility2, IRibbonExtensibility
    {
        private Excel.Application _app;
        private IRibbonUI _ribbon;
        private SpotlightConfig _config;
        private OverlayWindow _overlay;
        private Timer _pollTimer;

        private string _lastRenderKey = string.Empty;
        private int _configVersion = 1;
        private bool _inRefresh;
        private bool _eventsHooked;

        // =====================================================================
        // IDTExtensibility2 Lifecycle
        // =====================================================================

        public void OnConnection(object application, int connectMode, object addInInst, ref Array custom)
        {
            try
            {
                _app = application as Excel.Application;
                _config = SpotlightConfig.Load();
                _overlay = new OverlayWindow();

                _pollTimer = new Timer();
                _pollTimer.Interval = 120;
                _pollTimer.Tick += OnPollTimerTick;

                HookExcelEvents();
                UpdateTimerState();
                Log("OnConnection OK (mode=" + _config.Mode + ")");
            }
            catch (Exception ex)
            {
                Log("OnConnection ERROR: " + ex);
            }
        }

        public void OnStartupComplete(ref Array custom)
        {
            try
            {
                UpdateTimerState();
                RefreshOverlay(force: true);
            }
            catch (Exception ex)
            {
                Log("OnStartupComplete ERROR: " + ex);
            }
        }

        public void OnAddInsUpdate(ref Array custom) { }

        public void OnBeginShutdown(ref Array custom)
        {
            Cleanup();
        }

        public void OnDisconnection(int removeMode, ref Array custom)
        {
            Cleanup();
        }

        private void Cleanup()
        {
            try
            {
                if (_pollTimer != null)
                {
                    _pollTimer.Stop();
                    _pollTimer.Tick -= OnPollTimerTick;
                    _pollTimer.Dispose();
                    _pollTimer = null;
                }
                UnhookExcelEvents();
                if (_overlay != null)
                {
                    _overlay.HideOverlay();
                    _overlay.Dispose();
                    _overlay = null;
                }
                _app = null;
                _ribbon = null;
                Log("Cleanup complete");
            }
            catch (Exception ex)
            {
                Log("Cleanup ERROR: " + ex);
            }
        }

        private void HookExcelEvents()
        {
            if (_app == null || _eventsHooked) return;
            _app.SheetSelectionChange += App_SheetSelectionChange;
            _app.SheetActivate += App_SheetActivate;
            _app.WindowActivate += App_WindowActivate;
            _app.WindowDeactivate += App_WindowDeactivate;
            _app.WindowResize += App_WindowResize;
            _app.WorkbookBeforeClose += App_WorkbookBeforeClose;
            _eventsHooked = true;
        }

        private void UnhookExcelEvents()
        {
            if (_app == null || !_eventsHooked) return;
            try
            {
                _app.SheetSelectionChange -= App_SheetSelectionChange;
                _app.SheetActivate -= App_SheetActivate;
                _app.WindowActivate -= App_WindowActivate;
                _app.WindowDeactivate -= App_WindowDeactivate;
                _app.WindowResize -= App_WindowResize;
                _app.WorkbookBeforeClose -= App_WorkbookBeforeClose;
            }
            catch { }
            _eventsHooked = false;
        }

        // =====================================================================
        // Excel Events
        // =====================================================================

        private void App_SheetSelectionChange(object sh, Excel.Range target)
        {
            RefreshOverlay(force: false);
        }

        private void App_SheetActivate(object sh)
        {
            RefreshOverlay(force: true);
        }

        private void App_WindowActivate(Excel.Workbook wb, Excel.Window wn)
        {
            RefreshOverlay(force: true);
        }

        private void App_WindowDeactivate(Excel.Workbook wb, Excel.Window wn)
        {
            try
            {
                if (_app == null || _app.Workbooks.Count == 0)
                {
                    HideAndResetCache();
                }
            }
            catch
            {
                HideAndResetCache();
            }
        }

        private void App_WindowResize(Excel.Workbook wb, Excel.Window wn)
        {
            RefreshOverlay(force: true);
        }

        private void App_WorkbookBeforeClose(Excel.Workbook wb, ref bool cancel)
        {
            try
            {
                if (!cancel && _app != null && _app.Workbooks.Count <= 1)
                {
                    HideAndResetCache();
                }
            }
            catch { }
        }

        private void OnPollTimerTick(object sender, EventArgs e)
        {
            RefreshOverlay(force: false);
        }

        // =====================================================================
        // IRibbonExtensibility & Ribbon Callbacks
        // =====================================================================

        public string GetCustomUI(string ribbonID)
        {
            return RibbonXml.CustomUI;
        }

        public void OnRibbonLoad(IRibbonUI ribbonUI)
        {
            _ribbon = ribbonUI;
        }

        public IPictureDisp GetButtonImage(IRibbonControl control)
        {
            try
            {
                return IconFactory.CreateImage(control != null ? control.Id : string.Empty, _config);
            }
            catch (Exception ex)
            {
                Log("GetButtonImage ERROR: " + ex);
                return null;
            }
        }

        public bool GetModePressed(IRibbonControl control)
        {
            if (_config == null || control == null) return false;
            if (control.Id == "btnAlways") return _config.Mode == SpotlightMode.Always;
            if (control.Id == "btnOnSearch") return _config.Mode == SpotlightMode.OnSearch;
            return false;
        }

        public void OnModeToggle(IRibbonControl control, bool pressed)
        {
            try
            {
                if (_config == null || control == null) return;

                if (control.Id == "btnAlways")
                    _config.Mode = pressed ? SpotlightMode.Always : SpotlightMode.Off;
                else if (control.Id == "btnOnSearch")
                    _config.Mode = pressed ? SpotlightMode.OnSearch : SpotlightMode.Off;

                _config.Save();
                _configVersion++;
                UpdateTimerState();
                InvalidateRibbon();

                if (_config.Mode == SpotlightMode.Off)
                    HideAndResetCache();
                else
                    RefreshOverlay(force: true);
            }
            catch (Exception ex)
            {
                Log("OnModeToggle ERROR: " + ex);
            }
        }

        public string GetPresetColorLabel(IRibbonControl control)
        {
            if (control == null) return string.Empty;
            foreach (PresetColor preset in SpotlightConfig.Presets)
            {
                if (preset.Id == control.Id)
                {
                    bool selected = _config != null && _config.ColorKey == preset.Id;
                    return (selected ? "✓ " : "    ") + preset.Label;
                }
            }
            return control.Id;
        }

        public void OnPresetColorClick(IRibbonControl control)
        {
            try
            {
                if (_config == null || control == null) return;
                foreach (PresetColor preset in SpotlightConfig.Presets)
                {
                    if (preset.Id == control.Id)
                    {
                        _config.BaseColor = preset.Color;
                        _config.ColorKey = preset.Id;
                        if (_config.Mode == SpotlightMode.Off)
                            _config.Mode = SpotlightMode.Always;

                        _config.Save();
                        _configVersion++;
                        UpdateTimerState();
                        InvalidateRibbon();
                        RefreshOverlay(force: true);
                        break;
                    }
                }
            }
            catch (Exception ex)
            {
                Log("OnPresetColorClick ERROR: " + ex);
            }
        }

        public string GetCustomColorLabel(IRibbonControl control)
        {
            if (_config != null && _config.ColorKey == "custom")
            {
                string hex = string.Format("#{0:X2}{1:X2}{2:X2}", _config.BaseColor.R, _config.BaseColor.G, _config.BaseColor.B);
                return "✓ 更多自定义颜色 (" + hex + ")...";
            }
            return "    更多自定义颜色...";
        }

        public void OnCustomColorClick(IRibbonControl control)
        {
            try
            {
                if (_config == null) return;
                IntPtr ownerHwnd = GetActiveXlMainHwnd();

                using (var dlg = new ColorDialog())
                {
                    dlg.AllowFullOpen = true;
                    dlg.FullOpen = true;
                    dlg.AnyColor = true;
                    dlg.Color = _config.BaseColor;

                    DialogResult res = ownerHwnd != IntPtr.Zero
                        ? dlg.ShowDialog(new Win32WindowWrapper(ownerHwnd))
                        : dlg.ShowDialog();

                    if (res == DialogResult.OK)
                    {
                        _config.BaseColor = dlg.Color;
                        _config.ColorKey = "custom";
                        if (_config.Mode == SpotlightMode.Off)
                            _config.Mode = SpotlightMode.Always;

                        _config.Save();
                        _configVersion++;
                        UpdateTimerState();
                        InvalidateRibbon();
                        RefreshOverlay(force: true);
                    }
                }
            }
            catch (Exception ex)
            {
                Log("OnCustomColorClick ERROR: " + ex);
            }
        }

        public bool GetAlphaChecked(IRibbonControl control)
        {
            if (_config == null || control == null) return false;
            return control.Id == ("alpha" + _config.AlphaPercent);
        }

        public void OnAlphaClick(IRibbonControl control, bool pressed)
        {
            try
            {
                if (_config == null || control == null) return;
                if (control.Id == "alpha14") _config.AlphaPercent = 14;
                else if (control.Id == "alpha22") _config.AlphaPercent = 22;
                else if (control.Id == "alpha34") _config.AlphaPercent = 34;
                else if (control.Id == "alpha46") _config.AlphaPercent = 46;

                _config.Save();
                _configVersion++;
                InvalidateRibbon();
                RefreshOverlay(force: true);
            }
            catch (Exception ex)
            {
                Log("OnAlphaClick ERROR: " + ex);
            }
        }

        public bool GetAxisChecked(IRibbonControl control)
        {
            if (_config == null || control == null) return false;
            if (control.Id == "axisBoth") return _config.Axis == HighlightAxis.Both;
            if (control.Id == "axisRow") return _config.Axis == HighlightAxis.RowOnly;
            if (control.Id == "axisCol") return _config.Axis == HighlightAxis.ColOnly;
            return false;
        }

        public void OnAxisClick(IRibbonControl control, bool pressed)
        {
            try
            {
                if (_config == null || control == null) return;
                if (control.Id == "axisBoth") _config.Axis = HighlightAxis.Both;
                else if (control.Id == "axisRow") _config.Axis = HighlightAxis.RowOnly;
                else if (control.Id == "axisCol") _config.Axis = HighlightAxis.ColOnly;

                _config.Save();
                _configVersion++;
                InvalidateRibbon();
                RefreshOverlay(force: true);
            }
            catch (Exception ex)
            {
                Log("OnAxisClick ERROR: " + ex);
            }
        }

        public bool GetBorderPressed(IRibbonControl control)
        {
            return _config != null && _config.ShowActiveBorder;
        }

        public void OnBorderToggle(IRibbonControl control, bool pressed)
        {
            try
            {
                if (_config == null) return;
                _config.ShowActiveBorder = pressed;
                _config.Save();
                _configVersion++;
                InvalidateRibbon();
                RefreshOverlay(force: true);
            }
            catch (Exception ex)
            {
                Log("OnBorderToggle ERROR: " + ex);
            }
        }

        private void InvalidateRibbon()
        {
            try
            {
                if (_ribbon != null) _ribbon.Invalidate();
            }
            catch { }
        }

        private void UpdateTimerState()
        {
            if (_pollTimer == null || _config == null) return;
            if (_config.Mode == SpotlightMode.Off)
            {
                if (_pollTimer.Enabled) _pollTimer.Stop();
            }
            else
            {
                if (!_pollTimer.Enabled) _pollTimer.Start();
            }
        }

        private void HideAndResetCache()
        {
            _lastRenderKey = string.Empty;
            if (_overlay != null) _overlay.HideOverlay();
        }

        private IntPtr GetActiveXlMainHwnd()
        {
            try
            {
                if (_app != null)
                {
                    return GetWindowMainHwnd(_app.ActiveWindow);
                }
            }
            catch { }
            return IntPtr.Zero;
        }

        /// <summary>
        /// Compatible with Excel 2013+ (SDI: Window.Hwnd) and Excel 2010 (MDI: Application.Hwnd fallback).
        /// </summary>
        private IntPtr GetWindowMainHwnd(Excel.Window win)
        {
            if (win != null)
            {
                try
                {
                    int h = win.Hwnd;
                    if (h != 0) return new IntPtr(h);
                }
                catch
                {
                    // Excel 2010 does not expose Window.Hwnd; fall back to Application.Hwnd
                }
            }
            try
            {
                if (_app != null && _app.Hwnd != 0)
                    return new IntPtr(_app.Hwnd);
            }
            catch { }
            return IntPtr.Zero;
        }

        // =====================================================================
        // Core Overlay Geometry & Rendering
        // =====================================================================

        private void RefreshOverlay(bool force)
        {
            if (_inRefresh || _app == null || _overlay == null || _config == null)
                return;

            if (_config.Mode == SpotlightMode.Off)
            {
                HideAndResetCache();
                return;
            }

            // In "OnSearch" mode, check Find/Replace dialog purely via Win32 first (0 COM overhead)
            if (_config.Mode == SpotlightMode.OnSearch && !NativeMethods.IsFindDialogOpen())
            {
                HideAndResetCache();
                return;
            }

            _inRefresh = true;
            try
            {
                Excel.Window win = _app.ActiveWindow;
                if (win == null || !win.Visible || win.WindowState == Excel.XlWindowState.xlMinimized)
                {
                    HideAndResetCache();
                    return;
                }

                IntPtr xlMainHwnd = GetWindowMainHwnd(win);
                if (xlMainHwnd == IntPtr.Zero || !NativeMethods.IsWindowVisible(xlMainHwnd) || NativeMethods.IsIconic(xlMainHwnd))
                {
                    HideAndResetCache();
                    return;
                }

                string winCaption = string.Empty;
                try { winCaption = Convert.ToString(win.Caption); } catch { }

                IntPtr gridHwnd = NativeMethods.FindExcelGridWindow(xlMainHwnd, winCaption);
                NativeMethods.RECT gridNativeRect;
                if (gridHwnd == IntPtr.Zero || NativeMethods.IsIconic(gridHwnd) ||
                    !NativeMethods.TryGetGridScreenRect(xlMainHwnd, gridHwnd, out gridNativeRect))
                {
                    HideAndResetCache();
                    return;
                }

                var gridBounds = new Rectangle(
                    gridNativeRect.Left,
                    gridNativeRect.Top,
                    gridNativeRect.Width,
                    gridNativeRect.Height);

                Excel.Worksheet sheet = _app.ActiveSheet as Excel.Worksheet;
                if (sheet == null)
                {
                    HideAndResetCache();
                    return;
                }

                Excel.Range activeCell = _app.ActiveCell;
                if (activeCell == null)
                {
                    HideAndResetCache();
                    return;
                }

                Excel.Range area = activeCell.MergeArea;
                if (area == null) area = activeCell;

                int areaRowStart = area.Row;
                int areaRowEnd = areaRowStart + area.Rows.Count - 1;
                int areaColStart = area.Column;
                int areaColEnd = areaColStart + area.Columns.Count - 1;

                // Build lightweight cache key to skip redundant GDI+ repaints
                int paneCount = win.Panes.Count;
                string paneState = string.Empty;
                for (int i = 1; i <= paneCount; i++)
                {
                    Excel.Pane p = win.Panes[i];
                    paneState += p.ScrollRow + "," + p.ScrollColumn + ";";
                }

                string renderKey = string.Concat(
                    _configVersion, "|",
                    xlMainHwnd.ToInt64(), "|",
                    gridBounds.X, ",", gridBounds.Y, ",", gridBounds.Width, ",", gridBounds.Height, "|",
                    sheet.Name, "|",
                    areaRowStart, ":", areaRowEnd, ",", areaColStart, ":", areaColEnd, "|",
                    Convert.ToString(win.Zoom), "|",
                    paneState);

                if (!force && renderKey == _lastRenderKey)
                {
                    return;
                }

                double areaLeftPt = Convert.ToDouble(area.Left);
                double areaTopPt = Convert.ToDouble(area.Top);
                double areaRightPt = areaLeftPt + Convert.ToDouble(area.Width);
                double areaBottomPt = areaTopPt + Convert.ToDouble(area.Height);

                var bandRects = new List<Rectangle>();
                var activeRects = new List<Rectangle>();

                for (int i = 1; i <= paneCount; i++)
                {
                    Excel.Pane pane = win.Panes[i];
                    Excel.Range vis = pane.VisibleRange;
                    if (vis == null) continue;

                    double visLeftPt = Convert.ToDouble(vis.Left);
                    double visTopPt = Convert.ToDouble(vis.Top);
                    double visRightPt = visLeftPt + Convert.ToDouble(vis.Width);
                    double visBottomPt = visTopPt + Convert.ToDouble(vis.Height);

                    int px1 = pane.PointsToScreenPixelsX((int)Math.Round(visLeftPt));
                    int px2 = pane.PointsToScreenPixelsX((int)Math.Round(visRightPt));
                    int py1 = pane.PointsToScreenPixelsY((int)Math.Round(visTopPt));
                    int py2 = pane.PointsToScreenPixelsY((int)Math.Round(visBottomPt));

                    int pLeft = Math.Min(px1, px2);
                    int pRight = Math.Max(px1, px2);
                    int pTop = Math.Min(py1, py2);
                    int pBottom = Math.Max(py1, py2);

                    var paneRect = Rectangle.Intersect(
                        gridBounds,
                        new Rectangle(pLeft, pTop, Math.Max(0, pRight - pLeft), Math.Max(0, pBottom - pTop)));

                    if (paneRect.Width <= 0 || paneRect.Height <= 0)
                        continue;

                    int visRowStart = vis.Row;
                    int visRowEnd = visRowStart + vis.Rows.Count - 1;
                    int visColStart = vis.Column;
                    int visColEnd = visColStart + vis.Columns.Count - 1;

                    bool rowVisible = areaRowEnd >= visRowStart && areaRowStart <= visRowEnd;
                    bool colVisible = areaColEnd >= visColStart && areaColStart <= visColEnd;

                    int cellTopPx = 0, cellBottomPx = 0;
                    int cellLeftPx = 0, cellRightPx = 0;

                    if (rowVisible)
                    {
                        int cy1 = pane.PointsToScreenPixelsY((int)Math.Round(areaTopPt));
                        int cy2 = pane.PointsToScreenPixelsY((int)Math.Round(areaBottomPt));
                        cellTopPx = Math.Max(paneRect.Top, Math.Min(cy1, cy2));
                        cellBottomPx = Math.Min(paneRect.Bottom, Math.Max(cy1, cy2));

                        if (cellBottomPx > cellTopPx && _config.Axis != HighlightAxis.ColOnly)
                        {
                            bandRects.Add(new Rectangle(
                                paneRect.Left,
                                cellTopPx,
                                paneRect.Width,
                                cellBottomPx - cellTopPx));
                        }
                    }

                    if (colVisible)
                    {
                        int cx1 = pane.PointsToScreenPixelsX((int)Math.Round(areaLeftPt));
                        int cx2 = pane.PointsToScreenPixelsX((int)Math.Round(areaRightPt));
                        cellLeftPx = Math.Max(paneRect.Left, Math.Min(cx1, cx2));
                        cellRightPx = Math.Min(paneRect.Right, Math.Max(cx1, cx2));

                        if (cellRightPx > cellLeftPx && _config.Axis != HighlightAxis.RowOnly)
                        {
                            bandRects.Add(new Rectangle(
                                cellLeftPx,
                                paneRect.Top,
                                cellRightPx - cellLeftPx,
                                paneRect.Height));
                        }
                    }

                    if (rowVisible && colVisible && cellRightPx > cellLeftPx && cellBottomPx > cellTopPx)
                    {
                        activeRects.Add(new Rectangle(
                            cellLeftPx,
                            cellTopPx,
                            cellRightPx - cellLeftPx,
                            cellBottomPx - cellTopPx));
                    }
                }

                _overlay.Render(xlMainHwnd, gridBounds, bandRects, activeRects, _config);
                _lastRenderKey = renderKey;
            }
            catch (COMException)
            {
                // Expected transiently while user is actively editing a cell (0x800AC472) or switching modal dialogs
            }
            catch (Exception ex)
            {
                Log("RefreshOverlay ERROR: " + ex.Message);
            }
            finally
            {
                _inRefresh = false;
            }
        }

        private static void Log(string msg)
        {
            try
            {
                Directory.CreateDirectory(SpotlightConfig.DataDir);
                string path = Path.Combine(SpotlightConfig.DataDir, "spotlight.log");
                File.AppendAllText(path, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss ") + msg + Environment.NewLine);
            }
            catch { }
        }
    }
}
