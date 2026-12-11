using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Windows.Forms;

namespace XdExcelSpotlight
{
    /// <summary>
    /// Click-through, non-activating per-pixel alpha layered window rendered over Excel's worksheet grid.
    /// Never modifies workbook cells, styles, undo history, or dirty state.
    /// </summary>
    internal sealed class OverlayWindow : NativeWindow, IDisposable
    {
        private bool _disposed;
        private bool _visible;
        private IntPtr _currentOwner = IntPtr.Zero;

        public OverlayWindow()
        {
            var cp = new CreateParams
            {
                Caption = "XdExcelSpotlightOverlay",
                Style = NativeMethods.WS_POPUP,
                ExStyle = NativeMethods.WS_EX_LAYERED |
                          NativeMethods.WS_EX_TRANSPARENT |
                          NativeMethods.WS_EX_TOOLWINDOW |
                          NativeMethods.WS_EX_NOACTIVATE,
                X = 0,
                Y = 0,
                Width = 1,
                Height = 1
            };
            CreateHandle(cp);
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == NativeMethods.WM_NCHITTEST)
            {
                m.Result = new IntPtr(NativeMethods.HTTRANSPARENT);
                return;
            }
            if (m.Msg == NativeMethods.WM_MOUSEACTIVATE)
            {
                m.Result = new IntPtr(NativeMethods.MA_NOACTIVATE);
                return;
            }
            base.WndProc(ref m);
        }

        public void EnsureOwner(IntPtr xlMainHwnd)
        {
            if (_disposed || Handle == IntPtr.Zero || xlMainHwnd == IntPtr.Zero)
                return;

            if (_currentOwner != xlMainHwnd)
            {
                NativeMethods.SetOwner(Handle, xlMainHwnd);
                _currentOwner = xlMainHwnd;
            }
        }

        public void HideOverlay()
        {
            if (_disposed || Handle == IntPtr.Zero) return;
            if (_visible)
            {
                NativeMethods.ShowWindow(Handle, NativeMethods.SW_HIDE);
                _visible = false;
            }
        }

        public void Render(
            IntPtr xlMainHwnd,
            Rectangle gridScreenBounds,
            List<Rectangle> bandRectsScreen,
            List<Rectangle> activeCellRectsScreen,
            SpotlightConfig config)
        {
            if (_disposed || Handle == IntPtr.Zero) return;
            if (gridScreenBounds.Width <= 0 || gridScreenBounds.Height <= 0 || bandRectsScreen.Count == 0)
            {
                HideOverlay();
                return;
            }

            EnsureOwner(xlMainHwnd);

            int width = gridScreenBounds.Width;
            int height = gridScreenBounds.Height;

            using (var bmp = new Bitmap(width, height, PixelFormat.Format32bppPArgb))
            {
                using (var g = Graphics.FromImage(bmp))
                {
                    g.Clear(Color.Transparent);
                    g.SmoothingMode = SmoothingMode.None;
                    g.PixelOffsetMode = PixelOffsetMode.None;

                    // Merge row and column bands into one Region so intersection does not double-darken
                    using (var region = new Region())
                    {
                        region.MakeEmpty();
                        foreach (Rectangle screenRect in bandRectsScreen)
                        {
                            var localRect = new Rectangle(
                                screenRect.Left - gridScreenBounds.Left,
                                screenRect.Top - gridScreenBounds.Top,
                                screenRect.Width,
                                screenRect.Height);
                            localRect.Intersect(new Rectangle(0, 0, width, height));
                            if (localRect.Width > 0 && localRect.Height > 0)
                            {
                                region.Union(localRect);
                            }
                        }

                        Color fillColor = Color.FromArgb(config.FillAlpha, config.BaseColor);
                        using (var brush = new SolidBrush(fillColor))
                        {
                            g.FillRegion(brush, region);
                        }
                    }

                    // Draw crisp focus border around active cell (or merged area)
                    if (config.ShowActiveBorder && activeCellRectsScreen != null && activeCellRectsScreen.Count > 0)
                    {
                        Color borderColor = Color.FromArgb(
                            210,
                            Math.Max(0, config.BaseColor.R - 30),
                            Math.Max(0, config.BaseColor.G - 30),
                            Math.Max(0, config.BaseColor.B - 30));

                        using (var pen = new Pen(borderColor, 2f))
                        {
                            pen.Alignment = PenAlignment.Inset;
                            foreach (Rectangle cellScreen in activeCellRectsScreen)
                            {
                                var localCell = new Rectangle(
                                    cellScreen.Left - gridScreenBounds.Left,
                                    cellScreen.Top - gridScreenBounds.Top,
                                    cellScreen.Width,
                                    cellScreen.Height);
                                localCell.Intersect(new Rectangle(0, 0, width, height));
                                if (localCell.Width > 2 && localCell.Height > 2)
                                {
                                    g.DrawRectangle(pen, localCell.X, localCell.Y, localCell.Width - 1, localCell.Height - 1);
                                }
                            }
                        }
                    }
                }

                PushBitmapToLayeredWindow(bmp, gridScreenBounds.Left, gridScreenBounds.Top);
            }

            if (!_visible)
            {
                NativeMethods.ShowWindow(Handle, NativeMethods.SW_SHOWNOACTIVATE);
                _visible = true;
            }

            // Keep overlay directly above xlMainHwnd, and below Excel dialogs/menus (Find & Replace, context menus, etc.)
            IntPtr aboveMain = NativeMethods.GetWindow(xlMainHwnd, NativeMethods.GW_HWNDPREV);
            if (aboveMain != Handle)
            {
                IntPtr insertAfter = aboveMain != IntPtr.Zero ? aboveMain : NativeMethods.HWND_TOP;
                NativeMethods.SetWindowPos(
                    Handle,
                    insertAfter,
                    0, 0, 0, 0,
                    NativeMethods.SWP_NOMOVE | NativeMethods.SWP_NOSIZE | NativeMethods.SWP_NOACTIVATE);
            }
        }

        private void PushBitmapToLayeredWindow(Bitmap bitmap, int screenX, int screenY)
        {
            IntPtr screenDc = NativeMethods.GetDC(IntPtr.Zero);
            IntPtr memDc = IntPtr.Zero;
            IntPtr hBitmap = IntPtr.Zero;
            IntPtr oldBitmap = IntPtr.Zero;

            try
            {
                memDc = NativeMethods.CreateCompatibleDC(screenDc);
                hBitmap = bitmap.GetHbitmap(Color.FromArgb(0));
                oldBitmap = NativeMethods.SelectObject(memDc, hBitmap);

                var dstPt = new NativeMethods.POINT(screenX, screenY);
                var size = new NativeMethods.SIZE(bitmap.Width, bitmap.Height);
                var srcPt = new NativeMethods.POINT(0, 0);
                var blend = new NativeMethods.BLENDFUNCTION
                {
                    BlendOp = NativeMethods.AC_SRC_OVER,
                    BlendFlags = 0,
                    SourceConstantAlpha = 255,
                    AlphaFormat = NativeMethods.AC_SRC_ALPHA
                };

                NativeMethods.UpdateLayeredWindow(
                    Handle,
                    screenDc,
                    ref dstPt,
                    ref size,
                    memDc,
                    ref srcPt,
                    0,
                    ref blend,
                    NativeMethods.ULW_ALPHA);
            }
            finally
            {
                if (oldBitmap != IntPtr.Zero && memDc != IntPtr.Zero)
                    NativeMethods.SelectObject(memDc, oldBitmap);
                if (hBitmap != IntPtr.Zero)
                    NativeMethods.DeleteObject(hBitmap);
                if (memDc != IntPtr.Zero)
                    NativeMethods.DeleteDC(memDc);
                if (screenDc != IntPtr.Zero)
                    NativeMethods.ReleaseDC(IntPtr.Zero, screenDc);
            }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            if (Handle != IntPtr.Zero)
            {
                DestroyHandle();
            }
        }
    }
}
