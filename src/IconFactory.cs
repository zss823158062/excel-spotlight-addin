using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using stdole;

namespace XdExcelSpotlight
{
    internal static class RibbonIconConverter
    {
        private const int PICTYPE_ICON = 3;

        [StructLayout(LayoutKind.Sequential)]
        private struct PICTDESC_ICON
        {
            public int cbSizeOfStruct;
            public int picType;
            public IntPtr hIcon;
        }

        [DllImport("oleaut32.dll", PreserveSig = false)]
        private static extern void OleCreatePictureIndirect(
            ref PICTDESC_ICON pictdesc,
            ref Guid iid,
            [MarshalAs(UnmanagedType.Bool)] bool fOwn,
            [MarshalAs(UnmanagedType.IDispatch)] out object ppvObj);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DestroyIcon(IntPtr hIcon);

        public static IPictureDisp BitmapToTransparentPictureDisp(Bitmap bmp)
        {
            IntPtr hIcon = bmp.GetHicon();
            try
            {
                var desc = new PICTDESC_ICON
                {
                    cbSizeOfStruct = Marshal.SizeOf(typeof(PICTDESC_ICON)),
                    picType = PICTYPE_ICON,
                    hIcon = hIcon
                };
                Guid iid = typeof(IPictureDisp).GUID;
                object pic;
                OleCreatePictureIndirect(ref desc, ref iid, true, out pic);
                return (IPictureDisp)pic;
            }
            catch
            {
                DestroyIcon(hIcon);
                throw;
            }
        }
    }

    internal static class IconFactory
    {
        public static IPictureDisp CreateImage(string controlId, SpotlightConfig config)
        {
            Color accent = config != null ? config.BaseColor : Color.FromArgb(46, 134, 222);

            switch (controlId)
            {
                case "btnAlways":
                    return MakeAlwaysIcon(accent);
                case "btnOnSearch":
                    return MakeSearchIcon(accent);
                case "mnuColor":
                    return MakeColorPickerLargeIcon(accent);
                case "btnCustomColor":
                    return MakeRainbowSwatchIcon();
                case "mnuOpacity":
                    return MakeOpacityIcon(accent);
                case "mnuAxis":
                    return MakeAxisIcon(accent);
                case "btnBorder":
                    return MakeBorderIcon(accent);
                default:
                    foreach (PresetColor preset in SpotlightConfig.Presets)
                    {
                        if (preset.Id == controlId)
                            return MakeColorSwatchIcon(preset.Color);
                    }
                    return MakeColorSwatchIcon(accent);
            }
        }

        private static IPictureDisp MakeAlwaysIcon(Color accent)
        {
            using (var bmp = new Bitmap(32, 32, PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                // White sheet card
                using (var bg = new SolidBrush(Color.White))
                using (var border = new Pen(Color.FromArgb(140, 155, 175), 1.2f))
                {
                    g.FillRectangle(bg, 3, 3, 26, 26);
                    g.DrawRectangle(border, 3, 3, 26, 26);
                }

                // Subtle grid lines
                using (var gridPen = new Pen(Color.FromArgb(215, 222, 232), 1f))
                {
                    g.DrawLine(gridPen, 3, 12, 29, 12);
                    g.DrawLine(gridPen, 3, 20, 29, 20);
                    g.DrawLine(gridPen, 12, 3, 12, 29);
                    g.DrawLine(gridPen, 20, 3, 20, 29);
                }

                // Crosshair row & column highlight
                using (var bandBrush = new SolidBrush(Color.FromArgb(115, accent)))
                {
                    g.FillRectangle(bandBrush, 4, 12, 24, 8);
                    g.FillRectangle(bandBrush, 12, 4, 8, 8);
                    g.FillRectangle(bandBrush, 12, 20, 8, 8);
                }

                // Focus center cell
                using (var centerBrush = new SolidBrush(Color.FromArgb(190, accent)))
                using (var centerPen = new Pen(Darken(accent, 45), 1.8f))
                {
                    g.FillRectangle(centerBrush, 12, 12, 8, 8);
                    g.DrawRectangle(centerPen, 12, 12, 8, 8);
                }

                return RibbonIconConverter.BitmapToTransparentPictureDisp(bmp);
            }
        }

        private static IPictureDisp MakeSearchIcon(Color accent)
        {
            using (var bmp = new Bitmap(32, 32, PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                // Sheet background
                using (var bg = new SolidBrush(Color.White))
                using (var border = new Pen(Color.FromArgb(140, 155, 175), 1.2f))
                {
                    g.FillRectangle(bg, 2, 3, 22, 22);
                    g.DrawRectangle(border, 2, 3, 22, 22);
                }

                // Highlight crosshair
                using (var bandBrush = new SolidBrush(Color.FromArgb(120, accent)))
                {
                    g.FillRectangle(bandBrush, 3, 11, 20, 6);
                    g.FillRectangle(bandBrush, 10, 4, 6, 7);
                    g.FillRectangle(bandBrush, 10, 17, 6, 7);
                }

                // Magnifying glass overlay at bottom-right
                using (var lensFill = new SolidBrush(Color.FromArgb(235, 255, 255, 255)))
                using (var lensPen = new Pen(Darken(accent, 50), 2.4f))
                {
                    g.FillEllipse(lensFill, 13, 13, 12, 12);
                    g.DrawEllipse(lensPen, 13, 13, 12, 12);
                    g.DrawLine(lensPen, 23, 23, 29, 29);
                }

                return RibbonIconConverter.BitmapToTransparentPictureDisp(bmp);
            }
        }

        private static IPictureDisp MakeColorPickerLargeIcon(Color accent)
        {
            using (var bmp = new Bitmap(32, 32, PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                // Outer frame
                using (var bg = new SolidBrush(Color.White))
                using (var frame = new Pen(Color.FromArgb(135, 148, 165), 1.4f))
                {
                    FillRoundedRect(g, bg, new Rectangle(3, 3, 26, 26), 5);
                    DrawRoundedRect(g, frame, new Rectangle(3, 3, 26, 26), 5);
                }

                // Current active color large swatch
                using (var fill = new SolidBrush(accent))
                using (var innerPen = new Pen(Darken(accent, 35), 1.2f))
                {
                    FillRoundedRect(g, fill, new Rectangle(7, 7, 18, 13), 3);
                    DrawRoundedRect(g, innerPen, new Rectangle(7, 7, 18, 13), 3);
                }

                // Bottom mini color dots (palette hint)
                Color[] dots = new Color[]
                {
                    Color.FromArgb(46, 134, 222),
                    Color.FromArgb(39, 174, 96),
                    Color.FromArgb(241, 196, 15),
                    Color.FromArgb(231, 76, 60)
                };
                for (int i = 0; i < dots.Length; i++)
                {
                    using (var b = new SolidBrush(dots[i]))
                    {
                        g.FillEllipse(b, 7 + i * 5, 22, 4, 4);
                    }
                }

                return RibbonIconConverter.BitmapToTransparentPictureDisp(bmp);
            }
        }

        private static IPictureDisp MakeColorSwatchIcon(Color color)
        {
            using (var bmp = new Bitmap(16, 16, PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                using (var fill = new SolidBrush(color))
                using (var pen = new Pen(Darken(color, 40), 1f))
                {
                    FillRoundedRect(g, fill, new Rectangle(2, 2, 12, 12), 3);
                    DrawRoundedRect(g, pen, new Rectangle(2, 2, 12, 12), 3);
                }

                return RibbonIconConverter.BitmapToTransparentPictureDisp(bmp);
            }
        }

        private static IPictureDisp MakeRainbowSwatchIcon()
        {
            using (var bmp = new Bitmap(16, 16, PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                using (var b1 = new SolidBrush(Color.FromArgb(231, 76, 60)))
                using (var b2 = new SolidBrush(Color.FromArgb(241, 196, 15)))
                using (var b3 = new SolidBrush(Color.FromArgb(46, 204, 113)))
                using (var b4 = new SolidBrush(Color.FromArgb(52, 152, 219)))
                using (var pen = new Pen(Color.FromArgb(110, 120, 135), 1f))
                {
                    g.FillRectangle(b1, 2, 2, 6, 6);
                    g.FillRectangle(b2, 8, 2, 6, 6);
                    g.FillRectangle(b3, 2, 8, 6, 6);
                    g.FillRectangle(b4, 8, 8, 6, 6);
                    g.DrawRectangle(pen, 2, 2, 12, 12);
                }

                return RibbonIconConverter.BitmapToTransparentPictureDisp(bmp);
            }
        }

        private static IPictureDisp MakeOpacityIcon(Color accent)
        {
            using (var bmp = new Bitmap(16, 16, PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                using (var b1 = new SolidBrush(Color.FromArgb(75, accent)))
                using (var b2 = new SolidBrush(Color.FromArgb(170, accent)))
                using (var pen = new Pen(Darken(accent, 40), 1f))
                {
                    g.FillRectangle(b1, 2, 2, 8, 8);
                    g.DrawRectangle(pen, 2, 2, 8, 8);
                    g.FillRectangle(b2, 6, 6, 8, 8);
                    g.DrawRectangle(pen, 6, 6, 8, 8);
                }

                return RibbonIconConverter.BitmapToTransparentPictureDisp(bmp);
            }
        }

        private static IPictureDisp MakeAxisIcon(Color accent)
        {
            using (var bmp = new Bitmap(16, 16, PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                using (var bg = new SolidBrush(Color.White))
                using (var frame = new Pen(Color.FromArgb(140, 155, 175), 1f))
                using (var band = new SolidBrush(Color.FromArgb(165, accent)))
                {
                    g.FillRectangle(bg, 1, 1, 14, 14);
                    g.FillRectangle(band, 2, 6, 12, 4);
                    g.FillRectangle(band, 6, 2, 4, 12);
                    g.DrawRectangle(frame, 1, 1, 14, 14);
                }

                return RibbonIconConverter.BitmapToTransparentPictureDisp(bmp);
            }
        }

        private static IPictureDisp MakeBorderIcon(Color accent)
        {
            using (var bmp = new Bitmap(16, 16, PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.Transparent);

                using (var fill = new SolidBrush(Color.FromArgb(65, accent)))
                using (var pen = new Pen(Darken(accent, 35), 2f))
                {
                    g.FillRectangle(fill, 3, 3, 10, 10);
                    g.DrawRectangle(pen, 3, 3, 10, 10);
                }

                return RibbonIconConverter.BitmapToTransparentPictureDisp(bmp);
            }
        }

        private static Color Darken(Color c, int amount)
        {
            return Color.FromArgb(
                Math.Max(0, c.R - amount),
                Math.Max(0, c.G - amount),
                Math.Max(0, c.B - amount));
        }

        private static GraphicsPath CreateRoundedRectPath(Rectangle r, int radius)
        {
            int d = radius * 2;
            var path = new GraphicsPath();
            path.AddArc(r.X, r.Y, d, d, 180, 90);
            path.AddArc(r.Right - d, r.Y, d, d, 270, 90);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0, 90);
            path.AddArc(r.X, r.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static void FillRoundedRect(Graphics g, Brush brush, Rectangle r, int radius)
        {
            using (GraphicsPath p = CreateRoundedRectPath(r, radius))
                g.FillPath(brush, p);
        }

        private static void DrawRoundedRect(Graphics g, Pen pen, Rectangle r, int radius)
        {
            using (GraphicsPath p = CreateRoundedRectPath(r, radius))
                g.DrawPath(pen, p);
        }
    }
}
