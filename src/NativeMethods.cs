using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;

namespace XdExcelSpotlight
{
    internal static class NativeMethods
    {
        public const int WS_POPUP = unchecked((int)0x80000000);
        public const int WS_EX_LAYERED = 0x00080000;
        public const int WS_EX_TRANSPARENT = 0x00000020;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int WS_EX_NOACTIVATE = 0x08000000;

        public const int SW_HIDE = 0;
        public const int SW_SHOWNOACTIVATE = 4;

        public const int WM_NCHITTEST = 0x0084;
        public const int HTTRANSPARENT = -1;
        public const int WM_MOUSEACTIVATE = 0x0021;
        public const int MA_NOACTIVATE = 3;

        public const byte AC_SRC_OVER = 0x00;
        public const byte AC_SRC_ALPHA = 0x01;
        public const int ULW_ALPHA = 0x00000002;

        public const int GWLP_HWNDPARENT = -8;
        public const uint GW_HWNDPREV = 3;

        public const uint SWP_NOSIZE = 0x0001;
        public const uint SWP_NOMOVE = 0x0002;
        public const uint SWP_NOZORDER = 0x0004;
        public const uint SWP_NOACTIVATE = 0x0010;
        public const uint SWP_SHOWWINDOW = 0x0040;

        public static readonly IntPtr HWND_TOP = IntPtr.Zero;

        [StructLayout(LayoutKind.Sequential)]
        public struct RECT
        {
            public int Left;
            public int Top;
            public int Right;
            public int Bottom;

            public int Width { get { return Right - Left; } }
            public int Height { get { return Bottom - Top; } }
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            public int X;
            public int Y;
            public POINT(int x, int y) { X = x; Y = y; }
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct SIZE
        {
            public int Width;
            public int Height;
            public SIZE(int w, int h) { Width = w; Height = h; }
        }

        [StructLayout(LayoutKind.Sequential, Pack = 1)]
        public struct BLENDFUNCTION
        {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }

        public delegate bool EnumWindowsProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool UpdateLayeredWindow(
            IntPtr hwnd,
            IntPtr hdcDst,
            ref POINT pptDst,
            ref SIZE psize,
            IntPtr hdcSrc,
            ref POINT pptSrc,
            int crKey,
            ref BLENDFUNCTION pblend,
            int dwFlags);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);

        [DllImport("gdi32.dll", SetLastError = true)]
        public static extern IntPtr CreateCompatibleDC(IntPtr hDC);

        [DllImport("gdi32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool DeleteDC(IntPtr hdc);

        [DllImport("gdi32.dll", SetLastError = true)]
        public static extern IntPtr SelectObject(IntPtr hDC, IntPtr hObject);

        [DllImport("gdi32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool DeleteObject(IntPtr hObject);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool GetClientRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool ClientToScreen(IntPtr hWnd, ref POINT lpPoint);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool IsIconic(IntPtr hWnd);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool SetWindowPos(
            IntPtr hWnd, IntPtr hWndInsertAfter,
            int X, int Y, int cx, int cy, uint uFlags);

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
        public static extern IntPtr FindWindowEx(
            IntPtr parentHandle, IntPtr childAfter, string className, string windowTitle);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool EnumChildWindows(IntPtr hWndParent, EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        public static extern bool EnumWindows(EnumWindowsProc lpEnumFunc, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        public static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll")]
        public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        [DllImport("user32.dll")]
        public static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr GetWindow(IntPtr hWnd, uint uCmd);

        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW", SetLastError = true)]
        private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int nIndex, IntPtr dwNewLong);

        [DllImport("user32.dll", EntryPoint = "SetWindowLongW", SetLastError = true)]
        private static extern IntPtr SetWindowLong32(IntPtr hWnd, int nIndex, IntPtr dwNewLong);

        public static IntPtr SetOwner(IntPtr hWnd, IntPtr ownerHwnd)
        {
            if (IntPtr.Size == 8)
                return SetWindowLongPtr64(hWnd, GWLP_HWNDPARENT, ownerHwnd);
            return SetWindowLong32(hWnd, GWLP_HWNDPARENT, ownerHwnd);
        }

        public static string GetClassNameString(IntPtr hWnd)
        {
            var sb = new StringBuilder(128);
            int len = GetClassName(hWnd, sb, sb.Capacity);
            return len > 0 ? sb.ToString(0, len) : string.Empty;
        }

        public static string GetWindowTextString(IntPtr hWnd)
        {
            var sb = new StringBuilder(256);
            int len = GetWindowText(hWnd, sb, sb.Capacity);
            return len > 0 ? sb.ToString(0, len) : string.Empty;
        }

        /// <summary>
        /// Locate the active visible EXCEL7 worksheet grid window inside an XLMAIN top-level window.
        /// Supports both Excel 2013+ (SDI: one EXCEL7 per XLMAIN) and Excel 2010 (MDI: multiple EXCEL7 under XLDESK).
        /// </summary>
        public static IntPtr FindExcelGridWindow(IntPtr xlMainHwnd, string activeWindowCaption)
        {
            if (xlMainHwnd == IntPtr.Zero || !IsWindow(xlMainHwnd))
                return IntPtr.Zero;

            IntPtr xldesk = FindWindowEx(xlMainHwnd, IntPtr.Zero, "XLDESK", null);
            IntPtr searchRoot = xldesk != IntPtr.Zero ? xldesk : xlMainHwnd;

            var visibleGrids = new List<IntPtr>();
            IntPtr firstAny = IntPtr.Zero;

            EnumChildWindows(searchRoot, (hWnd, lParam) =>
            {
                if (string.Equals(GetClassNameString(hWnd), "EXCEL7", StringComparison.OrdinalIgnoreCase))
                {
                    if (firstAny == IntPtr.Zero) firstAny = hWnd;
                    if (IsWindowVisible(hWnd) && !IsIconic(hWnd))
                    {
                        visibleGrids.Add(hWnd);
                    }
                }
                return true;
            }, IntPtr.Zero);

            if (visibleGrids.Count == 1)
                return visibleGrids[0];

            if (visibleGrids.Count > 1)
            {
                if (!string.IsNullOrEmpty(activeWindowCaption))
                {
                    foreach (IntPtr h in visibleGrids)
                    {
                        string text = GetWindowTextString(h);
                        if (string.Equals(text, activeWindowCaption, StringComparison.OrdinalIgnoreCase))
                            return h;
                    }
                }
                // EnumChildWindows enumerates in Z-order (topmost active MDI child first)
                return visibleGrids[0];
            }

            return firstAny;
        }

        /// <summary>
        /// Returns the clipped screen-space client rectangle of the EXCEL7 grid window
        /// (clipped against its parent XLDESK container for Excel 2010 MDI windows).
        /// </summary>
        public static bool TryGetGridScreenRect(IntPtr xlMainHwnd, IntPtr gridHwnd, out RECT rect)
        {
            rect = new RECT();
            if (!TryGetClientScreenRect(gridHwnd, out rect))
                return false;

            IntPtr xldesk = FindWindowEx(xlMainHwnd, IntPtr.Zero, "XLDESK", null);
            RECT deskRect;
            if (xldesk != IntPtr.Zero && TryGetClientScreenRect(xldesk, out deskRect))
            {
                rect.Left = Math.Max(rect.Left, deskRect.Left);
                rect.Top = Math.Max(rect.Top, deskRect.Top);
                rect.Right = Math.Min(rect.Right, deskRect.Right);
                rect.Bottom = Math.Min(rect.Bottom, deskRect.Bottom);
            }
            return rect.Width > 0 && rect.Height > 0;
        }

        /// <summary>
        /// Returns screen-space client rectangle of a window.
        /// </summary>
        public static bool TryGetClientScreenRect(IntPtr hWnd, out RECT rect)
        {
            rect = new RECT();
            if (hWnd == IntPtr.Zero || !IsWindow(hWnd) || !IsWindowVisible(hWnd))
                return false;

            RECT client;
            if (!GetClientRect(hWnd, out client))
                return false;

            var topLeft = new POINT(client.Left, client.Top);
            var bottomRight = new POINT(client.Right, client.Bottom);
            if (!ClientToScreen(hWnd, ref topLeft) || !ClientToScreen(hWnd, ref bottomRight))
                return false;

            rect.Left = topLeft.X;
            rect.Top = topLeft.Y;
            rect.Right = bottomRight.X;
            rect.Bottom = bottomRight.Y;
            return rect.Width > 0 && rect.Height > 0;
        }

        /// <summary>
        /// Detects whether Excel's modeless "Find and Replace" (Ctrl+F / Ctrl+H) dialog is currently open
        /// in the current Excel process.
        /// </summary>
        public static bool IsFindDialogOpen()
        {
            uint currentPid = (uint)Process.GetCurrentProcess().Id;
            bool found = false;

            EnumWindows((hWnd, lParam) =>
            {
                if (!IsWindowVisible(hWnd)) return true;

                uint pid;
                GetWindowThreadProcessId(hWnd, out pid);
                if (pid != currentPid) return true;

                string cls = GetClassNameString(hWnd);
                if (!string.Equals(cls, "bosa_sdm_XL9", StringComparison.OrdinalIgnoreCase))
                    return true;

                string title = GetWindowTextString(hWnd);
                if (string.IsNullOrEmpty(title)) return true;

                if (title.IndexOf("查找", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    title.IndexOf("替换", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    title.IndexOf("Find", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    title.IndexOf("Replace", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    title.IndexOf("搜尋", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    title.IndexOf("取代", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    found = true;
                    return false;
                }
                return true;
            }, IntPtr.Zero);

            return found;
        }
    }
}
