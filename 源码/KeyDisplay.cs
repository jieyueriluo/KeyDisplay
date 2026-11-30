// ============================================================================
//  键鼠按键显示器 (KeyDisplay)
//  用途：在屏幕任意位置实时显示当前按下的键盘按键、组合快捷键、
//        鼠标左/中/右键、滚轮方向与光标坐标。
//  依赖：仅 .NET Framework 自带的 System.Drawing / System.Windows.Forms
//  编译：见 build.ps1
// ============================================================================

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;

namespace KeyDisplay
{
    // ------------------------------------------------------------------------
    //  Win32 API 声明
    // ------------------------------------------------------------------------
    internal static class Native
    {
        public const int WH_KEYBOARD_LL = 13;
        public const int WH_MOUSE_LL = 14;

        public const int WM_KEYDOWN = 0x0100;
        public const int WM_KEYUP = 0x0101;
        public const int WM_SYSKEYDOWN = 0x0104;
        public const int WM_SYSKEYUP = 0x0105;

        public const int WM_LBUTTONDOWN = 0x0201;
        public const int WM_LBUTTONUP = 0x0202;
        public const int WM_RBUTTONDOWN = 0x0204;
        public const int WM_RBUTTONUP = 0x0205;
        public const int WM_MBUTTONDOWN = 0x0207;
        public const int WM_MBUTTONUP = 0x0208;
        public const int WM_MOUSEWHEEL = 0x020A;

        public const int GWL_EXSTYLE = -20;

        public const int WS_EX_TOPMOST = 0x00000008;
        public const int WS_EX_TRANSPARENT = 0x00000020;
        public const int WS_EX_TOOLWINDOW = 0x00000080;
        public const int WS_EX_LAYERED = 0x00080000;
        public const int WS_EX_NOACTIVATE = 0x08000000;

        public const int SWP_NOSIZE = 0x0001;
        public const int SWP_NOMOVE = 0x0002;
        public const int SWP_NOZORDER = 0x0004;
        public const int SWP_NOACTIVATE = 0x0010;
        public const int SWP_FRAMECHANGED = 0x0020;

        public const int ULW_ALPHA = 0x00000002;

        public const int WM_HOTKEY = 0x0312;
        public const int WM_DPICHANGED = 0x02E0;

        public const int IDC_ARROW = 32512;

        public delegate IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [StructLayout(LayoutKind.Sequential)]
        public struct POINT
        {
            public int X;
            public int Y;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct SIZE
        {
            public int cx;
            public int cy;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct BLENDFUNCTION
        {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct BITMAPINFOHEADER
        {
            public int biSize;
            public int biWidth;
            public int biHeight;
            public short biPlanes;
            public short biBitCount;
            public int biCompression;
            public int biSizeImage;
            public int biXPelsPerMeter;
            public int biYPelsPerMeter;
            public int biClrUsed;
            public int biClrImportant;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct BITMAPINFO
        {
            public BITMAPINFOHEADER bmiHeader;
            public int bmiColors;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct KBDLLHOOKSTRUCT
        {
            public int vkCode;
            public int scanCode;
            public int flags;
            public int time;
            public IntPtr dwExtraInfo;
        }

        [StructLayout(LayoutKind.Sequential)]
        public struct MSLLHOOKSTRUCT
        {
            public POINT pt;
            public int mouseData;
            public int flags;
            public int time;
            public IntPtr dwExtraInfo;
        }

        [DllImport("user32.dll", SetLastError = true)]
        public static extern IntPtr SetWindowsHookEx(int idHook, HookProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        public static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll", CharSet = CharSet.Auto)]
        public static extern IntPtr GetModuleHandle(string lpModuleName);

        [DllImport("user32.dll")]
        public static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        public static extern int ReleaseDC(IntPtr hWnd, IntPtr hDC);

        [DllImport("gdi32.dll")]
        public static extern IntPtr CreateCompatibleDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        public static extern bool DeleteDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        public static extern IntPtr SelectObject(IntPtr hdc, IntPtr hgdiobj);

        [DllImport("gdi32.dll")]
        public static extern bool DeleteObject(IntPtr hObject);

        [DllImport("gdi32.dll")]
        public static extern IntPtr CreateDIBSection(IntPtr hdc, ref BITMAPINFO pbmi, uint iUsage,
            out IntPtr ppvBits, IntPtr hSection, uint dwOffset);

        [DllImport("user32.dll", SetLastError = true)]
        public static extern bool UpdateLayeredWindow(IntPtr hwnd, IntPtr hdcDst, ref POINT pptDst,
            ref SIZE psize, IntPtr hdcSrc, ref POINT pptSrc, int crKey, ref BLENDFUNCTION pblend, int dwFlags);

        [DllImport("user32.dll")]
        public static extern bool GetCursorPos(out POINT lpPoint);

        [DllImport("user32.dll")]
        public static extern bool SetWindowPos(IntPtr hWnd, IntPtr hWndInsertAfter, int X, int Y,
            int cx, int cy, int uFlags);

        [DllImport("user32.dll", EntryPoint = "GetWindowLongPtrW")]
        private static extern IntPtr GetWindowLongPtr64(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", EntryPoint = "GetWindowLongW")]
        private static extern int GetWindowLong32(IntPtr hWnd, int nIndex);

        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW")]
        private static extern IntPtr SetWindowLongPtr64(IntPtr hWnd, int nIndex, IntPtr dwNewLong);

        [DllImport("user32.dll", EntryPoint = "SetWindowLongW")]
        private static extern int SetWindowLong32(IntPtr hWnd, int nIndex, int dwNewLong);

        public static IntPtr GetWindowLongPtr(IntPtr hWnd, int nIndex)
        {
            if (IntPtr.Size == 8) return GetWindowLongPtr64(hWnd, nIndex);
            return new IntPtr(GetWindowLong32(hWnd, nIndex));
        }

        public static void SetWindowLongPtr(IntPtr hWnd, int nIndex, IntPtr value)
        {
            if (IntPtr.Size == 8) SetWindowLongPtr64(hWnd, nIndex, value);
            else SetWindowLong32(hWnd, nIndex, value.ToInt32());
        }

        [DllImport("user32.dll")]
        public static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll")]
        public static extern bool SetProcessDpiAwarenessContext(IntPtr value);

        [DllImport("user32.dll")]
        public static extern bool SetProcessDPIAware();

        [DllImport("user32.dll")]
        public static extern bool RegisterHotKey(IntPtr hWnd, int id, uint fsModifiers, uint vk);

        [DllImport("user32.dll")]
        public static extern bool UnregisterHotKey(IntPtr hWnd, int id);

        public static void SetArrowCursor()
        {
            Cursor.Current = Cursors.Default;
        }
    }

    // ------------------------------------------------------------------------
    //  程序入口
    // ------------------------------------------------------------------------
    internal static class Program
    {
        [STAThread]
        private static void Main(string[] args)
        {
            bool demo = false;
            for (int i = 0; i < args.Length; i++)
            {
                if (args[i].ToLowerInvariant() == "--demo") demo = true;
                if (args[i].ToLowerInvariant() == "--debug") OverlayForm.DebugLog = true;
            }

            bool createdNew = false;
            Mutex mutex = new Mutex(true, "Local\\KeyDisplay_Overlay_Singleton_v1", out createdNew);
            if (!createdNew)
            {
                // 已经有一个实例在运行，避免重复叠加
                return;
            }

            try { Native.SetProcessDpiAwarenessContext(new IntPtr(-4)); }
            catch (Exception) { try { Native.SetProcessDPIAware(); } catch (Exception) { } }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new OverlayForm(demo));

            GC.KeepAlive(mutex);
        }
    }

    // ------------------------------------------------------------------------
    //  按键状态
    // ------------------------------------------------------------------------
    internal sealed class KeyItem
    {
        public int Vk;
        public string Label;
        public bool Down;
        public float Until;     // 松开后继续显示的截止时间（秒）
        public float PressAt = -1f;   // 按下的时刻（用于按压动效）
    }

    // ------------------------------------------------------------------------
    //  悬浮层主窗体
    // ------------------------------------------------------------------------
    internal sealed class OverlayForm : Form
    {
        // ---------- 布局常量（DIP，96dpi 下的逻辑像素） ----------
        private const float PANEL_W = 590f;
        private const float PAD_X = 14f;
        private const float PAD_Y = 12f;
        private const float MARGIN = 10f;     // 留给外发光的边距
        private const float CAP_H = 30f;
        private const float ROW_GAP = 9f;
        private const float ROW2_H = 15f;
        private const float PANEL_H = PAD_Y + CAP_H + ROW_GAP + ROW2_H + PAD_Y;

        private const int HOTKEY_ID = 9001;
        private const int HOTKEY_EXIT = 9002;
        private const int HOTKEY_EDIT = 9003;

        private const float HANDLE_MIN = 0.7f;
        private const float HANDLE_MAX = 2.0f;

        // ---------- 颜色 ----------
        private static readonly Color PanelTop = Color.FromArgb(243, 34, 37, 45);
        private static readonly Color PanelBottom = Color.FromArgb(245, 15, 16, 20);
        private static readonly Color PanelEdge = Color.FromArgb(60, 255, 255, 255);

        private static readonly Color CapIdleTop = Color.FromArgb(255, 66, 71, 82);
        private static readonly Color CapIdleBottom = Color.FromArgb(255, 43, 47, 55);
        private static readonly Color CapIdleText = Color.FromArgb(255, 221, 228, 238);
        private static readonly Color CapIdleEdge = Color.FromArgb(70, 255, 255, 255);

        private static readonly Color CapKeyTop = Color.FromArgb(255, 92, 145, 255);
        private static readonly Color CapKeyBottom = Color.FromArgb(255, 42, 96, 226);
        private static readonly Color CapKeyText = Color.FromArgb(255, 255, 255, 255);
        private static readonly Color CapKeyEdge = Color.FromArgb(160, 160, 200, 255);

        private static readonly Color CapMouseTop = Color.FromArgb(255, 253, 191, 84);
        private static readonly Color CapMouseBottom = Color.FromArgb(255, 228, 139, 20);
        private static readonly Color CapMouseText = Color.FromArgb(255, 44, 28, 0);
        private static readonly Color CapMouseEdge = Color.FromArgb(180, 255, 214, 130);

        private static readonly Color DimText = Color.FromArgb(255, 140, 149, 164);
        private static readonly Color HintText = Color.FromArgb(255, 96, 104, 118);
        private static readonly Color DividerColor = Color.FromArgb(48, 255, 255, 255);

        // ---------- 运行时状态 ----------
        private static readonly Stopwatch Clock = Stopwatch.StartNew();

        private readonly bool demoMode;
        private float dpiScale = 1f;
        private float uiScale = 1f;      // 小 / 中 / 大
        private float scale = 1f;        // dpiScale * uiScale

        private float panelW = PANEL_W;

        private Font capFont;
        private Font smallFont;
        private Font logoFont;
        private readonly List<KeyItem> keys = new List<KeyItem>();
        private readonly List<string> combo = new List<string>();
        private readonly List<string> gesture = new List<string>();
        private readonly List<string> history = new List<string>();
        private string comboText = "";

        private bool mbLeft, mbMiddle, mbRight;
        private float mbLeftAt = -1f, mbMiddleAt = -1f, mbRightAt = -1f;   // 按下时刻（按压动效用）
        private float animUntil;                                           // 动效结束前让定时器持续重绘
        private int wheelDir;            // 1 = 上滚, -1 = 下滚
        private float wheelUntil;

        private bool showCoords = true;
        private bool editMode = false;       // 编辑模式：可拖动 / 缩放
        private int bgStyle = 2;             // 0 纯色 1 网格 2 流光 3 自定义图片 4 点阵星光 5 斜向条纹 6 六边形 7 扫描线 8 极光
        private string bgImagePath = "";
        private Image bgImage;
        private int posMode = 2;             // 0 顶部居中 1 底部居中 2 右下角（默认）3 右上角
        private int customX = int.MinValue;
        private int customY = int.MinValue;

        private int cursorX;
        private int cursorY;

        private bool dirty = true;
        private float nextExpiry = float.MaxValue;
        private float lastRenderAt;
        private bool dragging;
        private Point dragOffset;
        private bool resizing;
        private float startScale;
        private float startWidthPx;
        private Point startMouse;
        private Point pressScreen;      // 按下时的屏幕坐标（用屏幕位移算，避免窗口位移反馈）
        private int pressX, pressY;     // 按下时的窗口左上角
        private float pressScale;       // 按下时的缩放

        // 渲染用的缓存（避免每帧重新分配位图 / DIB，拖拽时更稳）
        private int winX = int.MinValue, winY = int.MinValue, winWpx, winHpx;
        private Bitmap renderBmp;
        private Graphics renderG;
        private byte[] renderBuf;
        private IntPtr renderDib, renderMemDc, renderBits;
        private int renderDibW, renderDibH;

        private IntPtr keyHook, mouseHook;
        private Native.HookProc keyProc, mouseProc;

        private System.Windows.Forms.Timer ticker;
        private NotifyIcon tray;
        private ContextMenuStrip menu;
        private ToolStripMenuItem itemShow, itemCoords, itemEdit, itemBottom, itemTop, itemRightBottom, itemRightTop,
                                itemSizeS, itemSizeM, itemSizeL,
                                itemBgSolid, itemBgGrid, itemBgSheen, itemBgDot, itemBgStripe,
                                itemBgHex, itemBgScan, itemBgAurora, itemBgImage, bgMenu;

        private string settingsPath;

        internal static bool DebugLog = false;

        internal static void Log(string msg)
        {
            if (!DebugLog) return;
            try
            {
                File.AppendAllText(Path.Combine(Path.GetTempPath(), "keydisplay.log"),
                    DateTime.Now.ToString("HH:mm:ss.fff") + "  " + msg + Environment.NewLine);
            }
            catch (Exception) { }
        }

        // --------------------------------------------------------------------
        public OverlayForm(bool demo)
        {
            demoMode = demo;

            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            TopMost = true;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.Black;
            Text = "键鼠按键显示器";
            SetStyle(ControlStyles.OptimizedDoubleBuffer, true);
            Cursor = Cursors.Default;

            settingsPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "KeyDisplay", "settings.ini");

            LoadSettings();
            BuildMenu();
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= Native.WS_EX_LAYERED | Native.WS_EX_TOOLWINDOW |
                              Native.WS_EX_NOACTIVATE | Native.WS_EX_TOPMOST;
                if (!editMode) cp.ExStyle |= Native.WS_EX_TRANSPARENT;
                return cp;
            }
        }

        // --------------------------------------------------------------------
        //  生命周期
        // --------------------------------------------------------------------
        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);

            uint dpi = 96;
            try
            {
                uint d = Native.GetDpiForWindow(Handle);
                if (d != 0) dpi = d;
            }
            catch (Exception) { }
            dpiScale = dpi / 96f;
            scale = dpiScale * uiScale;
            BuildFonts();

            if (demoMode) SetupDemo();
            else InstallHooks();

            Native.RegisterHotKey(Handle, HOTKEY_ID, 0x0002 | 0x0001, 0x4B);   // Ctrl + Alt + K
            Native.RegisterHotKey(Handle, HOTKEY_EXIT, 0x0002 | 0x0001, 0x51); // Ctrl + Alt + Q
            Native.RegisterHotKey(Handle, HOTKEY_EDIT, 0x0002 | 0x0001, 0x45); // Ctrl + Alt + E

            ApplyBounds();
            BuildTray();

            Log(string.Format("OnLoad dpi={0} scale={1} primary={2} work={3} bounds={4},{5},{6},{7}",
                dpi, scale, Screen.PrimaryScreen.Bounds, Screen.PrimaryScreen.WorkingArea,
                Bounds.Left, Bounds.Top, Bounds.Width, Bounds.Height));

            ticker = new System.Windows.Forms.Timer();
            ticker.Interval = 20;
            ticker.Tick += OnTick;
            ticker.Start();

            Render();
        }

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            Render();
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            SaveSettings();
            if (ticker != null) { ticker.Stop(); ticker.Dispose(); }
            RemoveHooks();
            try { Native.UnregisterHotKey(Handle, HOTKEY_ID); }
            catch (Exception) { }
            try { Native.UnregisterHotKey(Handle, HOTKEY_EXIT); }
            catch (Exception) { }
            try { Native.UnregisterHotKey(Handle, HOTKEY_EDIT); }
            catch (Exception) { }
            if (tray != null) { tray.Visible = false; tray.Dispose(); tray = null; }
            base.OnFormClosing(e);
        }

        private void ExitApp()
        {
            Close();
        }

        // --------------------------------------------------------------------
        //  全局钩子
        // --------------------------------------------------------------------
        private void InstallHooks()
        {
            keyProc = OnKeyboardProc;
            mouseProc = OnMouseProc;
            IntPtr hMod = Native.GetModuleHandle(null);

            keyHook = Native.SetWindowsHookEx(Native.WH_KEYBOARD_LL, keyProc, hMod, 0);
            mouseHook = Native.SetWindowsHookEx(Native.WH_MOUSE_LL, mouseProc, hMod, 0);
        }

        private void RemoveHooks()
        {
            if (keyHook != IntPtr.Zero)
            {
                Native.UnhookWindowsHookEx(keyHook);
                keyHook = IntPtr.Zero;
            }
            if (mouseHook != IntPtr.Zero)
            {
                Native.UnhookWindowsHookEx(mouseHook);
                mouseHook = IntPtr.Zero;
            }
        }

        private IntPtr OnKeyboardProc(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0)
            {
                int msg = wParam.ToInt32();
                bool down = (msg == Native.WM_KEYDOWN || msg == Native.WM_SYSKEYDOWN);
                bool up = (msg == Native.WM_KEYUP || msg == Native.WM_SYSKEYUP);
                if (down || up)
                {
                    Native.KBDLLHOOKSTRUCT info =
                        (Native.KBDLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(Native.KBDLLHOOKSTRUCT));
                    HandleKey(info.vkCode, info.scanCode, info.flags, down);
                }
            }
            return Native.CallNextHookEx(keyHook, nCode, wParam, lParam);
        }

        private IntPtr OnMouseProc(int nCode, IntPtr wParam, IntPtr lParam)
        {
            if (nCode >= 0)
            {
                int msg = wParam.ToInt32();
                switch (msg)
                {
                    case Native.WM_LBUTTONDOWN: mbLeft = true; mbLeftAt = Now; animUntil = Now + 0.6f; dirty = true; break;
                    case Native.WM_LBUTTONUP: mbLeft = false; dirty = true; break;
                    case Native.WM_MBUTTONDOWN: mbMiddle = true; mbMiddleAt = Now; animUntil = Now + 0.6f; dirty = true; break;
                    case Native.WM_MBUTTONUP: mbMiddle = false; dirty = true; break;
                    case Native.WM_RBUTTONDOWN: mbRight = true; mbRightAt = Now; animUntil = Now + 0.6f; dirty = true; break;
                    case Native.WM_RBUTTONUP: mbRight = false; dirty = true; break;
                    case Native.WM_MOUSEWHEEL:
                        {
                            Native.MSLLHOOKSTRUCT info =
                                (Native.MSLLHOOKSTRUCT)Marshal.PtrToStructure(lParam, typeof(Native.MSLLHOOKSTRUCT));
                            int delta = (int)((info.mouseData >> 16) & 0xFFFF);
                            if (delta > 32767) delta -= 65536;

                            // 编辑模式下，把滚轮变成缩放，并吞掉这次滚动
                            if (editMode && Visible && Bounds.Contains(info.pt.X, info.pt.Y))
                            {
                                ChangeScale(uiScale + (delta > 0 ? 0.05f : -0.05f));
                                return (IntPtr)1;
                            }

                            wheelDir = delta > 0 ? 1 : -1;
                            wheelUntil = Now + 0.45f;
                            dirty = true;
                            break;
                        }
                }
            }
            return Native.CallNextHookEx(mouseHook, nCode, wParam, lParam);
        }

        // --------------------------------------------------------------------
        //  按键处理
        // --------------------------------------------------------------------
        private static float Now
        {
            get { return (float)Clock.Elapsed.TotalSeconds; }
        }

        private void HandleKey(int vk, int scan, int flags, bool down)
        {
            string label = KeyLabel(vk, scan, flags);
            if (label == null) return;

            // 忽略长按产生的重复 KEYDOWN
            KeyItem item = FindKey(vk);
            bool wasDown = (item != null && item.Down);

            if (down)
            {
                // 本次“按键动作”的第一个键：重置记录
                if (!AnyKeyDown()) gesture.Clear();
                if (!gesture.Contains(label)) gesture.Add(label);

                if (item == null)
                {
                    item = new KeyItem();
                    item.Vk = vk;
                    item.Label = label;
                    keys.Add(item);
                }
                item.Down = true;
                item.Until = 0;
                if (!wasDown) item.PressAt = Now;      // 记录按下时刻，触发按压动效
                animUntil = Now + 0.6f;
                if (!wasDown && !combo.Contains(label))
                {
                    combo.Add(label);
                    RebuildCombo();
                }
            }
            else
            {
                if (item != null)
                {
                    item.Down = false;
                    item.Until = Now + 0.28f;
                }
                if (combo.Contains(label)) combo.Remove(label);
                RebuildCombo();

                if (combo.Count == 0)
                {
                    string snapshot = string.Join(" + ", gesture.ToArray());
                    RecordHistory(snapshot);
                    gesture.Clear();
                }
            }
            dirty = true;
            if (DebugLog)
            {
                Log(string.Format("key vk=0x{0:X2} label={1} down={2} combo=[{3}] gesture=[{4}]",
                    vk, label, down, comboText, string.Join("|", gesture.ToArray())));
            }
        }

        private bool AnyKeyDown()
        {
            for (int i = 0; i < keys.Count; i++)
            {
                if (keys[i].Down) return true;
            }
            return false;
        }

        private KeyItem FindKey(int vk)
        {
            for (int i = 0; i < keys.Count; i++)
            {
                if (keys[i].Vk == vk) return keys[i];
            }
            return null;
        }

        private void RebuildCombo()
        {
            comboText = string.Join(" + ", combo.ToArray());
        }

        private bool ContainsModifier()
        {
            for (int i = 0; i < combo.Count; i++)
            {
                if (IsModifierLabel(combo[i])) return true;
            }
            return false;
        }

        private void RecordHistory(string snapshot)
        {
            if (snapshot.Length == 0) return;
            // 本程序自身的快捷键不进入历史
            if (snapshot == "Ctrl + Alt + K" || snapshot == "Ctrl + Alt + Q") return;

            int count = comboCountIn(snapshot);
            bool hasMod = false;
            string[] parts = snapshot.Split(new string[] { " + " }, StringSplitOptions.None);
            for (int i = 0; i < parts.Length; i++)
            {
                if (IsModifierLabel(parts[i].Trim())) hasMod = true;
            }

            bool worth = (hasMod && count >= 2) || (count == 1 && IsSpecialLabel(snapshot.Trim()));
            if (!worth) return;

            history.Insert(0, snapshot);
            while (history.Count > 3) history.RemoveAt(history.Count - 1);
        }

        private static int comboCountIn(string text)
        {
            if (text.Length == 0) return 0;
            int n = 1;
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] == '+') n++;
            }
            return n;
        }

        private static bool IsModifierLabel(string s)
        {
            return s == "Ctrl" || s == "Shift" || s == "Alt" || s == "Win";
        }

        private static bool IsSpecialLabel(string s)
        {
            if (s.Length == 0) return false;
            if (s == "Enter" || s == "Esc" || s == "Tab" || s == "退格" || s == "Del" ||
                s == "Ins" || s == "Home" || s == "End" || s == "PgUp" || s == "PgDn" ||
                s == "↑" || s == "↓" || s == "←" || s == "→" || s == "PrtSc" ||
                s == "空格" || s == "Caps") return true;
            if (s.Length >= 2 && s[0] == 'F')
            {
                bool digits = true;
                for (int i = 1; i < s.Length; i++)
                {
                    if (s[i] < '0' || s[i] > '9') { digits = false; break; }
                }
                if (digits) return true;
            }
            return false;
        }

        /// <summary>把虚拟键码翻译成显示在键帽上的文字</summary>
        private static string KeyLabel(int vk, int scan, int flags)
        {
            if (vk >= 0x41 && vk <= 0x5A) return ((char)vk).ToString();          // A-Z
            if (vk >= 0x30 && vk <= 0x39) return ((char)vk).ToString();          // 0-9
            if (vk >= 0x60 && vk <= 0x69) return "小键盘" + (vk - 0x60);          // 小键盘数字
            if (vk >= 0x70 && vk <= 0x87) return "F" + (vk - 0x6F);              // F1-F24

            switch (vk)
            {
                case 0x10: case 0xA0: case 0xA1: return "Shift";
                case 0x11: case 0xA2: case 0xA3: return "Ctrl";
                case 0x12: case 0xA4: case 0xA5: return "Alt";
                case 0x5B: case 0x5C: return "Win";
                case 0x08: return "退格";
                case 0x09: return "Tab";
                case 0x0D: return "Enter";
                case 0x1B: return "Esc";
                case 0x20: return "空格";
                case 0x14: return "Caps";
                case 0x21: return "PgUp";
                case 0x22: return "PgDn";
                case 0x23: return "End";
                case 0x24: return "Home";
                case 0x25: return "←";
                case 0x26: return "↑";
                case 0x27: return "→";
                case 0x28: return "↓";
                case 0x2C: return "PrtSc";
                case 0x2D: return "Ins";
                case 0x2E: return "Del";
                case 0x91: return "ScrLk";
                case 0x13: return "Pause";
                case 0x90: return "NumLk";
                case 0x6A: return "小键盘*";
                case 0x6B: return "小键盘+";
                case 0x6D: return "小键盘-";
                case 0x6E: return "小键盘.";
                case 0x6F: return "小键盘/";
                case 0xBA: return ";";
                case 0xBB: return "=";
                case 0xBC: return ",";
                case 0xBD: return "-";
                case 0xBE: return ".";
                case 0xBF: return "/";
                case 0xC0: return "`";
                case 0xDB: return "[";
                case 0xDC: return "\\";
                case 0xDD: return "]";
                case 0xDE: return "'";
                case 0xE2: return "\\";
            }
            return null;
        }

        // --------------------------------------------------------------------
        //  定时器：刷新坐标 + 按需重绘
        // --------------------------------------------------------------------
        private void OnTick(object sender, EventArgs e)
        {
            if (!Visible) return;

            if (showCoords)
            {
                Native.POINT p;
                if (Native.GetCursorPos(out p))
                {
                    if (p.X != cursorX || p.Y != cursorY)
                    {
                        cursorX = p.X;
                        cursorY = p.Y;
                        dirty = true;
                    }
                }
            }

            float now = Now;
            if (now < animUntil) dirty = true;      // 按压动效播放期间保持 50fps 刷新
            if (dirty || now >= nextExpiry)
            {
                dirty = false;
                Render();
            }
        }

        // --------------------------------------------------------------------
        //  绘制
        // --------------------------------------------------------------------
        private float S(float dip)
        {
            return dip * scale;
        }

        private void BuildFonts()
        {
            if (capFont != null) capFont.Dispose();
            if (smallFont != null) smallFont.Dispose();
            capFont = MakeFont(11.5f * scale, FontStyle.Bold);
            smallFont = MakeFont(9.2f * scale, FontStyle.Regular);
            logoFont = MakeFont(13f * scale, FontStyle.Bold);
        }

        private static Font MakeFont(float pt, FontStyle style)
        {
            try { return new Font("Microsoft YaHei UI", pt, style, GraphicsUnit.Point); }
            catch (Exception) { }
            try { return new Font("Microsoft YaHei", pt, style, GraphicsUnit.Point); }
            catch (Exception) { }
            return new Font(FontFamily.GenericSansSerif, pt, style, GraphicsUnit.Point);
        }

        private void Render()
        {
            if (!IsHandleCreated) return;

            int winW = (int)Math.Round(S(panelW + MARGIN * 2f));
            int winH = (int)Math.Round(S(PANEL_H + MARGIN * 2f));
            if (winW <= 0 || winH <= 0) return;

            winWpx = winW;
            winHpx = winH;
            if (winX == int.MinValue || winY == int.MinValue)
            {
                winX = Bounds.Left;
                winY = Bounds.Top;
            }

            // 复用同一张位图，避免每帧 new Bitmap / Graphics（拖拽时不再抖动）
            if (renderBmp == null || renderBmp.Width != winW || renderBmp.Height != winH)
            {
                if (renderG != null) { renderG.Dispose(); renderG = null; }
                if (renderBmp != null) { renderBmp.Dispose(); renderBmp = null; }
                renderBmp = new Bitmap(winW, winH, PixelFormat.Format32bppArgb);
                renderG = Graphics.FromImage(renderBmp);
            }

            Graphics g = renderG;
            g.ResetTransform();
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.TextRenderingHint = TextRenderingHint.AntiAlias;
            g.Clear(Color.Transparent);
            DrawAll(g);

            lastRenderAt = Now;
            PushLayered(renderBmp);
        }

        /// <summary>拖动时用：最多约 60fps 提交一次，鼠标高频事件会被合并，不会刷屏式闪烁</summary>
        private void RenderThrottled()
        {
            if (Now - lastRenderAt < 0.014f)
            {
                dirty = true;   // 交给 20ms 定时器补一次
                return;
            }
            dirty = false;
            Render();
        }

        private void PushLayered(Bitmap bmp)
        {
            int w = bmp.Width;
            int h = bmp.Height;

            BitmapData data = bmp.LockBits(new Rectangle(0, 0, w, h), ImageLockMode.ReadOnly,
                PixelFormat.Format32bppArgb);
            if (renderBuf == null || renderBuf.Length != w * h * 4) renderBuf = new byte[w * h * 4];
            byte[] buf = renderBuf;
            Marshal.Copy(data.Scan0, buf, 0, buf.Length);
            bmp.UnlockBits(data);

            // GDI+ 输出的是非预乘 Alpha，UpdateLayeredWindow 需要预乘
            for (int i = 0; i < buf.Length; i += 4)
            {
                int a = buf[i + 3];
                if (a == 0)
                {
                    buf[i] = 0; buf[i + 1] = 0; buf[i + 2] = 0;
                }
                else if (a != 255)
                {
                    buf[i] = (byte)(buf[i] * a / 255);
                    buf[i + 1] = (byte)(buf[i + 1] * a / 255);
                    buf[i + 2] = (byte)(buf[i + 2] * a / 255);
                }
            }

            // DIB 段一次性按最大尺寸分配，之后每帧只拷像素：缩放/拖动时不再反复 Create/Delete
            const int capW = 2048;
            const int capH = 512;
            if (renderDib == IntPtr.Zero)
            {
                IntPtr screenDc = Native.GetDC(IntPtr.Zero);
                renderMemDc = Native.CreateCompatibleDC(screenDc);

                Native.BITMAPINFO bmi = new Native.BITMAPINFO();
                bmi.bmiHeader.biSize = Marshal.SizeOf(typeof(Native.BITMAPINFOHEADER));
                bmi.bmiHeader.biWidth = capW;
                bmi.bmiHeader.biHeight = -capH;
                bmi.bmiHeader.biPlanes = 1;
                bmi.bmiHeader.biBitCount = 32;
                bmi.bmiHeader.biCompression = 0;

                renderDib = Native.CreateDIBSection(screenDc, ref bmi, 0, out renderBits, IntPtr.Zero, 0);
                Native.ReleaseDC(IntPtr.Zero, screenDc);

                if (renderDib == IntPtr.Zero)
                {
                    Native.DeleteDC(renderMemDc);
                    renderMemDc = IntPtr.Zero;
                    return;
                }
                Native.SelectObject(renderMemDc, renderDib);
                renderDibW = capW;
                renderDibH = capH;
            }

            if (w > renderDibW || h > renderDibH) return;

            // 按行拷入（DIB 的行宽固定为 capW，窗口尺寸小于它时右侧多余像素不参与合成）
            for (int y = 0; y < h; y++)
            {
                Marshal.Copy(buf, y * w * 4, new IntPtr(renderBits.ToInt64() + (long)y * renderDibW * 4), w * 4);
            }

            Native.POINT src = new Native.POINT();
            Native.SIZE size = new Native.SIZE();
            size.cx = w;
            size.cy = h;
            Native.POINT dst = new Native.POINT();
            dst.X = winX;
            dst.Y = winY;

            Native.BLENDFUNCTION blend = new Native.BLENDFUNCTION();
            blend.BlendOp = 0;
            blend.BlendFlags = 0;
            blend.SourceConstantAlpha = 255;
            blend.AlphaFormat = 1;

            Native.UpdateLayeredWindow(Handle, IntPtr.Zero, ref dst, ref size, renderMemDc, ref src,
                0, ref blend, Native.ULW_ALPHA);
            if (DebugLog)
            {
                Log(string.Format("ULW size={0}x{1} dst={2},{3}", w, h, dst.X, dst.Y));
            }
        }

        private static GraphicsPath RoundRect(RectangleF r, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            float d = radius * 2f;
            if (d > r.Width) d = r.Width;
            if (d > r.Height) d = r.Height;
            if (d <= 0.5f)
            {
                path.AddRectangle(r);
                return path;
            }
            path.AddArc(r.Left, r.Top, d, d, 180f, 90f);
            path.AddArc(r.Right - d, r.Top, d, d, 270f, 90f);
            path.AddArc(r.Right - d, r.Bottom - d, d, d, 0f, 90f);
            path.AddArc(r.Left, r.Bottom - d, d, d, 90f, 90f);
            path.CloseFigure();
            return path;
        }

        private static readonly StringFormat CenterFmt = MakeCenterFormat();
        private static readonly StringFormat RightFmt = MakeRightFormat();
        private static readonly StringFormat LeftFmt = MakeLeftFormat();

        private static StringFormat MakeCenterFormat()
        {
            StringFormat f = new StringFormat();
            f.Alignment = StringAlignment.Center;
            f.LineAlignment = StringAlignment.Center;
            f.FormatFlags = StringFormatFlags.NoWrap;
            return f;
        }

        private static StringFormat MakeRightFormat()
        {
            StringFormat f = new StringFormat();
            f.Alignment = StringAlignment.Far;
            f.LineAlignment = StringAlignment.Center;
            f.FormatFlags = StringFormatFlags.NoWrap;
            return f;
        }

        private static StringFormat MakeLeftFormat()
        {
            StringFormat f = new StringFormat();
            f.Alignment = StringAlignment.Near;
            f.LineAlignment = StringAlignment.Center;
            f.FormatFlags = StringFormatFlags.NoWrap;
            return f;
        }

        /// <summary>左侧徽标：蓝色圆角块 + 键盘图案</summary>
        private void DrawLogo(Graphics g, float x, float y, float h)
        {
            float size = S(34f);
            RectangleF r = new RectangleF(x, y + (h - size) / 2f, size, size);

            using (GraphicsPath p = RoundRect(r, S(10f)))
            {
                using (LinearGradientBrush br = new LinearGradientBrush(
                    new PointF(r.Left, r.Top), new PointF(r.Left, r.Bottom), CapKeyTop, CapKeyBottom))
                {
                    g.FillPath(br, p);
                }
                using (Pen pen = new Pen(Color.FromArgb(95, 255, 255, 255), S(1f)))
                {
                    g.DrawPath(pen, p);
                }
            }

            float pw = size * 0.68f;
            float ph = size * 0.42f;
            RectangleF plate = new RectangleF(r.Left + (size - pw) / 2f, r.Top + (size - ph) / 2f, pw, ph);
            using (GraphicsPath pp = RoundRect(plate, S(4f)))
            using (SolidBrush pb = new SolidBrush(Color.FromArgb(242, 255, 255, 255)))
            {
                g.FillPath(pb, pp);
            }

            Color dot = CapKeyBottom;
            float dw = pw * 0.16f;
            float dh = ph * 0.26f;
            float gap = pw * 0.075f;
            for (int i = 0; i < 4; i++)
            {
                RectangleF d = new RectangleF(plate.Left + pw * 0.09f + i * (dw + gap),
                    plate.Top + ph * 0.14f, dw, dh);
                using (GraphicsPath dp = RoundRect(d, S(1.5f)))
                using (SolidBrush db = new SolidBrush(dot))
                {
                    g.FillPath(db, dp);
                }
            }

            RectangleF bar = new RectangleF(plate.Left + pw * 0.27f, plate.Top + ph * 0.60f, pw * 0.46f, dh);
            using (GraphicsPath bp = RoundRect(bar, S(1.5f)))
            using (SolidBrush bb = new SolidBrush(dot))
            {
                g.FillPath(bb, bp);
            }
        }

        /// <summary>背景样式一：细网格</summary>
        private void DrawGridPattern(Graphics g, RectangleF panel)
        {
            float step = S(11f);
            using (Pen p = new Pen(Color.FromArgb(16, 255, 255, 255), S(1f)))
            {
                for (float x = panel.Left + step; x < panel.Right; x += step)
                {
                    g.DrawLine(p, x, panel.Top, x, panel.Bottom);
                }
                for (float y = panel.Top + step; y < panel.Bottom; y += step)
                {
                    g.DrawLine(p, panel.Left, y, panel.Right, y);
                }
            }
        }

        /// <summary>背景样式二：光晕 + 斜向流光</summary>
        private void DrawSheenPattern(Graphics g, RectangleF panel)
        {
            for (int i = 6; i >= 1; i--)
            {
                float rr = S(26f) * i;
                RectangleF e = new RectangleF(panel.Left - rr * 0.55f, panel.Top - rr * 0.75f,
                    rr * 1.9f, rr * 1.5f);
                using (GraphicsPath gp = new GraphicsPath())
                {
                    gp.AddEllipse(e);
                    using (SolidBrush b = new SolidBrush(Color.FromArgb(10, 92, 145, 255)))
                    {
                        g.FillPath(b, gp);
                    }
                }
            }

            using (LinearGradientBrush b = new LinearGradientBrush(
                new PointF(panel.Left, panel.Bottom), new PointF(panel.Right, panel.Top),
                Color.FromArgb(0, 255, 255, 255), Color.FromArgb(0, 255, 255, 255)))
            {
                ColorBlend cb = new ColorBlend();
                cb.Colors = new Color[]
                {
                    Color.FromArgb(0, 255, 255, 255),
                    Color.FromArgb(24, 255, 255, 255),
                    Color.FromArgb(0, 255, 255, 255)
                };
                cb.Positions = new float[] { 0f, 0.5f, 1f };
                b.InterpolationColors = cb;
                g.FillRectangle(b, panel);
            }
        }

        /// <summary>背景样式四：点阵星光（细密亮点 + 少量十字星芒）</summary>
        private void DrawDotPattern(Graphics g, RectangleF panel)
        {
            float step = S(9f);
            int cols = (int)Math.Ceiling(panel.Width / step) + 1;
            int rows = (int)Math.Ceiling(panel.Height / step) + 1;
            for (int j = 0; j < rows; j++)
            {
                for (int i = 0; i < cols; i++)
                {
                    int h = (i * 37 + j * 71) % 11;
                    if (h > 5) continue;                        // 疏密不均，避免像规则网
                    float x = panel.Left + i * step + (j % 2 == 0 ? 0f : step * 0.5f);
                    float y = panel.Top + j * step;
                    float r = h == 0 ? S(1.9f) : S(1.1f);
                    int a = h == 0 ? 64 : 28;
                    using (SolidBrush b = new SolidBrush(Color.FromArgb(a, 195, 216, 255)))
                    {
                        g.FillEllipse(b, x - r, y - r, r * 2f, r * 2f);
                    }
                    if (h == 0)
                    {
                        using (Pen p = new Pen(Color.FromArgb(36, 214, 232, 255), S(1f)))
                        {
                            float len = S(4.2f);
                            g.DrawLine(p, x - len, y, x + len, y);
                            g.DrawLine(p, x, y - len, x, y + len);
                        }
                    }
                }
            }
        }

        /// <summary>背景样式五：45° 斜向条纹</summary>
        private void DrawStripePattern(Graphics g, RectangleF panel)
        {
            float step = S(13f);
            using (Pen p = new Pen(Color.FromArgb(18, 255, 255, 255), S(1.6f)))
            {
                for (float x = panel.Left - panel.Height; x < panel.Right; x += step)
                {
                    g.DrawLine(p, x, panel.Bottom, x + panel.Height, panel.Top);
                }
            }
            // 两条更宽的淡蓝光带，打断条规整感
            using (Pen p = new Pen(Color.FromArgb(14, 120, 175, 255), S(22f)))
            {
                p.LineJoin = LineJoin.Round;
                g.DrawLine(p, panel.Left + S(40f), panel.Bottom, panel.Left + S(40f) + panel.Height, panel.Top);
                g.DrawLine(p, panel.Left + S(210f), panel.Bottom, panel.Left + S(210f) + panel.Height, panel.Top);
            }
        }

        /// <summary>背景样式六：六边形网格</summary>
        private void DrawHexPattern(Graphics g, RectangleF panel)
        {
            float r = S(8.5f);
            float colStep = r * 1.5f;
            float rowStep = r * 1.7320508f;
            using (Pen p = new Pen(Color.FromArgb(15, 150, 190, 255), S(1f)))
            {
                int col = 0;
                for (float cx = panel.Left - r; cx < panel.Right + r; cx += colStep, col++)
                {
                    float yOff = (col % 2 == 0) ? 0f : rowStep * 0.5f;
                    for (float cy = panel.Top - r + yOff; cy < panel.Bottom + r; cy += rowStep)
                    {
                        g.DrawPolygon(p, HexPoints(cx, cy, r));
                    }
                }
            }
        }

        private static PointF[] HexPoints(float cx, float cy, float r)
        {
            PointF[] pts = new PointF[6];
            for (int k = 0; k < 6; k++)
            {
                double ang = Math.PI / 3.0 * k;
                pts[k] = new PointF(cx + r * (float)Math.Cos(ang), cy + r * (float)Math.Sin(ang));
            }
            return pts;
        }

        /// <summary>背景样式七：CRT 扫描线</summary>
        private void DrawScanlinePattern(Graphics g, RectangleF panel)
        {
            float step = S(2.8f);
            using (Pen p = new Pen(Color.FromArgb(30, 0, 0, 0), S(1f)))
            {
                for (float y = panel.Top + step; y < panel.Bottom; y += step)
                {
                    g.DrawLine(p, panel.Left, y, panel.Right, y);
                }
            }
            using (LinearGradientBrush b = new LinearGradientBrush(
                new PointF(panel.Left, panel.Top), new PointF(panel.Left, panel.Bottom),
                Color.FromArgb(28, 70, 130, 255), Color.FromArgb(0, 70, 130, 255)))
            {
                g.FillRectangle(b, panel);
            }
        }

        /// <summary>背景样式八：极光（几团柔和的彩色光斑）</summary>
        private void DrawAuroraPattern(Graphics g, RectangleF panel)
        {
            AuroraBlob(g, panel, 0.20f, 0.64f, 0.34f, Color.FromArgb(66, 60, 190, 255));
            AuroraBlob(g, panel, 0.52f, 0.28f, 0.30f, Color.FromArgb(54, 150, 95, 255));
            AuroraBlob(g, panel, 0.88f, 0.76f, 0.24f, Color.FromArgb(50, 195, 110, 240));
        }

        private void AuroraBlob(Graphics g, RectangleF panel, float fx, float fy, float fr, Color c)
        {
            float rx = panel.Width * fr;
            float ry = panel.Height * fr * 1.3f;
            RectangleF e = new RectangleF(panel.Left + panel.Width * fx - rx,
                panel.Top + panel.Height * fy - ry, rx * 2f, ry * 2f);
            using (GraphicsPath gp = new GraphicsPath())
            {
                gp.AddEllipse(e);
                using (PathGradientBrush b = new PathGradientBrush(gp))
                {
                    b.CenterColor = c;
                    b.SurroundColors = new Color[] { Color.FromArgb(0, c.R, c.G, c.B) };
                    b.CenterPoint = new PointF(panel.Left + panel.Width * fx, panel.Top + panel.Height * fy);
                    b.FocusScales = new PointF(0.24f, 0.24f);
                    g.FillPath(b, gp);
                }
            }
        }

        /// <summary>背景样式三：用户自选图片（等比铺满 + 暗化以保可读性）</summary>
        private void DrawImageBg(Graphics g, RectangleF panel)
        {
            if (bgImage == null) return;

            // 等比铺满（cover）
            float sc = Math.Max(panel.Width / bgImage.Width, panel.Height / bgImage.Height);
            float dw = bgImage.Width * sc;
            float dh = bgImage.Height * sc;
            RectangleF dst = new RectangleF(panel.Left + (panel.Width - dw) / 2f,
                panel.Top + (panel.Height - dh) / 2f, dw, dh);

            g.InterpolationMode = InterpolationMode.HighQualityBicubic;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.DrawImage(bgImage, dst);
            g.InterpolationMode = InterpolationMode.Default;
            g.PixelOffsetMode = PixelOffsetMode.Default;

            // 上方暗色遮罩，保证文字与键帽对比度
            using (LinearGradientBrush b = new LinearGradientBrush(
                new PointF(panel.Left, panel.Top), new PointF(panel.Left, panel.Bottom),
                Color.FromArgb(150, 8, 12, 20), Color.FromArgb(196, 8, 12, 20)))
            {
                g.FillRectangle(b, panel);
            }
        }

        /// <summary>键帽样式</summary>
        private enum CapStyle { Idle, Key, Mouse, Ghost }

        // ----------------------------------------------------------------
        //  按压动效：压下 0.10s → 回弹 0.24s，同时有一圈扩散波纹
        // ----------------------------------------------------------------
        private const float PRESS_IN = 0.08f;
        private const float PRESS_HOLD = 0.08f;    // 压下保持（配合按键真正按住的时长）
        private const float PRESS_BACK = 0.20f;
        private const float FX_TOTAL = 0.55f;

        /// <summary>返回 0~1 的“压下程度”：1 表示完全压到底</summary>
        private float PressSquash(float age)
        {
            if (age < 0f) return 0f;
            if (age < PRESS_IN) return age / PRESS_IN;          // 快速压下
            if (age < PRESS_IN + PRESS_HOLD) return 1f;         // 压到底
            float t = (age - PRESS_IN - PRESS_HOLD) / PRESS_BACK;
            if (t >= 1f) return 0f;
            float e = 1f - t;                                    // 缓出回弹
            return e * e * e;
        }

        /// <summary>键帽压下去：略微缩小并下沉，像被手指压了一下</summary>
        private RectangleF SquashRect(RectangleF r, float k)
        {
            if (k <= 0f) return r;
            float dx = r.Width * 0.022f * k;
            float dy = r.Height * 0.075f * k;
            return new RectangleF(r.X + dx, r.Y + dy * 1.5f, r.Width - dx * 2f, r.Height - dy);
        }

        /// <summary>撞击瞬间的亮度闪光（0.22s 内衰减）</summary>
        private void DrawPressFlash(Graphics g, RectangleF r, float age)
        {
            if (age < 0f || age > 0.22f) return;
            float k = 1f - age / 0.22f;
            int a = (int)(80 * k * k);
            if (a <= 0) return;
            using (GraphicsPath gp = RoundRect(r, S(7f)))
            using (SolidBrush b = new SolidBrush(Color.FromArgb(a, 255, 255, 255)))
            {
                g.FillPath(b, gp);
            }
        }

        /// <summary>鼠标键帽（带按压动效）</summary>
        private void DrawMouseCap(Graphics g, RectangleF r0, string text, bool down, float pressAt, float now)
        {
            float age = pressAt < 0f ? 99f : now - pressAt;

            if (down || age < 0.4f) DrawPressHalo(g, r0, age, down, CapMouseBottom);
            RectangleF rp = SquashRect(r0, PressSquash(age));
            DrawCap(g, rp, text, down ? CapStyle.Mouse : CapStyle.Idle, capFont);
            DrawPressFlash(g, rp, age);
            if (down || age < FX_TOTAL) DrawClickRipple(g, r0, age);
        }


        /// <summary>写实剪影：真人比例的人形，逆光站在被按下的键右侧，伸手按住键帽；没按键时完全不出现</summary>
        private void DrawPersonPressing(Graphics g, RectangleF cap, float h, float age, float rightLimit)
        {
            if (age < -0.03f || age > 0.58f) return;

            float alpha = 1f;
            if (age < 0.06f) alpha = Math.Max(0f, (age + 0.03f) / 0.09f);
            else if (age > 0.46f) alpha = Math.Max(0f, (0.58f - age) / 0.12f);
            if (alpha <= 0.02f) return;

            float k = Math.Max(0f, Math.Min(1f, age / 0.46f));
            float s = (float)Math.Sin(Math.PI * k);

            float bottom = cap.Bottom - S(0.6f);
            float cx = cap.Right + h * 0.290f;
            float need = h * 0.290f + h * 0.130f;                 // 右半身最宽处，越界就往左收
            if (cx + need > rightLimit) cx = rightLimit - need;

            float yFoot = bottom - h * 0.038f;
            float yKnee = bottom - h * 0.275f;
            float yHip = bottom - h * 0.520f;
            float yWaist = bottom - h * 0.630f;
            float yChest = bottom - h * 0.735f;
            float ySh = bottom - h * 0.818f;
            float yNeck = bottom - h * 0.868f;
            float headRx = h * 0.0655f;
            float headRy = h * 0.0745f;
            float headCy = bottom - h * 0.930f;

            Color ink = Color.FromArgb((int)(246 * alpha), 7, 10, 19);
            Color inkBack = Color.FromArgb((int)(176 * alpha), 7, 10, 19);

            // 逆光：先在身后铺一层很淡的冷光，近黑剪影才有轮廓，不会糊成一块
            using (GraphicsPath gp = new GraphicsPath())
            {
                gp.AddEllipse(cx - h * 0.420f, bottom - h * 1.010f, h * 0.840f, h * 0.940f);
                using (PathGradientBrush pb = new PathGradientBrush(gp))
                {
                    pb.CenterPoint = new PointF(cx, bottom - h * 0.620f);
                    pb.CenterColor = Color.FromArgb((int)(44 * alpha), 190, 214, 255);
                    pb.SurroundColors = new Color[] { Color.FromArgb(0, 190, 214, 255) };
                    g.FillPath(pb, gp);
                }
            }

            using (SolidBrush bInk = new SolidBrush(ink))
            using (SolidBrush bBack = new SolidBrush(inkBack))
            {
                // 后侧腿 + 后侧鞋（压色淡一点，拉出前后层次）
                DrawStroke(g, new PointF(cx + h * 0.048f, yHip), new PointF(cx + h * 0.056f, yKnee), inkBack, h * 0.072f);
                DrawStroke(g, new PointF(cx + h * 0.056f, yKnee), new PointF(cx + h * 0.052f, yFoot), inkBack, h * 0.050f);
                DrawFoot(g, bBack, cx + h * 0.052f, yFoot, bottom, h);

                // 后侧手臂：贴身后垂，肘微弯，手到胯部
                DrawStroke(g, new PointF(cx + h * 0.114f, ySh + h * 0.022f), new PointF(cx + h * 0.126f, yWaist - h * 0.012f), inkBack, h * 0.043f);
                DrawStroke(g, new PointF(cx + h * 0.126f, yWaist - h * 0.012f), new PointF(cx + h * 0.116f, yHip + h * 0.030f), inkBack, h * 0.035f);
                g.FillEllipse(bBack, cx + h * 0.116f - h * 0.025f, yHip + h * 0.030f - h * 0.022f, h * 0.050f, h * 0.047f);

                // 躯干：肩—胸—腰—胯的轮廓，肩比腰宽，胯再放开一点；肩线基本平，别鼓出驼峰
                using (GraphicsPath tp = new GraphicsPath())
                {
                    tp.AddLine(cx - h * 0.128f, ySh + h * 0.004f, cx - h * 0.110f, yChest);
                    tp.AddLine(cx - h * 0.110f, yChest, cx - h * 0.078f, yWaist);
                    tp.AddLine(cx - h * 0.078f, yWaist, cx - h * 0.094f, yHip + h * 0.008f);
                    tp.AddLine(cx - h * 0.094f, yHip + h * 0.008f, cx + h * 0.094f, yHip + h * 0.008f);
                    tp.AddLine(cx + h * 0.094f, yHip + h * 0.008f, cx + h * 0.078f, yWaist);
                    tp.AddLine(cx + h * 0.078f, yWaist, cx + h * 0.110f, yChest);
                    tp.AddLine(cx + h * 0.110f, yChest, cx + h * 0.128f, ySh + h * 0.004f);
                    tp.AddLine(cx + h * 0.128f, ySh + h * 0.004f, cx - h * 0.128f, ySh + h * 0.004f);
                    g.FillPath(bInk, tp);
                    g.FillEllipse(bInk, cx - h * 0.144f, ySh - h * 0.022f, h * 0.050f, h * 0.050f);
                    g.FillEllipse(bInk, cx + h * 0.094f, ySh - h * 0.022f, h * 0.050f, h * 0.050f);
                }

                // 前侧腿：站得更实的那条
                DrawStroke(g, new PointF(cx - h * 0.052f, yHip + h * 0.008f), new PointF(cx - h * 0.062f, yKnee), ink, h * 0.078f);
                DrawStroke(g, new PointF(cx - h * 0.062f, yKnee), new PointF(cx - h * 0.066f, yFoot), ink, h * 0.052f);
                DrawFoot(g, bInk, cx - h * 0.066f, yFoot, bottom, h);

                // 脖子
                DrawStroke(g, new PointF(cx + h * 0.006f, yNeck + h * 0.006f), new PointF(cx - h * 0.004f, ySh + h * 0.024f), ink, h * 0.042f);

                // 头：竖椭圆 + 朝键那一侧的鼻尖，干净的剪影轮廓
                g.FillEllipse(bInk, cx - headRx, headCy - headRy, headRx * 2f, headRy * 2f);
                g.FillEllipse(bInk, cx - headRx * 0.98f, headCy + headRy * 0.02f, headRx * 0.42f, headRy * 0.30f);

                // 前侧手臂：肩 → 肘（贴身后）→ 前臂斜着伸到键帽上，压下时再往里、往下沉
                PointF sh = new PointF(cx - h * 0.118f, ySh + h * 0.020f);
                PointF el = new PointF(cap.Right + h * 0.140f, bottom - h * 0.575f + h * 0.010f * s);
                float handX = cap.Right - cap.Width * 0.17f - h * 0.012f * s;
                float handY = cap.Top + cap.Height * 0.42f + h * 0.022f * s;
                DrawStroke(g, sh, el, ink, h * 0.047f);
                DrawStroke(g, el, new PointF(handX, handY), ink, h * 0.039f);
                g.FillEllipse(bInk, handX - h * 0.030f, handY - h * 0.024f, h * 0.062f, h * 0.046f);
                g.FillEllipse(bInk, handX - h * 0.032f, handY + h * 0.012f, h * 0.058f, h * 0.028f);
            }
        }

        /// <summary>一只朝前的鞋：从脚踝延伸出去的楔形，底部落在同一根地平线上</summary>
        private void DrawFoot(Graphics g, SolidBrush b, float ankleX, float yFoot, float bottom, float h)
        {
            using (GraphicsPath fp = new GraphicsPath())
            {
                fp.AddLine(ankleX + h * 0.016f, yFoot - h * 0.018f, ankleX - h * 0.082f, bottom - h * 0.040f);
                fp.AddLine(ankleX - h * 0.082f, bottom - h * 0.040f, ankleX - h * 0.076f, bottom - h * 0.002f);
                fp.AddLine(ankleX - h * 0.076f, bottom - h * 0.002f, ankleX + h * 0.018f, bottom - h * 0.002f);
                g.FillPath(b, fp);
            }
        }

        /// <summary>一段实心粗线，圆头收尾，用来拼剪影的四肢</summary>
        private void DrawStroke(Graphics g, PointF from, PointF to, Color c, float width)
        {
            using (Pen pen = new Pen(c, width))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                g.DrawLine(pen, from, to);
            }
        }




        /// <summary>一根胳膊：粗线 + 圆头 + 末端小手</summary>
        private void DrawLimb(Graphics g, PointF from, PointF to, Color skin, float thickness)
        {
            using (Pen pen = new Pen(skin, thickness))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                g.DrawLine(pen, from, to);
            }
            float hr = thickness * 1.15f;
            using (SolidBrush b = new SolidBrush(skin))
            {
                g.FillEllipse(b, to.X - hr, to.Y - hr, hr * 2f, hr * 2f);
            }
        }

        /// <summary>画在键帽后面的光晕（按下期间亮，松开淡出）</summary>
        private void DrawPressHalo(Graphics g, RectangleF r, float age, bool down, Color tint)
        {
            float life = down ? 1f : Math.Max(0f, 1f - age / 0.4f);
            if (life <= 0f) return;
            int a = (int)(15 * life);
            for (int i = 6; i >= 1; i--)
            {
                float e = S(2.4f) * i;
                using (GraphicsPath gp = RoundRect(RectangleF.Inflate(r, e, e), S(7f) + e))
                using (SolidBrush b = new SolidBrush(Color.FromArgb(a, tint)))
                {
                    g.FillPath(b, gp);
                }
            }
        }

        /// <summary>点击波纹：一圈从键帽边缘向外扩散的圆角描边</summary>
        private void DrawClickRipple(Graphics g, RectangleF r, float age)
        {
            if (age < 0f || age > FX_TOTAL) return;
            float k = age / FX_TOTAL;
            float e = S(2f) + r.Height * 0.5f * k;
            int a = (int)(60 * (1f - k));
            if (a <= 0) return;
            using (GraphicsPath gp = RoundRect(RectangleF.Inflate(r, e, e), S(7f) + e))
            using (Pen pen = new Pen(Color.FromArgb(a, 150, 200, 255), S(1.2f)))
            {
                g.DrawPath(pen, gp);
            }
        }

        private void DrawCap(Graphics g, RectangleF r, string text, CapStyle style, Font font)
        {
            Color top, bottom, textColor, edge;

            switch (style)
            {
                case CapStyle.Key:
                    top = CapKeyTop; bottom = CapKeyBottom; textColor = CapKeyText; edge = CapKeyEdge;
                    break;
                case CapStyle.Mouse:
                    top = CapMouseTop; bottom = CapMouseBottom; textColor = CapMouseText; edge = CapMouseEdge;
                    break;
                case CapStyle.Ghost:
                    top = CapIdleTop; bottom = CapIdleBottom; textColor = DimText; edge = CapIdleEdge;
                    break;
                default:
                    top = CapIdleTop; bottom = CapIdleBottom; textColor = CapIdleText; edge = CapIdleEdge;
                    break;
            }

            float radius = S(7f);

            using (GraphicsPath path = RoundRect(r, radius))
            {
                if (style == CapStyle.Key || style == CapStyle.Mouse)
                {
                    RectangleF glow = RectangleF.Inflate(r, S(2.5f), S(2.5f));
                    using (GraphicsPath gp = RoundRect(glow, radius + S(1.5f)))
                    using (SolidBrush gb = new SolidBrush(Color.FromArgb(style == CapStyle.Key ? 58 : 62, top)))
                    {
                        g.FillPath(gb, gp);
                    }
                }

                using (LinearGradientBrush brush = new LinearGradientBrush(
                    new PointF(r.Left, r.Top), new PointF(r.Left, r.Bottom), top, bottom))
                {
                    g.FillPath(brush, path);
                }

                using (Pen pen = new Pen(edge, S(1f)))
                {
                    g.DrawPath(pen, path);
                }

                if (style == CapStyle.Key || style == CapStyle.Mouse)
                {
                    // 顶部高光，做出轻微立体感
                    using (Pen hp = new Pen(Color.FromArgb(90, 255, 255, 255), S(1f)))
                    {
                        g.DrawLine(hp, r.Left + S(3f), r.Top + S(1.2f), r.Right - S(3f), r.Top + S(1.2f));
                    }
                }

                using (SolidBrush tb = new SolidBrush(textColor))
                {
                    g.DrawString(text, font, tb, r, CenterFmt);
                }
            }
        }

        /// <summary>按可用宽度截断文本，放不下时末尾补省略号</summary>
        private string FitText(Graphics g, string text, float maxWidth)
        {
            if (text.Length == 0) return text;
            SizeF sz = g.MeasureString(text, smallFont);
            if (sz.Width <= maxWidth) return text;

            string t = text;
            while (t.Length > 0)
            {
                t = t.Substring(0, t.Length - 1);
                SizeF s2 = g.MeasureString(t + "…", smallFont);
                if (s2.Width <= maxWidth) return t + "…";
            }
            return "";
        }

        private float MeasureCapWidth(Graphics g, string text)        {
            SizeF sz = g.MeasureString(text, capFont, new PointF(0f, 0f), StringFormat.GenericTypographic);
            float w = sz.Width + S(22f);
            if (w < S(30f)) w = S(30f);
            return w;
        }

        private void DrawAll(Graphics g)
        {
            RectangleF panel = new RectangleF(S(MARGIN), S(MARGIN), S(panelW), S(PANEL_H));

            // ---- 外发光 / 投影 ----
            for (int i = 8; i >= 1; i--)
            {
                float e = i * S(1.7f);
                RectangleF r = new RectangleF(panel.X - e, panel.Y - e + S(1.5f),
                    panel.Width + e * 2f, panel.Height + e * 2f);
                using (GraphicsPath p = RoundRect(r, S(14f) + e * 0.9f))
                using (SolidBrush b = new SolidBrush(Color.FromArgb(8, 0, 0, 0)))
                {
                    g.FillPath(b, p);
                }
            }

            // ---- 面板主体 ----
            using (GraphicsPath path = RoundRect(panel, S(14f)))
            {
                using (LinearGradientBrush brush = new LinearGradientBrush(
                    new PointF(panel.Left, panel.Top), new PointF(panel.Left, panel.Bottom),
                    PanelTop, PanelBottom))
                {
                    g.FillPath(brush, path);
                }

                GraphicsState bgState = g.Save();
                g.SetClip(path, CombineMode.Replace);
                if (bgStyle == 1) DrawGridPattern(g, panel);
                else if (bgStyle == 2) DrawSheenPattern(g, panel);
                else if (bgStyle == 3) DrawImageBg(g, panel);
                else if (bgStyle == 4) DrawDotPattern(g, panel);
                else if (bgStyle == 5) DrawStripePattern(g, panel);
                else if (bgStyle == 6) DrawHexPattern(g, panel);
                else if (bgStyle == 7) DrawScanlinePattern(g, panel);
                else if (bgStyle == 8) DrawAuroraPattern(g, panel);
                g.Restore(bgState);

                using (Pen pen = new Pen(PanelEdge, S(1f)))
                {
                    g.DrawPath(pen, path);
                }
            }

            // ---- 内容布局 ----
            float capH = S(CAP_H);
            float row1Top = panel.Top + S(PAD_Y);
            float row2Top = row1Top + capH + S(ROW_GAP);
            float left = panel.Left + S(PAD_X);
            float right = panel.Right - S(PAD_X);

            float mCapW = S(38f);
            float mGap = S(7f);
            float wheelW = S(26f);
            float wheelGap = S(6f);
            float mouseBlockW = mCapW * 3f + mGap * 2f;
            float wheelBlockW = wheelW * 2f + wheelGap;
            float mouseTotal = mouseBlockW + S(10f) + wheelBlockW;
            float mouseLeft = right - mouseTotal;

            // 分隔线
            float dividerX = mouseLeft - S(10f);
            using (Pen dp = new Pen(DividerColor, S(1f)))
            {
                g.DrawLine(dp, dividerX, row1Top + S(2f), dividerX, row1Top + capH - S(2f));
            }

            float keysRight = dividerX - S(8f);

            // ---- 左侧徽标 ----
            float logoW = S(34f);
            DrawLogo(g, left, row1Top, capH);

            float keysLeft = left + logoW + S(11f);

            // ---- 键盘按键 ----
            float now = Now;
            keys.RemoveAll(delegate(KeyItem k) { return !k.Down && k.Until <= now; });

            List<KeyItem> shown = new List<KeyItem>();
            for (int i = 0; i < keys.Count; i++)
            {
                if (keys[i].Down || keys[i].Until > now) shown.Add(keys[i]);
            }

            float gap = S(6f);
            int n = shown.Count;
            float[] widths = new float[n];
            for (int i = 0; i < n; i++) widths[i] = MeasureCapWidth(g, shown[i].Label);

            float avail = keysRight - keysLeft;
            int fit = n;
            float totalW = SumWidths(widths, 0, fit, gap);
            float moreW = S(40f);
            while (fit > 0 && (totalW > avail || (fit < n && totalW + gap + moreW > avail)))
            {
                fit--;
                totalW = SumWidths(widths, 0, fit, gap);
            }

            float x = keysLeft;
            RectangleF fxCap = RectangleF.Empty;   // 最近按下的那个键帽
            float fxAge = 99f;
            for (int i = 0; i < fit; i++)
            {
                RectangleF r0 = new RectangleF(x, row1Top, widths[i], capH);
                float age = shown[i].PressAt < 0f ? 99f : now - shown[i].PressAt;
                bool down = shown[i].Down;

                if (age >= 0f && age < fxAge && age < 0.58f) { fxAge = age; fxCap = r0; }

                if (down || age < 0.4f) DrawPressHalo(g, r0, age, down, CapKeyBottom);
                RectangleF rp = SquashRect(r0, PressSquash(age));
                DrawCap(g, rp, shown[i].Label, down ? CapStyle.Key : CapStyle.Idle, capFont);
                DrawPressFlash(g, rp, age);
                if (down || age < FX_TOTAL) DrawClickRipple(g, r0, age);

                x += widths[i] + gap;
            }
            if (fit < n)
            {
                int more = n - fit;
                RectangleF r = new RectangleF(x, row1Top, moreW - gap, capH);
                if (r.Right <= keysRight + S(1f))
                {
                    DrawCap(g, r, "+" + more, CapStyle.Ghost, capFont);
                }
            }

            // 没有任何按键时给出提示
            if (n == 0 && history.Count == 0)
            {
                RectangleF hintRect = new RectangleF(keysLeft, row1Top, S(220f), capH);
                using (SolidBrush b = new SolidBrush(HintText))
                {
                    g.DrawString("按下键盘或鼠标开始显示", smallFont, b, hintRect, LeftFmt);
                }
            }

            // ---- 鼠标三键 ----
            float mx = mouseLeft;
            RectangleF mrL = new RectangleF(mx, row1Top, mCapW, capH);
            DrawMouseCap(g, mrL, "左", mbLeft, mbLeftAt, now);
            mx += mCapW + mGap;
            RectangleF mrM = new RectangleF(mx, row1Top, mCapW, capH);
            DrawMouseCap(g, mrM, "中", mbMiddle, mbMiddleAt, now);
            mx += mCapW + mGap;
            RectangleF mrR = new RectangleF(mx, row1Top, mCapW, capH);
            DrawMouseCap(g, mrR, "右", mbRight, mbRightAt, now);
            if (mbLeftAt >= 0f && now - mbLeftAt < fxAge && now - mbLeftAt < 0.58f) { fxAge = now - mbLeftAt; fxCap = mrL; }
            if (mbMiddleAt >= 0f && now - mbMiddleAt < fxAge && now - mbMiddleAt < 0.58f) { fxAge = now - mbMiddleAt; fxCap = mrM; }
            if (mbRightAt >= 0f && now - mbRightAt < fxAge && now - mbRightAt < 0.58f) { fxAge = now - mbRightAt; fxCap = mrR; }

            // ---- 滚轮 ----
            float wx = mouseLeft + mouseBlockW + S(10f);
            bool wheelUp = (now < wheelUntil && wheelDir > 0);
            bool wheelDown = (now < wheelUntil && wheelDir < 0);
            DrawCap(g, new RectangleF(wx, row1Top, wheelW, capH), "↑",
                wheelUp ? CapStyle.Mouse : CapStyle.Ghost, capFont);
            wx += wheelW + wheelGap;
            DrawCap(g, new RectangleF(wx, row1Top, wheelW, capH), "↓",
                wheelDown ? CapStyle.Mouse : CapStyle.Ghost, capFont);
            // ---- 人物/剪影：按用户要求全部关闭，面板上不出现任何角色，只留键帽本身的按压反馈 ----
            // if (fxAge < 0.58f && fxCap.Width > 0f) DrawPersonPressing(g, fxCap, capH * 1.18f, fxAge, keysRight);   // 想恢复就删掉这行的 // 

            // ---- 第二行：快捷键历史 ----
            float histRight = mouseLeft - S(12f);
            string hist = "";
            for (int i = 0; i < history.Count; i++)
            {
                if (i > 0) hist += "   ·   ";
                hist += history[i];
            }

            if (editMode)
            {
                RectangleF hr = new RectangleF(left, row2Top, histRight - left, S(ROW2_H));
                string tip = FitText(g, "编辑模式：拖动移动 · 右下角 / 滚轮缩放", hr.Width);
                using (SolidBrush b = new SolidBrush(Color.FromArgb(235, 154, 190, 255)))
                {
                    g.DrawString(tip, smallFont, b, hr, LeftFmt);
                }
            }
            else if (hist.Length > 0)
            {
                RectangleF hr = new RectangleF(left, row2Top, histRight - left, S(ROW2_H));
                hist = FitText(g, hist, hr.Width);
                using (SolidBrush b = new SolidBrush(DimText))
                {
                    g.DrawString(hist, smallFont, b, hr, LeftFmt);
                }
            }
            else if (n == 0)
            {
                RectangleF hr = new RectangleF(left, row2Top, histRight - left, S(ROW2_H));
                string tip = FitText(g, "Ctrl+Alt+K 显示/隐藏", hr.Width);
                using (SolidBrush b = new SolidBrush(Color.FromArgb(255, 78, 86, 100)))
                {
                    g.DrawString(tip, smallFont, b, hr, LeftFmt);
                }
            }

            // ---- 光标坐标 ----
            if (showCoords)
            {
                string coords = string.Format("X {0}   Y {1}", cursorX, cursorY);
                RectangleF cr = new RectangleF(mouseLeft - S(20f), row2Top, right - mouseLeft + S(20f), S(ROW2_H));
                using (SolidBrush b = new SolidBrush(Color.FromArgb(255, 110, 120, 136)))
                {
                    g.DrawString(coords, smallFont, b, cr, RightFmt);
                }
            }

            // ---- 编辑模式：虚线框 + 缩放手柄 ----
            if (editMode)
            {
                using (GraphicsPath dp = RoundRect(RectangleF.Inflate(panel, S(2f), S(2f)), S(15f)))
                using (Pen pen = new Pen(Color.FromArgb(205, 120, 168, 255), S(1.4f)))
                {
                    pen.DashStyle = DashStyle.Dash;
                    pen.DashPattern = new float[] { 4f, 3f };
                    g.DrawPath(pen, dp);
                }

                RectangleF handle = new RectangleF(panel.Right - S(24f), panel.Bottom - S(24f), S(16f), S(16f));
                using (GraphicsPath hp = RoundRect(handle, S(4.5f)))
                {
                    using (SolidBrush hb = new SolidBrush(Color.FromArgb(240, 96, 150, 255)))
                    {
                        g.FillPath(hb, hp);
                    }
                    using (Pen hpen = new Pen(Color.FromArgb(200, 255, 255, 255), S(1f)))
                    {
                        g.DrawPath(hpen, hp);
                    }
                }
            }

            // ---- 计算下一次需要重绘的时刻 ----
            float next = float.MaxValue;
            for (int i = 0; i < keys.Count; i++)
            {
                float u = keys[i].Until;
                if (!keys[i].Down && u > now && u < next) next = u;
            }
            if (wheelUntil > now && wheelUntil < next) next = wheelUntil;
            nextExpiry = next;
        }

        private static float SumWidths(float[] widths, int start, int count, float gap)        {
            if (count <= 0) return 0f;
            float sum = 0f;
            for (int i = start; i < start + count; i++) sum += widths[i] + gap;
            return sum - gap;
        }

        // --------------------------------------------------------------------
        //  窗口位置 / 尺寸
        // --------------------------------------------------------------------
        private void ApplyBounds()
        {
            if (!IsHandleCreated) return;

            scale = dpiScale * uiScale;

            int winW = (int)Math.Round(S(panelW + MARGIN * 2f));
            int winH = (int)Math.Round(S(PANEL_H + MARGIN * 2f));

            Rectangle work = Screen.PrimaryScreen.WorkingArea;
            int x, y;
            if (customX != int.MinValue && customY != int.MinValue)
            {
                x = customX;
                y = customY;
            }
            else if (posMode == 0)
            {
                x = work.Left + (work.Width - winW) / 2;
                y = work.Top + (int)S(46f);
            }
            else if (posMode == 2)
            {
                // 右下角：贴着工作区右下，留一点边距
                x = work.Right - winW - (int)S(24f);
                y = work.Bottom - winH - (int)S(24f);
            }
            else if (posMode == 3)
            {
                // 右上角
                x = work.Right - winW - (int)S(24f);
                y = work.Top + (int)S(46f);
            }
            else
            {
                x = work.Left + (work.Width - winW) / 2;
                y = work.Bottom - winH - (int)S(38f);
            }

            Rectangle v = SystemInformation.VirtualScreen;
            if (x < v.Left) x = v.Left;
            if (y < v.Top) y = v.Top;
            if (x + winW > v.Right) x = v.Right - winW;
            if (y + winH > v.Bottom) y = v.Bottom - winH;

            Native.SetWindowPos(Handle, new IntPtr(-1), x, y, winW, winH,
                Native.SWP_NOACTIVATE);

            winX = x;
            winY = y;
            winWpx = winW;
            winHpx = winH;
        }

        protected override void WndProc(ref Message m)
        {
            // 点击时不要激活窗口：否则 Windows 会对这个置顶工具窗做激活/闪烁处理
            if (m.Msg == 0x0021)   // WM_MOUSEACTIVATE
            {
                m.Result = (IntPtr)3;   // MA_NOACTIVATE
                return;
            }
            // 自己往分层表面画，绝不让系统擦背景（否则会有闪白/闪黑）
            if (m.Msg == 0x0014 || m.Msg == 0x000F)   // WM_ERASEBKGND / WM_PAINT
            {
                m.Result = (IntPtr)1;
                return;
            }
            if (m.Msg == Native.WM_HOTKEY)
            {
                int id = m.WParam.ToInt32();
                if (id == HOTKEY_ID) { ToggleVisible(); return; }
                if (id == HOTKEY_EXIT) { ExitApp(); return; }
                if (id == HOTKEY_EDIT) { ToggleEditMode(); return; }
            }
            if (m.Msg == Native.WM_DPICHANGED)
            {
                uint dpi = (uint)(m.WParam.ToInt32() & 0xFFFF);
                if (dpi > 0)
                {
                    dpiScale = dpi / 96f;
                    BuildFonts();
                    ApplyBounds();
                    Render();
                }
                return;
            }
            base.WndProc(ref m);
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (!editMode || e.Button != MouseButtons.Left) return;

            if (customX == int.MinValue || customY == int.MinValue)
            {
                customX = Bounds.Left;
                customY = Bounds.Top;
            }

            // 记录按下瞬间的屏幕坐标与窗口位置：之后都用“屏幕位移”算，杜绝窗口移动→坐标变化的来回抖动
            pressScreen = Cursor.Position;
            pressX = Bounds.Left;
            pressY = Bounds.Top;
            pressScale = uiScale;
            startWidthPx = Bounds.Width;

            if (HandleHitRect().Contains(e.Location))
            {
                resizing = true;
                startScale = uiScale;
                startMouse = e.Location;
                Cursor = Cursors.SizeNWSE;
            }
            else
            {
                dragging = true;
                dragOffset = e.Location;
                Cursor = Cursors.SizeAll;
            }
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!editMode) return;

            if (resizing)
            {
                int dx = Cursor.Position.X - pressScreen.X;
                float target = (startWidthPx + dx) / ((panelW + MARGIN * 2f) * dpiScale);
                if (target < HANDLE_MIN) target = HANDLE_MIN;
                if (target > HANDLE_MAX) target = HANDLE_MAX;
                if (Math.Abs(target - uiScale) < 0.004f) return;   // 细微抖动不重绘

                uiScale = target;
                scale = dpiScale * uiScale;
                BuildFonts();
                ApplyBounds();
                Render();
                return;
            }

            if (dragging)
            {
                Point cur = Cursor.Position;
                int nx = pressX + (cur.X - pressScreen.X);
                int ny = pressY + (cur.Y - pressScreen.Y);
                if (nx == winX && ny == winY) return;   // 位置没变就不重绘，避免原地闪

                customX = nx;
                customY = ny;
                winX = nx;
                winY = ny;
                RenderThrottled();   // 位置交给 UpdateLayeredWindow 一起提交，不再额外 SetWindowPos（少一次搬窗就不会闪）
                return;
            }

            Cursor want = HandleHitRect().Contains(e.Location) ? Cursors.SizeNWSE : Cursors.SizeAll;
            if (Cursor != want) Cursor = want;
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (resizing || dragging)
            {
                resizing = false;
                dragging = false;
                posMode = -1;   // 拖动过就是“自由位置”，菜单不再勾预设项
                SaveSettings();
            }
        }

        /// <summary>缩放角柄的命中区域（客户区坐标）</summary>
        private RectangleF HandleHitRect()
        {
            float s = scale;
            RectangleF panel = new RectangleF(MARGIN * s, MARGIN * s, panelW * s, PANEL_H * s);
            return new RectangleF(panel.Right - 30f * s, panel.Bottom - 30f * s, 30f * s, 30f * s);
        }

        // --------------------------------------------------------------------
        //  托盘与菜单
        // --------------------------------------------------------------------
        private static Icon CreateTrayIcon()
        {
            // 优先使用 exe 自带的图标（与资源管理器里一致）
            try
            {
                Icon ico = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                if (ico != null) return ico;
            }
            catch (Exception) { }

            using (Bitmap b = new Bitmap(32, 32, PixelFormat.Format32bppArgb))
            {
                using (Graphics g = Graphics.FromImage(b))
                {
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.TextRenderingHint = TextRenderingHint.AntiAlias;
                    g.Clear(Color.Transparent);
                    using (GraphicsPath p = RoundRect(new RectangleF(2f, 2f, 28f, 28f), 7f))
                    using (LinearGradientBrush br = new LinearGradientBrush(
                        new PointF(0f, 0f), new PointF(0f, 32f), CapKeyTop, CapKeyBottom))
                    {
                        g.FillPath(br, p);
                    }
                    using (Font f = new Font("Segoe UI", 15f, FontStyle.Bold, GraphicsUnit.Pixel))
                    using (SolidBrush tb = new SolidBrush(Color.White))
                    {
                        g.DrawString("K", f, tb, new RectangleF(0f, 0f, 32f, 32f), CenterFmt);
                    }
                }
                IntPtr h = b.GetHicon();
                return Icon.FromHandle(h);
            }
        }

        private void BuildMenu()
        {
            menu = new ContextMenuStrip();
            try { menu.Font = new Font("Microsoft YaHei UI", 9f); }
            catch (Exception) { }

            itemShow = new ToolStripMenuItem("显示叠加层");
            itemShow.Click += delegate { ToggleVisible(); menu.Close(); };

            itemTop = new ToolStripMenuItem("位置：屏幕顶部");
            itemTop.Click += delegate { SetPosition(0); };
            itemBottom = new ToolStripMenuItem("位置：屏幕底部");
            itemBottom.Click += delegate { SetPosition(1); };
            itemRightBottom = new ToolStripMenuItem("位置：屏幕右下角");
            itemRightBottom.Click += delegate { SetPosition(2); };
            itemRightTop = new ToolStripMenuItem("位置：屏幕右上角");
            itemRightTop.Click += delegate { SetPosition(3); };

            itemSizeS = new ToolStripMenuItem("大小：小");
            itemSizeS.Click += delegate { SetSize(0.86f); };
            itemSizeM = new ToolStripMenuItem("大小：中");
            itemSizeM.Click += delegate { SetSize(1.00f); };
            itemSizeL = new ToolStripMenuItem("大小：大");
            itemSizeL.Click += delegate { SetSize(1.18f); };

            itemCoords = new ToolStripMenuItem("显示鼠标坐标");
            itemCoords.CheckOnClick = true;
            itemCoords.Checked = showCoords;
            itemCoords.Click += delegate
            {
                showCoords = itemCoords.Checked;
                dirty = true;
                Render();
                SaveSettings();
            };

            itemEdit = new ToolStripMenuItem("编辑模式（拖动 / 缩放）");
            itemEdit.Click += delegate
            {
                ToggleEditMode();
                menu.Close();
            };

            itemBgSolid = new ToolStripMenuItem("纯色");
            itemBgSolid.Click += delegate { SetBgStyle(0); };
            itemBgGrid = new ToolStripMenuItem("网格");
            itemBgGrid.Click += delegate { SetBgStyle(1); };
            itemBgSheen = new ToolStripMenuItem("流光");
            itemBgSheen.Click += delegate { SetBgStyle(2); };
            itemBgDot = new ToolStripMenuItem("点阵星光");
            itemBgDot.Click += delegate { SetBgStyle(4); };
            itemBgStripe = new ToolStripMenuItem("斜向条纹");
            itemBgStripe.Click += delegate { SetBgStyle(5); };
            itemBgHex = new ToolStripMenuItem("六边形");
            itemBgHex.Click += delegate { SetBgStyle(6); };
            itemBgScan = new ToolStripMenuItem("扫描线");
            itemBgScan.Click += delegate { SetBgStyle(7); };
            itemBgAurora = new ToolStripMenuItem("极光");
            itemBgAurora.Click += delegate { SetBgStyle(8); };
            itemBgImage = new ToolStripMenuItem("自定义图片…");
            itemBgImage.Click += delegate { PickBgImage(); };
            bgMenu = new ToolStripMenuItem("背景样式");
            bgMenu.DropDownItems.Add(itemBgSolid);
            bgMenu.DropDownItems.Add(itemBgGrid);
            bgMenu.DropDownItems.Add(itemBgSheen);
            bgMenu.DropDownItems.Add(itemBgDot);
            bgMenu.DropDownItems.Add(itemBgStripe);
            bgMenu.DropDownItems.Add(itemBgHex);
            bgMenu.DropDownItems.Add(itemBgScan);
            bgMenu.DropDownItems.Add(itemBgAurora);
            bgMenu.DropDownItems.Add(new ToolStripSeparator());
            bgMenu.DropDownItems.Add(itemBgImage);

            ToolStripMenuItem itemExit = new ToolStripMenuItem("退出");
            itemExit.Click += delegate { ExitApp(); };

            ToolStripSeparator s1 = new ToolStripSeparator();
            ToolStripSeparator s2 = new ToolStripSeparator();
            ToolStripSeparator s3 = new ToolStripSeparator();

            menu.Items.Add(itemShow);
            menu.Items.Add(s1);
            menu.Items.Add(itemTop);
            menu.Items.Add(itemBottom);
            menu.Items.Add(itemRightBottom);
            menu.Items.Add(itemRightTop);
            ToolStripMenuItem itemDragHint = new ToolStripMenuItem("自由拖动：按 Ctrl+Alt+E 后拖");
            itemDragHint.Enabled = false;
            menu.Items.Add(itemDragHint);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add(itemSizeS);
            menu.Items.Add(itemSizeM);
            menu.Items.Add(itemSizeL);
            menu.Items.Add(bgMenu);
            menu.Items.Add(s2);
            menu.Items.Add(itemCoords);
            menu.Items.Add(itemEdit);
            menu.Items.Add(s3);
            menu.Items.Add(itemExit);

            menu.Opening += delegate
            {
                itemShow.Checked = Visible;
                itemCoords.Checked = showCoords;
                itemEdit.Checked = editMode;
                itemTop.Checked = posMode == 0;
                itemBottom.Checked = posMode == 1;
                itemRightBottom.Checked = posMode == 2;
                itemRightTop.Checked = posMode == 3;
                itemSizeS.Checked = uiScale <= 0.9f;
                itemSizeM.Checked = uiScale > 0.9f && uiScale <= 1.08f;
                itemSizeL.Checked = uiScale > 1.08f;
                itemBgSolid.Checked = bgStyle == 0;
                itemBgGrid.Checked = bgStyle == 1;
                itemBgSheen.Checked = bgStyle == 2;
                itemBgImage.Checked = bgStyle == 3;
                itemBgDot.Checked = bgStyle == 4;
                itemBgStripe.Checked = bgStyle == 5;
                itemBgHex.Checked = bgStyle == 6;
                itemBgScan.Checked = bgStyle == 7;
                itemBgAurora.Checked = bgStyle == 8;
            };
        }

        private void BuildTray()
        {
            try
            {
                tray = new NotifyIcon();
                tray.Icon = CreateTrayIcon();
                tray.Text = "键鼠按键显示器（Ctrl+Alt+K 显示/隐藏）";
                tray.ContextMenuStrip = menu;
                tray.Visible = true;
                tray.DoubleClick += delegate { ToggleVisible(); };
            }
            catch (Exception ex)
            {
                tray = null;
                Log("tray create failed: " + ex.Message);
            }
        }

        private void ToggleVisible()
        {
            if (Visible)
            {
                Hide();
                if (tray != null) tray.Text = "键鼠按键显示器（已隐藏，Ctrl+Alt+K 恢复）";
            }
            else
            {
                Show();
                ApplyBounds();
                Render();
                if (tray != null) tray.Text = "键鼠按键显示器（Ctrl+Alt+K 显示/隐藏）";
            }
        }

        /// <summary>切换预设位置：0 顶部 1 底部 2 右下角 3 右上角（会清掉手动拖动的位置）</summary>
        private void SetPosition(int mode)
        {
            posMode = mode;
            customX = int.MinValue;
            customY = int.MinValue;
            ApplyBounds();
            Render();
            SaveSettings();
        }

        private void SetSize(float s)
        {
            uiScale = s;
            scale = dpiScale * uiScale;
            BuildFonts();
            ApplyBounds();
            Render();
            SaveSettings();
        }

        private void SetBgStyle(int style)
        {
            bgStyle = style;
            dirty = true;
            Render();
            SaveSettings();
        }

        /// <summary>从本地选一张图片作为面板背景</summary>
        private void PickBgImage()
        {
            menu.Close();
            using (OpenFileDialog dlg = new OpenFileDialog())
            {
                dlg.Title = "选择背景图片";
                dlg.Filter = "图片文件|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.webp|所有文件|*.*";
                if (!string.IsNullOrEmpty(bgImagePath)) dlg.FileName = bgImagePath;
                if (dlg.ShowDialog() != DialogResult.OK) return;

                bgImagePath = dlg.FileName;
                if (!LoadBgImage())
                {
                    MessageBox.Show("这张图片读不出来，换一张试试。", "键鼠按键显示器",
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                bgStyle = 3;
                dirty = true;
                Render();
                SaveSettings();
            }
        }

        /// <summary>按路径重新载入背景图，成功返回 true</summary>
        private bool LoadBgImage()
        {
            if (bgImage != null)
            {
                bgImage.Dispose();
                bgImage = null;
            }
            if (string.IsNullOrEmpty(bgImagePath) || !File.Exists(bgImagePath)) return false;

            try
            {
                // 经 Stream 读取后复制到内存，避免长期占用文件句柄
                using (FileStream fs = new FileStream(bgImagePath, FileMode.Open, FileAccess.Read))
                using (Image src = Image.FromStream(fs))
                {
                    Bitmap copy = new Bitmap(src.Width, src.Height, PixelFormat.Format32bppArgb);
                    using (Graphics g = Graphics.FromImage(copy))
                    {
                        g.DrawImage(src, new Rectangle(0, 0, src.Width, src.Height));
                    }
                    bgImage = copy;
                }
                return true;
            }
            catch (Exception ex)
            {
                Log("background image load failed: " + ex.Message);
                return false;
            }
        }

        /// <summary>interactive=true 时鼠标不再穿透，可以拖动/缩放</summary>
        private void SetInteractive(bool interactive)
        {
            IntPtr ex = Native.GetWindowLongPtr(Handle, Native.GWL_EXSTYLE);
            long v = ex.ToInt64();
            if (interactive) v &= ~(long)Native.WS_EX_TRANSPARENT;
            else v |= Native.WS_EX_TRANSPARENT;
            Native.SetWindowLongPtr(Handle, Native.GWL_EXSTYLE, new IntPtr(v));
            Native.SetWindowPos(Handle, new IntPtr(-1), 0, 0, 0, 0,
                Native.SWP_NOMOVE | Native.SWP_NOSIZE | Native.SWP_NOACTIVATE | Native.SWP_FRAMECHANGED);
            Render();
        }

        private void ToggleEditMode()
        {
            editMode = !editMode;

            if (editMode && (customX == int.MinValue || customY == int.MinValue))
            {
                customX = Bounds.Left;
                customY = Bounds.Top;
            }

            Cursor = editMode ? Cursors.SizeAll : Cursors.Default;
            SetInteractive(editMode);
            dirty = true;
            Render();

            if (!editMode) SaveSettings();
        }

        private void ChangeScale(float ui)
        {
            if (ui < HANDLE_MIN) ui = HANDLE_MIN;
            if (ui > HANDLE_MAX) ui = HANDLE_MAX;
            if (Math.Abs(ui - uiScale) < 0.001f) return;

            if (customX == int.MinValue || customY == int.MinValue)
            {
                customX = Bounds.Left;
                customY = Bounds.Top;
            }

            uiScale = ui;
            scale = dpiScale * uiScale;
            BuildFonts();
            ApplyBounds();
            dirty = true;
            Render();
        }

        // --------------------------------------------------------------------
        //  设置持久化
        // --------------------------------------------------------------------
        private void LoadSettings()
        {
            try
            {
                if (!File.Exists(settingsPath)) return;
                string[] lines = File.ReadAllLines(settingsPath);
                for (int i = 0; i < lines.Length; i++)
                {
                    string line = lines[i].Trim();
                    if (line.Length == 0 || line.StartsWith("#")) continue;
                    int eq = line.IndexOf('=');
                    if (eq <= 0) continue;
                    string key = line.Substring(0, eq).Trim();
                    string val = line.Substring(eq + 1).Trim();
                    if (key == "uiScale") uiScale = ParseFloat(val, 1f);
                    else if (key == "posMode") posMode = ParseInt(val, 2);
                    else if (key == "posTop") posMode = val == "1" ? 0 : 1;   // 兼容旧配置
                    else if (key == "showCoords") showCoords = val == "1";
                    else if (key == "bgStyle") bgStyle = ParseInt(val, 2);
                    else if (key == "bgImage") bgImagePath = val;
                    else if (key == "customX") customX = ParseInt(val, int.MinValue);
                    else if (key == "customY") customY = ParseInt(val, int.MinValue);
                }
                if (uiScale < 0.7f || uiScale > 1.5f) uiScale = 1f;
                if (customX == 0 && customY == 0) { customX = int.MinValue; customY = int.MinValue; }
                if (bgStyle < 0 || bgStyle > 8) bgStyle = 2;
                if (bgStyle == 3 && !LoadBgImage()) bgStyle = 2;
            }
            catch (Exception) { }
        }

        private static float ParseFloat(string s, float def)
        {
            try { return float.Parse(s, System.Globalization.CultureInfo.InvariantCulture); }
            catch (Exception) { return def; }
        }

        private static int ParseInt(string s, int def)
        {
            try { return int.Parse(s, System.Globalization.CultureInfo.InvariantCulture); }
            catch (Exception) { return def; }
        }

        private void SaveSettings()
        {
            try
            {
                string dir = Path.GetDirectoryName(settingsPath);
                if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
                System.Text.StringBuilder sb = new System.Text.StringBuilder();
                sb.AppendLine("# 键鼠按键显示器设置");
                sb.AppendLine("uiScale=" + uiScale.ToString(System.Globalization.CultureInfo.InvariantCulture));
                sb.AppendLine("posMode=" + posMode);
                sb.AppendLine("showCoords=" + (showCoords ? "1" : "0"));
                sb.AppendLine("bgStyle=" + bgStyle);
                if (!string.IsNullOrEmpty(bgImagePath)) sb.AppendLine("bgImage=" + bgImagePath);
                if (customX != int.MinValue && customY != int.MinValue)
                {
                    sb.AppendLine("customX=" + customX);
                    sb.AppendLine("customY=" + customY);
                }
                File.WriteAllText(settingsPath, sb.ToString());
            }
            catch (Exception) { }
        }

        // --------------------------------------------------------------------
        //  演示模式（用于截图自检，不影响正常使用）
        // --------------------------------------------------------------------
        private void SetupDemo()
        {
            AddDemoKey(0x11, "Ctrl");
            AddDemoKey(0x10, "Shift");
            AddDemoKey(0x41, "A");
            mbLeft = true;
            cursorX = 1024;
            cursorY = 768;
            history.Add("Ctrl + Shift + S");
            history.Add("Alt + Tab");
            wheelDir = 0;
        }

        private void AddDemoKey(int vk, string label)
        {
            KeyItem k = new KeyItem();
            k.Vk = vk;
            k.Label = label;
            k.Down = true;
            keys.Add(k);
        }
    }
}
