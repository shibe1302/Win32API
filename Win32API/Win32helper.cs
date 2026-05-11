using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace Win32API
{
    /// <summary>
    /// Tiện ích Win32 API — gọi thẳng từ bất kỳ class nào, không cần new.
    /// Bao gồm: tìm cửa sổ, click chuột, gửi text, gửi phím, đọc text control.
    /// </summary>
    public static partial class Win32Helper
    {
        // ─────────────────────────────────────────────────────────────
        // P/Invoke declarations
        // ─────────────────────────────────────────────────────────────

        #region Native Imports

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern IntPtr FindWindow(string lpClassName, string lpWindowName);

        [DllImport("user32.dll", SetLastError = true, CharSet = CharSet.Auto)]
        private static extern IntPtr FindWindowEx(
            IntPtr hWndParent, IntPtr hWndChildAfter,
            string lpszClass, string lpszWindow);

        [DllImport("user32.dll")]
        private static extern bool EnumChildWindows(
            IntPtr hWndParent, EnumChildProc lpEnumFunc, IntPtr lParam);

        private delegate bool EnumChildProc(IntPtr hWnd, IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool SetForegroundWindow(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool IsWindow(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool IsWindowVisible(IntPtr hWnd);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool IsWindowEnabled(IntPtr hWnd);

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern int GetWindowText(IntPtr hWnd, StringBuilder lpString, int nMaxCount);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern int GetWindowTextLength(IntPtr hWnd);

        [DllImport("user32.dll", CharSet = CharSet.Auto, SetLastError = true)]
        private static extern int GetClassName(IntPtr hWnd, StringBuilder lpClassName, int nMaxCount);

        [DllImport("user32.dll")]
        private static extern bool GetWindowRect(IntPtr hWnd, out RECT lpRect);

        [DllImport("user32.dll")]
        private static extern bool ClientToScreen(IntPtr hWnd, ref POINT lpPoint);

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, string lParam);

        [DllImport("user32.dll")]
        private static extern bool PostMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern void mouse_event(uint dwFlags, int dx, int dy, uint dwData, UIntPtr dwExtraInfo);

        [DllImport("user32.dll")]
        private static extern bool SetCursorPos(int X, int Y);

        [DllImport("user32.dll")]
        private static extern short VkKeyScan(char ch);

        [DllImport("user32.dll")]
        private static extern uint MapVirtualKey(uint uCode, uint uMapType);

        [DllImport("user32.dll")]
        private static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, UIntPtr dwExtraInfo);

        [StructLayout(LayoutKind.Sequential)]
        private struct RECT { public int Left, Top, Right, Bottom; }

        [StructLayout(LayoutKind.Sequential)]
        private struct POINT { public int X, Y; }

        #endregion

        // ─────────────────────────────────────────────────────────────
        // Windows Messages & Constants
        // ─────────────────────────────────────────────────────────────

        #region Constants

        private const uint WM_SETTEXT = 0x000C;
        private const uint WM_GETTEXT = 0x000D;
        private const uint WM_GETTEXTLENGTH = 0x000E;
        private const uint WM_CLEAR = 0x0303;
        private const uint WM_KEYDOWN = 0x0100;
        private const uint WM_KEYUP = 0x0101;
        private const uint WM_CHAR = 0x0102;
        private const uint WM_LBUTTONDOWN = 0x0201;
        private const uint WM_LBUTTONUP = 0x0202;
        private const uint WM_LBUTTONDBLCLK = 0x0203;
        private const uint BM_CLICK = 0x00F5;

        private const uint MOUSEEVENTF_MOVE = 0x0001;
        private const uint MOUSEEVENTF_LEFTDOWN = 0x0002;
        private const uint MOUSEEVENTF_LEFTUP = 0x0004;
        private const uint MOUSEEVENTF_RIGHTDOWN = 0x0008;
        private const uint MOUSEEVENTF_RIGHTUP = 0x0010;
        private const uint MOUSEEVENTF_ABSOLUTE = 0x8000;

        private const int SW_SHOW = 5;
        private const int SW_RESTORE = 9;

        // keybd_event flags
        private const uint KEYEVENTF_KEYDOWN = 0x0000;
        private const uint KEYEVENTF_KEYUP = 0x0002;

        // Modifier keys (dùng với SendHotkey)
        public const byte VK_SHIFT = 0x10;
        public const byte VK_CONTROL = 0x11;
        public const byte VK_MENU = 0x12; // Alt
        public const byte VK_LWIN = 0x5B; // Windows key

        // Virtual Keys thường dùng
        public const int VK_RETURN = 0x0D;
        public const int VK_ESCAPE = 0x1B;
        public const int VK_TAB = 0x09;
        public const int VK_BACK = 0x08;
        public const int VK_DELETE = 0x2E;
        public const int VK_SPACE = 0x20;
        public const int VK_F1 = 0x70;
        public const int VK_F4 = 0x73;
        public const int VK_F5 = 0x74;
        public const int VK_END = 0x23;
        public const int VK_HOME = 0x24;
        public const int VK_LEFT = 0x25;
        public const int VK_RIGHT = 0x27;
        public const int VK_UP = 0x26;
        public const int VK_DOWN = 0x28;

        #endregion

        // ─────────────────────────────────────────────────────────────
        // 1. TÌM CỬA SỔ
        // ─────────────────────────────────────────────────────────────

        #region Find Window

        /// <summary>Tìm cửa sổ theo tiêu đề (title). Trả về IntPtr.Zero nếu không thấy.</summary>
        public static IntPtr GetWindowByTitle(string title)
            => FindWindow(null, title);

        /// <summary>Tìm cửa sổ theo class name.</summary>
        public static IntPtr GetWindowByClass(string className)
            => FindWindow(className, null);

        /// <summary>Tìm cửa sổ theo cả class lẫn title.</summary>
        public static IntPtr GetWindow(string className, string title)
            => FindWindow(className, title);

        /// <summary>
        /// Tìm control con theo title bên trong cửa sổ cha.
        /// </summary>
        public static IntPtr GetChildWindow(IntPtr hParent, string childTitle, string childClass = null)
            => FindWindowEx(hParent, IntPtr.Zero, childClass, childTitle);

        /// <summary>
        /// Lấy tất cả child window của một cửa sổ cha.
        /// </summary>
        public static List<IntPtr> GetAllChildren(IntPtr hParent)
        {
            var list = new List<IntPtr>();
            EnumChildWindows(hParent, (hWnd, _) => { list.Add(hWnd); return true; }, IntPtr.Zero);
            return list;
        }

        /// <summary>
        /// Tìm child window theo class name của control (ví dụ: "Button", "Edit", "Static").
        /// Trả về handle đầu tiên khớp.
        /// </summary>
        public static IntPtr FindChildByClass(IntPtr hParent, string className)
        {
            IntPtr result = IntPtr.Zero;
            EnumChildWindows(hParent, (hWnd, _) =>
            {
                if (GetClassName(hWnd) == className)
                {
                    result = hWnd;
                    return false; // dừng enum
                }
                return true;
            }, IntPtr.Zero);
            return result;
        }

        /// <summary>
        /// Chờ cửa sổ xuất hiện trong timeout (ms). Trả về handle hoặc IntPtr.Zero.
        /// </summary>
        public static IntPtr WaitForWindow(string title, int timeoutMs = 5000, int pollMs = 200)
        {
            var deadline = DateTime.Now.AddMilliseconds(timeoutMs);
            while (DateTime.Now < deadline)
            {
                var hWnd = GetWindowByTitle(title);
                if (hWnd != IntPtr.Zero && IsWindow(hWnd))
                    return hWnd;
                Thread.Sleep(pollMs);
            }
            return IntPtr.Zero;
        }

        #endregion

        // ─────────────────────────────────────────────────────────────
        // 2. THÔNG TIN CỬA SỔ / CONTROL
        // ─────────────────────────────────────────────────────────────

        #region Window Info

        public static bool IsValid(IntPtr hWnd) => hWnd != IntPtr.Zero && IsWindow(hWnd);
        public static bool IsVisible(IntPtr hWnd) => IsValid(hWnd) && IsWindowVisible(hWnd);
        public static bool IsEnabled(IntPtr hWnd) => IsValid(hWnd) && IsWindowEnabled(hWnd);

        /// <summary>Lấy text / title của cửa sổ hoặc control.</summary>
        public static string GetText(IntPtr hWnd)
        {
            int len = GetWindowTextLength(hWnd);
            if (len == 0) return string.Empty;
            var sb = new StringBuilder(len + 1);
            GetWindowText(hWnd, sb, sb.Capacity);
            return sb.ToString();
        }

        /// <summary>Lấy class name của một handle.</summary>
        public static string GetClassName(IntPtr hWnd)
        {
            var sb = new StringBuilder(256);
            GetClassName(hWnd, sb, sb.Capacity);
            return sb.ToString();
        }

        /// <summary>Lấy vị trí và kích thước cửa sổ (screen coordinates).</summary>
        public static System.Drawing.Rectangle GetWindowRect(IntPtr hWnd)
        {
            GetWindowRect(hWnd, out RECT r);
            return System.Drawing.Rectangle.FromLTRB(r.Left, r.Top, r.Right, r.Bottom);
        }

        #endregion

        // ─────────────────────────────────────────────────────────────
        // 3. FOCUS / HIỆN CỬA SỔ
        // ─────────────────────────────────────────────────────────────

        #region Focus & Show

        /// <summary>Đưa cửa sổ lên foreground.</summary>
        public static bool BringToFront(IntPtr hWnd)
        {
            ShowWindow(hWnd, SW_RESTORE);
            return SetForegroundWindow(hWnd);
        }

        #endregion

        // ─────────────────────────────────────────────────────────────
        // 4. GỬI TEXT
        // ─────────────────────────────────────────────────────────────

        #region Send Text

        /// <summary>
        /// Ghi đè toàn bộ text vào control (Edit box) bằng WM_SETTEXT.
        /// Không cần focus, hoạt động với background window.
        /// </summary>
        public static void SetText(IntPtr hWnd, string text)
            => SendMessage(hWnd, WM_SETTEXT, IntPtr.Zero, text);

        /// <summary>
        /// Xóa nội dung control rồi set text mới.
        /// </summary>
        public static void ClearAndSetText(IntPtr hWnd, string text)
        {
            SendMessage(hWnd, WM_CLEAR, IntPtr.Zero, IntPtr.Zero);
            SendMessage(hWnd, WM_SETTEXT, IntPtr.Zero, text);
        }

        /// <summary>
        /// Gửi từng ký tự qua WM_CHAR — giống người dùng gõ bàn phím.
        /// Dùng khi app cần nhận từng keystroke (validation theo từng ký tự).
        /// </summary>
        public static void TypeText(IntPtr hWnd, string text, int delayMs = 30)
        {
            foreach (char c in text)
            {
                PostMessage(hWnd, WM_CHAR, (IntPtr)c, IntPtr.Zero);
                if (delayMs > 0) Thread.Sleep(delayMs);
            }
        }

        #endregion

        // ─────────────────────────────────────────────────────────────
        // 5. GỬI PHÍM
        // ─────────────────────────────────────────────────────────────

        #region Send Keys

        /// <summary>
        /// Gửi một Virtual Key (VK_*) xuống control — không cần focus.
        /// </summary>
        public static void SendKey(IntPtr hWnd, int virtualKey)
        {
            IntPtr lParam = MakeLParam(virtualKey);
            SendMessage(hWnd, WM_KEYDOWN, (IntPtr)virtualKey, lParam);
            SendMessage(hWnd, WM_KEYUP, (IntPtr)virtualKey, lParam | (IntPtr)0xC0000000);
        }

        /// <summary>
        /// Gửi nhiều phím liên tiếp với delay tùy chọn.
        /// </summary>
        public static void SendKeys(IntPtr hWnd, int[] virtualKeys, int delayMs = 50)
        {
            foreach (int vk in virtualKeys)
            {
                SendKey(hWnd, vk);
                if (delayMs > 0) Thread.Sleep(delayMs);
            }
        }


        /// <summary>
        /// Nhấn đơn 1 phím bằng keybd_event — dùng khi app đang trong
        /// menu mode hoặc dialog mode (SendMessage WM_KEYDOWN không ăn).
        /// Cửa sổ đích phải đang được focus.
        /// </summary>
        public static void PressKey(byte vk, int delayMs = 50)
        {
            keybd_event(vk, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            Thread.Sleep(delayMs);
            keybd_event(vk, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
        }

        /// <summary>Nhấn Enter.</summary>
        public static void SendEnter(IntPtr hWnd) => SendKey(hWnd, VK_RETURN);

        /// <summary>Nhấn Tab.</summary>
        public static void SendTab(IntPtr hWnd) => SendKey(hWnd, VK_TAB);

        /// <summary>Nhấn Escape.</summary>
        public static void SendEscape(IntPtr hWnd) => SendKey(hWnd, VK_ESCAPE);

        private static IntPtr MakeLParam(int vk)
        {
            uint scanCode = MapVirtualKey((uint)vk, 0);
            return (IntPtr)(1 | (scanCode << 16));
        }

        #endregion

        // ─────────────────────────────────────────────────────────────
        // 6. GỬI PHÍM TẮT (HOTKEYS — CẦN FOCUS)
        // ─────────────────────────────────────────────────────────────
        // keybd_event inject vào input queue hệ thống nên cửa sổ PHẢI
        // được focus trước. Các method dưới đây tự BringToFront trước khi gửi.

        #region Send Hotkeys

        /// <summary>
        /// Gửi tổ hợp Ctrl + ký tự (ví dụ: 'A', 'C', 'V', 'S', 'Z').
        /// Tự động bring to front trước khi gửi.
        /// </summary>
        public static void SendCtrlKey(IntPtr hWnd, char key, int focusDelayMs = 100)
        {
            BringToFront(hWnd);
            Thread.Sleep(focusDelayMs);

            byte vk = (byte)char.ToUpper(key);
            keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            keybd_event(vk, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            Thread.Sleep(50);
            keybd_event(vk, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
            keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
        }

        /// <summary>
        /// Gửi tổ hợp Alt + Virtual Key (ví dụ: VK_F4 để đóng cửa sổ).
        /// Tự động bring to front trước khi gửi.
        /// </summary>
        public static void SendAltKey(IntPtr hWnd, int vk, int focusDelayMs = 100)
        {
            BringToFront(hWnd);
            Thread.Sleep(focusDelayMs);

            keybd_event(VK_MENU, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            keybd_event((byte)vk, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            Thread.Sleep(50);
            keybd_event((byte)vk, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
            keybd_event(VK_MENU, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
        }

        /// <summary>
        /// Gửi tổ hợp Shift + Virtual Key.
        /// </summary>
        public static void SendShiftKey(IntPtr hWnd, int vk, int focusDelayMs = 100)
        {
            BringToFront(hWnd);
            Thread.Sleep(focusDelayMs);

            keybd_event(VK_SHIFT, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            keybd_event((byte)vk, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            Thread.Sleep(50);
            keybd_event((byte)vk, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
            keybd_event(VK_SHIFT, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
        }

        /// <summary>
        /// Gửi tổ hợp Ctrl + Shift + Virtual Key (ví dụ: Ctrl+Shift+S).
        /// </summary>
        public static void SendCtrlShiftKey(IntPtr hWnd, int vk, int focusDelayMs = 100)
        {
            BringToFront(hWnd);
            Thread.Sleep(focusDelayMs);

            keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            keybd_event(VK_SHIFT, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            keybd_event((byte)vk, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            Thread.Sleep(50);
            keybd_event((byte)vk, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
            keybd_event(VK_SHIFT, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
            keybd_event(VK_CONTROL, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
        }

        /// <summary>
        /// Gửi tổ hợp phím tùy ý: truyền vào mảng modifier + key.
        /// Ví dụ: SendHotkey(hWnd, new[]{ VK_CONTROL, VK_MENU }, (byte)'T')  → Ctrl+Alt+T
        /// </summary>
        public static void SendHotkey(IntPtr hWnd, byte[] modifiers, byte key, int focusDelayMs = 100)
        {
            BringToFront(hWnd);
            Thread.Sleep(focusDelayMs);

            foreach (byte mod in modifiers)
                keybd_event(mod, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);

            keybd_event(key, 0, KEYEVENTF_KEYDOWN, UIntPtr.Zero);
            Thread.Sleep(50);
            keybd_event(key, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);

            foreach (byte mod in modifiers)
                keybd_event(mod, 0, KEYEVENTF_KEYUP, UIntPtr.Zero);
        }

        // Shortcuts thường gặp nhất — gọi 1 dòng cho tiện
        /// <summary>Ctrl+C — Copy.</summary>
        public static void SendCopy(IntPtr hWnd) => SendCtrlKey(hWnd, 'C');
        /// <summary>Ctrl+V — Paste.</summary>
        public static void SendPaste(IntPtr hWnd) => SendCtrlKey(hWnd, 'V');
        /// <summary>Ctrl+X — Cut.</summary>
        public static void SendCut(IntPtr hWnd) => SendCtrlKey(hWnd, 'X');
        /// <summary>Ctrl+A — Select All.</summary>
        public static void SendSelectAll(IntPtr hWnd) => SendCtrlKey(hWnd, 'A');
        /// <summary>Ctrl+Z — Undo.</summary>
        public static void SendUndo(IntPtr hWnd) => SendCtrlKey(hWnd, 'Z');
        /// <summary>Ctrl+S — Save.</summary>
        public static void SendSave(IntPtr hWnd) => SendCtrlKey(hWnd, 'S');
        /// <summary>Alt+F4 — Đóng cửa sổ.</summary>
        public static void SendClose(IntPtr hWnd) => SendAltKey(hWnd, VK_F4);

        #endregion

        // ─────────────────────────────────────────────────────────────
        // 7. CLICK CHUỘT
        // ─────────────────────────────────────────────────────────────

        #region Click

        /// <summary>
        /// Click vào Button/control qua BM_CLICK — không cần focus, không di chuột.
        /// Chỉ dùng cho control loại Button (HWND là button thật).
        /// </summary>
        public static void ClickButton(IntPtr hButton)
            => SendMessage(hButton, BM_CLICK, IntPtr.Zero, IntPtr.Zero);

        /// <summary>
        /// Click trái vào control bằng WM_LBUTTONDOWN/UP.
        /// Tọa độ click là tâm của control (hoặc truyền offset tùy chọn).
        /// </summary>
        public static void ClickControl(IntPtr hWnd, int xOffset = -1, int yOffset = -1)
        {
            var rect = GetWindowRect(hWnd);
            int x = xOffset < 0 ? rect.Width / 2 : xOffset;
            int y = yOffset < 0 ? rect.Height / 2 : yOffset;
            IntPtr coord = MakeCoord(x, y);
            SendMessage(hWnd, WM_LBUTTONDOWN, (IntPtr)0x0001, coord);
            Thread.Sleep(50);
            SendMessage(hWnd, WM_LBUTTONUP, IntPtr.Zero, coord);
        }

        /// <summary>
        /// Double-click vào control.
        /// </summary>
        public static void DoubleClickControl(IntPtr hWnd)
        {
            var rect = GetWindowRect(hWnd);
            IntPtr coord = MakeCoord(rect.Width / 2, rect.Height / 2);
            SendMessage(hWnd, WM_LBUTTONDBLCLK, (IntPtr)0x0001, coord);
            Thread.Sleep(50);
            SendMessage(hWnd, WM_LBUTTONUP, IntPtr.Zero, coord);
        }

        /// <summary>
        /// Click chuột thật tại tọa độ màn hình (screen coordinates).
        /// Di chuyển con trỏ đến điểm đó rồi click.
        /// </summary>
        public static void ClickAtScreen(int screenX, int screenY)
        {
            SetCursorPos(screenX, screenY);
            Thread.Sleep(80);
            mouse_event(MOUSEEVENTF_LEFTDOWN, screenX, screenY, 0, UIntPtr.Zero);
            Thread.Sleep(80);
            mouse_event(MOUSEEVENTF_LEFTUP, screenX, screenY, 0, UIntPtr.Zero);
        }

        /// <summary>
        /// Click thật vào tâm của một cửa sổ/control (dùng screen coordinates).
        /// </summary>
        public static void ClickWindowCenter(IntPtr hWnd)
        {
            var r = GetWindowRect(hWnd);
            ClickAtScreen(r.Left + r.Width / 2, r.Top + r.Height / 2);
        }

        /// <summary>
        /// Click phải chuột tại tọa độ màn hình.
        /// </summary>
        public static void RightClickAtScreen(int screenX, int screenY)
        {
            SetCursorPos(screenX, screenY);
            Thread.Sleep(80);
            mouse_event(MOUSEEVENTF_RIGHTDOWN, screenX, screenY, 0, UIntPtr.Zero);
            Thread.Sleep(80);
            mouse_event(MOUSEEVENTF_RIGHTUP, screenX, screenY, 0, UIntPtr.Zero);
        }

        private static IntPtr MakeCoord(int x, int y)
            => (IntPtr)((y << 16) | (x & 0xFFFF));

        #endregion

        // ─────────────────────────────────────────────────────────────
        // 7. COMBO / WORKFLOW HELPERS
        // ─────────────────────────────────────────────────────────────

        #region Workflow Helpers

        /// <summary>
        /// Set text vào Edit box rồi nhấn Enter — thao tác nhập liệu phổ biến nhất.
        /// </summary>
        public static void InputAndConfirm(IntPtr hEditBox, string text)
        {
            ClearAndSetText(hEditBox, text);
            Thread.Sleep(100);
            SendEnter(hEditBox);
        }

        /// <summary>
        /// Tìm cửa sổ, bring to front, rồi click tâm.
        /// </summary>
        public static bool ActivateAndClick(string windowTitle)
        {
            var hWnd = GetWindowByTitle(windowTitle);
            if (!IsValid(hWnd)) return false;
            BringToFront(hWnd);
            Thread.Sleep(300);
            ClickWindowCenter(hWnd);
            return true;
        }

        #endregion

        // Thêm 2 helper này vào cuối class:
        public static IntPtr FirstFound(IntPtr hParent, params string[] buttonTexts)
        {
            foreach (string text in buttonTexts)
            {
                IntPtr h = FindButton(hParent, text);
                if (h != IntPtr.Zero) return h;
            }
            return IntPtr.Zero;
        }

        static IntPtr FindButton(IntPtr hParent, string buttonText)
        {
            foreach (IntPtr child in Win32Helper.GetAllChildren(hParent))
            {
                if (Win32Helper.GetClassName(child) == "Button" &&
                    Win32Helper.GetText(child).Equals(buttonText, StringComparison.OrdinalIgnoreCase))
                    return child;
            }
            return IntPtr.Zero; // không dùng null
        }
    }
    public class WindowElement
    {
        public IntPtr Handle { get; init; }   // HWND — dùng cho mọi Win32 call
        public string ClassName { get; init; }   // "Button", "Edit", "ComboBox"...
        public string Text { get; init; }   // WindowText / label
        public int ControlId { get; init; }   // ID nội bộ (GetDlgCtrlID)
        public IntPtr Parent { get; init; }   // HWND của cha
        public int ProcessId { get; init; }
        public string ProcessName { get; init; }
        public System.Drawing.Rectangle Rect { get; init; }   // vị trí trên màn hình
        public bool IsVisible { get; init; }
        public bool IsEnabled { get; init; }
        public int IndexAmongSiblings { get; init; }       // thứ tự trong cùng cha

        public bool IsValid => Handle != IntPtr.Zero;

        public override string ToString() =>
            $"[0x{Handle.ToInt64():X}] Class=\"{ClassName}\" Text=\"{Text}\" " +
            $"CtrlId={ControlId} Idx={IndexAmongSiblings} " +
            $"Pid={ProcessId}({ProcessName}) Rect={Rect} " +
            $"Visible={IsVisible} Enabled={IsEnabled}";
    }

    // ──────────────────────────────────────────────────────────────
    // 2. Tiêu chí tìm kiếm — truyền những gì bạn biết, bỏ qua phần còn lại
    // ──────────────────────────────────────────────────────────────

    public class ElementQuery
    {
        /// <summary>Class name chính xác. Ví dụ: "Button", "Edit".</summary>
        public string ClassName { get; set; }

        /// <summary>Text chứa chuỗi này (không phân biệt hoa thường).</summary>
        public string TextContains { get; set; }

        /// <summary>Text khớp chính xác (không phân biệt hoa thường).</summary>
        public string TextExact { get; set; }

        /// <summary>
        /// Text khớp sau khi strip ký tự & (access key).
        /// Dùng cho button dialog của Windows như "Do&n't Save".
        /// </summary>
        public string TextStripped { get; set; }

        /// <summary>Control ID (GetDlgCtrlID). Ổn định nhất — không đổi theo ngôn ngữ.</summary>
        public int? ControlId { get; set; }

        /// <summary>Chỉ tìm trong cha này. Nếu null → tìm toàn bộ desktop.</summary>
        public IntPtr? Parent { get; set; }

        /// <summary>Chỉ lấy visible control.</summary>
        public bool OnlyVisible { get; set; } = true;

        /// <summary>Chỉ lấy enabled control.</summary>
        public bool OnlyEnabled { get; set; } = false;

        /// <summary>
        /// Lấy kết quả thứ N (0-based) khi có nhiều control thỏa mãn.
        /// Ví dụ: 3 nút "OK" → Index=1 lấy cái thứ 2.
        /// </summary>
        public int Index { get; set; } = 0;

        /// <summary>Chỉ tìm trong process này (theo tên, ví dụ "notepad").</summary>
        public string ProcessName { get; set; }
    }
}