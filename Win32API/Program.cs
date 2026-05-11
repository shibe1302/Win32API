using System;
using System.Diagnostics;
using System.Threading;
using TestSystem.Infrastructure.Helpers;

namespace Demo
{
    class NotepadQuickDemo
    {
        static readonly string[] SampleTexts =
        {
            "Đây là đoạn text được sinh ngẫu nhiên lúc " + DateTime.Now.ToString("HH:mm:ss"),
            "The quick brown fox jumps over the lazy dog.",
            "Win32Helper demo — gõ text tự động không cần chạm chuột.",
            "Xin chào! Đây là automation test với Notepad.",
            "Random line: " + Guid.NewGuid().ToString(),
        };

        static void Main()
        {
            Console.OutputEncoding = System.Text.Encoding.UTF8;
            Console.InputEncoding = System.Text.Encoding.UTF8;
            // ── Chọn ngẫu nhiên một đoạn text ──────────────────────
            var rng = new Random();
            string text = SampleTexts[rng.Next(SampleTexts.Length)];

            Log($"Text sẽ nhập: \"{text}\"");

            // ── 1. Mở Notepad ───────────────────────────────────────
            Log("Mở Notepad...");
            Process.Start("notepad.exe");

            // ── 2. Chờ cửa sổ xuất hiện ─────────────────────────────
            // Windows 10: "Untitled - Notepad" | Windows 11: "Notepad"
            IntPtr hNotepad = Win32Helper.WaitForWindow("Untitled - Notepad", timeoutMs: 5000);
            if (hNotepad == IntPtr.Zero)
                hNotepad = Win32Helper.WaitForWindow("Notepad", timeoutMs: 3000);

            if (hNotepad == IntPtr.Zero)
            {
                Log("[LỖI] Không tìm thấy cửa sổ Notepad. Thoát.");
                return;
            }
            Log($"Tìm thấy Notepad → handle 0x{hNotepad.ToInt64():X}");

            // ── 3. Tìm Edit control (vùng gõ text) ──────────────────
            IntPtr hEdit = Win32Helper.FindChildByClass(hNotepad, "Edit");
            if (hEdit == IntPtr.Zero)
                hEdit = Win32Helper.FindChildByClass(hNotepad, "RichEditD2DPT"); // Win11

            if (hEdit == IntPtr.Zero)
            {
                Log("[LỖI] Không tìm thấy Edit control bên trong Notepad.");
                return;
            }
            Log($"Tìm thấy Edit control → class \"{Win32Helper.GetClassName(hEdit)}\"");

            // ── 4. Nhập text (TypeText — gõ từng ký tự như người dùng thật) ──
            Log("Đang nhập text...");
            Win32Helper.BringToFront(hNotepad);
            Thread.Sleep(200);
            Win32Helper.TypeText(hEdit, text, delayMs: 25);
            Log("Nhập xong.");

            Thread.Sleep(500); // nghỉ 0.5s cho dễ quan sát

            // ── 5. Đóng cửa sổ bằng Alt+F4 ─────────────────────────
            Log("Gửi Alt+F4 để đóng Notepad...");
            Win32Helper.SendClose(hNotepad);

            // ── 6. Chờ dialog "Do you want to save?" ────────────────
            // Dialog có title "Notepad" (cả Win10 lẫn Win11)
            Thread.Sleep(800);
            IntPtr hDialog = Win32Helper.WaitForWindow("Notepad", timeoutMs: 3000);

            if (hDialog == IntPtr.Zero || hDialog == hNotepad)
            {
                Log("[WARN] Không tìm thấy dialog xác nhận. Notepad có thể đã đóng rồi.");
                return;
            }
            Log($"Tìm thấy dialog xác nhận → handle 0x{hDialog.ToInt64():X}");

            foreach (IntPtr child in Win32Helper.GetAllChildren(hDialog))
            {
                if (Win32Helper.GetClassName(child) == "Button")
                {
                    string txt = Win32Helper.GetText(child);
                    Console.Write($"  Button: \"{txt}\" → ");
                    foreach (char c in txt) Console.Write($"U+{(int)c:X4} ");
                    Console.WriteLine();
                }
            }
            // ── 7. Tìm nút "Don't Save" / "No" rồi click ────────────
            // Thay dòng chain ?? bằng:
            IntPtr hDontSave = Win32Helper.FirstFound(hDialog, "Do&n't Save", "Don't Save", "No");

            if (hDontSave != IntPtr.Zero)
            {
                Log($"Tìm thấy nút \"{Win32Helper.GetText(hDontSave)}\" → click...");
                Win32Helper.ClickButton(hDontSave);
            }
            else
            {
                // Fallback: Tab đến nút thứ 2 (thường là Don't Save) rồi Enter
                Log("[WARN] Không tìm thấy nút Don't Save, dùng Tab+Enter...");
                Win32Helper.BringToFront(hDialog);
                Thread.Sleep(100);
                Win32Helper.SendTab(hDialog);
                Thread.Sleep(100);
                Win32Helper.SendEnter(hDialog);
            }

            Thread.Sleep(400);
            Log("Hoàn tất — Notepad đã đóng, không lưu file.");
        }

        // ── Tìm Button con theo text (không phân biệt hoa thường) ───
        // Đổi return type từ IntPtr? → IntPtr
        static IntPtr FindButton(IntPtr hParent, string buttonText)
        {
            foreach (IntPtr child in Win32Helper.GetAllChildren(hParent))
            {
                if (Win32Helper.GetClassName(child) == "Button" &&
                    Win32Helper.GetText(child).Equals(buttonText, StringComparison.OrdinalIgnoreCase))
                    return child;
            }
            return IntPtr.Zero;  // thay vì null
        }

        static void Log(string msg) =>
            Console.WriteLine($"[{DateTime.Now:HH:mm:ss.fff}] {msg}");
    }
}