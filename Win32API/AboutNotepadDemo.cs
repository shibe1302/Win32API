using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Win32API
{
    class AboutNotepadDemo
    {
        static void Main()
        {
            Console.OutputEncoding = System.Text.Encoding.UTF8;

            // ── 1. Mở Notepad ────────────────────────────────────────
            Log("Mở Notepad...");
            Process.Start("notepad.exe");

            IntPtr hNotepad = Win32Helper.WaitForWindow("Untitled - Notepad", timeoutMs: 5000);
            if (hNotepad == IntPtr.Zero)
                hNotepad = Win32Helper.WaitForWindow("Notepad", timeoutMs: 3000);

            if (hNotepad == IntPtr.Zero) { Log("[LỖI] Không tìm thấy Notepad."); return; }
            Log($"Tìm thấy Notepad → 0x{hNotepad.ToInt64():X}");

            // ── 2. Mở menu Help bằng Alt+H ───────────────────────────
            // Alt+H → mở menu Help
            // Sau đó gửi 'A' → chọn "About Notepad"
            Log("Mở menu Help (Alt+H)...");
            Win32Helper.BringToFront(hNotepad);
            Thread.Sleep(300);

            Win32Helper.SendAltKey(hNotepad, (int)'H', focusDelayMs: 100);
            Thread.Sleep(1000); // chờ menu mổ ra

            // ── 3. Chọn "About Notepad" bằng phím A ──────────────────
            Log("Chọn About Notepad (A)...");
            Win32Helper.PressKey((byte)'A');
            Thread.Sleep(400);
            Thread.Sleep(600); // chờ dialog About hiện ra

            // ── 4. Tìm dialog About Notepad ──────────────────────────
            // Title thường là "About Notepad" trên cả Win10 lẫn Win11
            IntPtr hAbout = Win32Helper.WaitForWindow("About Notepad", timeoutMs: 3000);
            if (hAbout == IntPtr.Zero)
            {
                Log("[LỖI] Không tìm thấy dialog About Notepad.");
                return;
            }
            Log($"Tìm thấy dialog About Notepad → 0x{hAbout.ToInt64():X}\n");

            // ── 5. Dump toàn bộ element ───────────────────────────────
            Log("=== DumpElements — About Notepad dialog ===\n");
            Win32Helper.DumpElements(hAbout);

            // ── 6. FindAllElements và in chi tiết từng element ────────
            Log("\n=== FindAllElements — chi tiết từng element ===\n");
            var elements = Win32Helper.FindAllElements(new ElementQuery
            {
                Parent = hAbout,
                OnlyVisible = false  // lấy cả hidden để thấy đủ
            });

            for (int i = 0; i < elements.Count; i++)
            {
                var e = elements[i];
                Console.WriteLine($"── Element [{i}] ─────────────────────────────");
                Console.WriteLine($"  Handle    : 0x{e.Handle.ToInt64():X}");
                Console.WriteLine($"  ClassName : {e.ClassName}");
                Console.WriteLine($"  Text      : \"{e.Text}\"");
                Console.WriteLine($"  ControlId : {e.ControlId}");
                Console.WriteLine($"  Parent    : 0x{e.Parent.ToInt64():X}");
                Console.WriteLine($"  Process   : {e.ProcessName} (PID {e.ProcessId})");
                Console.WriteLine($"  Rect      : {e.Rect}");
                Console.WriteLine($"  Visible   : {e.IsVisible}  Enabled: {e.IsEnabled}");
                Console.WriteLine($"  Index     : {e.IndexAmongSiblings}");
            }

            // ── 7. Đóng dialog ────────────────────────────────────────
            Console.WriteLine("\nNhấn Enter để đóng dialog About...");
            Console.ReadLine();

            var okBtn = Win32Helper.FindElement(new ElementQuery
            {
                Parent = hAbout,
                ClassName = "Button",
                TextStripped = "OK"
            });

            if (okBtn.IsValid)
            {
                Log($"Click nút OK (ControlId={okBtn.ControlId})...");
                Win32Helper.ClickButton(okBtn.Handle);
            }

            Thread.Sleep(300);

            // Đóng Notepad
            Log("Đóng Notepad...");
            Win32Helper.SendClose(hNotepad);
            Thread.Sleep(500);
            IntPtr hDialog = Win32Helper.WaitForWindow("Notepad", timeoutMs: 2000);
            if (hDialog != IntPtr.Zero && hDialog != hNotepad)
            {
                var dontSave = Win32Helper.FindElement(new ElementQuery
                {
                    Parent = hDialog,
                    ClassName = "Button",
                    TextStripped = "Don't Save",
                    OnlyEnabled = true
                });
                if (dontSave.IsValid) Win32Helper.ClickButton(dontSave.Handle);
            }

            Log("Hoàn tất.");
        }

        static void Log(string msg) =>
            Console.WriteLine($"[{DateTime.Now:HH:mm:ss.fff}] {msg}");
    }
}
