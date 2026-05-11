using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading.Tasks;

namespace Win32API
{
    public static partial class Win32Helper
    {
        [DllImport("user32.dll")]
        private static extern int GetDlgCtrlID(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        // ── API chính ─────────────────────────────────────────────

        /// <summary>
        /// Tìm element đầu tiên thỏa mãn query.
        /// Trả về WindowElement.IsValid == false nếu không tìm thấy.
        /// </summary>
        public static WindowElement FindElement(ElementQuery q)
        {
            var all = FindAllElements(q);
            return all.Count > q.Index ? all[q.Index] : new WindowElement();
        }

        /// <summary>
        /// Tìm tất cả element thỏa mãn query.
        /// </summary>
        public static List<WindowElement> FindAllElements(ElementQuery q)
        {
            IntPtr root = q.Parent ?? IntPtr.Zero;
            var handles = new List<IntPtr>();

            // Thu thập handles
            EnumChildWindows(root, (hWnd, _) =>
            {
                handles.Add(hWnd);
                return true;
            }, IntPtr.Zero);

            // Lọc theo query
            var results = new List<WindowElement>();
            var counters = new Dictionary<IntPtr, int>(); // đếm index theo parent

            foreach (IntPtr hWnd in handles)
            {
                if (!Matches(hWnd, q)) continue;

                IntPtr parent = GetParent(hWnd);
                if (!counters.ContainsKey(parent)) counters[parent] = 0;
                int idx = counters[parent]++;

                results.Add(Snapshot(hWnd, idx));
            }

            return results;
        }

        /// <summary>
        /// Dump toàn bộ element con của một cửa sổ ra console.
        /// Dùng để khám phá UI khi chưa biết cần tìm gì.
        /// </summary>
        public static void DumpElements(IntPtr hParent)
        {
            Console.WriteLine($"{"Handle",-12} {"CtrlID",-8} {"Class",-22} {"Text",-35} {"Vis",-5} {"En",-5} {"Rect"}");
            Console.WriteLine(new string('─', 110));

            int i = 0;
            EnumChildWindows(hParent, (hWnd, _) =>
            {
                var e = Snapshot(hWnd, i++);
                string text = e.Text.Length > 33 ? e.Text.Substring(0, 30) + "..." : e.Text;
                Console.WriteLine(
                    $"0x{e.Handle.ToInt64():X,-10} {e.ControlId,-8} {e.ClassName,-22} {text,-35} " +
                    $"{e.IsVisible,-5} {e.IsEnabled,-5} {e.Rect}");
                return true;
            }, IntPtr.Zero);
        }

        // ── Internal helpers ──────────────────────────────────────

        private static bool Matches(IntPtr hWnd, ElementQuery q)
        {
            // Class name
            if (q.ClassName != null &&
                GetClassName(hWnd) != q.ClassName)
                return false;

            // Control ID
            if (q.ControlId.HasValue &&
                GetDlgCtrlID(hWnd) != q.ControlId.Value)
                return false;

            string text = GetText(hWnd);

            // Text exact
            if (q.TextExact != null &&
                !text.Equals(q.TextExact, StringComparison.OrdinalIgnoreCase))
                return false;

            // Text contains
            if (q.TextContains != null &&
                text.IndexOf(q.TextContains, StringComparison.OrdinalIgnoreCase) < 0)
                return false;

            // Text stripped (bỏ & access key)
            if (q.TextStripped != null &&
                !text.Replace("&", "").Equals(q.TextStripped, StringComparison.OrdinalIgnoreCase))
                return false;

            // Visibility
            if (q.OnlyVisible && !IsWindowVisible(hWnd))
                return false;

            // Enabled
            if (q.OnlyEnabled && !IsWindowEnabled(hWnd))
                return false;

            // Process name
            if (q.ProcessName != null)
            {
                GetWindowThreadProcessId(hWnd, out uint pid);
                try
                {
                    var proc = Process.GetProcessById((int)pid);
                    if (!proc.ProcessName.Equals(q.ProcessName, StringComparison.OrdinalIgnoreCase))
                        return false;
                }
                catch { return false; }
            }

            return true;
        }

        private static WindowElement Snapshot(IntPtr hWnd, int index)
        {
            GetWindowThreadProcessId(hWnd, out uint pid);
            string procName = "";
            try { procName = Process.GetProcessById((int)pid).ProcessName; } catch { }

            return new WindowElement
            {
                Handle = hWnd,
                ClassName = GetClassName(hWnd),
                Text = GetText(hWnd),
                ControlId = GetDlgCtrlID(hWnd),
                Parent = GetParent(hWnd),
                ProcessId = (int)pid,
                ProcessName = procName,
                Rect = GetWindowRect(hWnd),
                IsVisible = IsWindowVisible(hWnd),
                IsEnabled = IsWindowEnabled(hWnd),
                IndexAmongSiblings = index,
            };
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetParent(IntPtr hWnd);
    }
}
