using System;
using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace RibCaio03.Shortcuts
{
    /// <summary>
    /// Thread-local keyboard hook that maps the shortcuts advertised in the
    /// ribbon screentips to font color, alignment, distribute, and table commands.
    /// </summary>
    public class FontColorShortcuts : IDisposable
    {
        private const int WH_KEYBOARD = 2;
        private const int VK_SHIFT = 0x10;
        private const int VK_CONTROL = 0x11;
        private const int VK_MENU = 0x12;
        private const uint GA_ROOT = 2;

        private delegate IntPtr HookProc(int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr hwnd, uint gaFlags);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(int idHook, HookProc lpfn, IntPtr hMod, uint dwThreadId);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UnhookWindowsHookEx(IntPtr hhk);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(IntPtr hhk, int nCode, IntPtr wParam, IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern short GetKeyState(int nVirtKey);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();

        // Keep a reference so the GC does not collect the delegate.
        private readonly HookProc hookProc;
        private IntPtr hookHandle;

        /// <summary>
        /// Raised for a recognised alignment shortcut. Return true to swallow the key.
        /// </summary>
        public Func<string, bool> AlignmentRequested { get; set; }
        public Func<string, bool> TableCommandRequested { get; set; }
        public Func<int, bool> FontColorRequested { get; set; }

        public FontColorShortcuts()
        {
            hookProc = HookCallback;
            hookHandle = SetWindowsHookEx(WH_KEYBOARD, hookProc, IntPtr.Zero, GetCurrentThreadId());
            if (hookHandle == IntPtr.Zero)
            {
                throw new Win32Exception(Marshal.GetLastWin32Error());
            }
        }

        public bool IsHooked => hookHandle != IntPtr.Zero;

        public static bool IsForegroundWindow(int hwnd)
        {
            var activeWindow = (IntPtr)hwnd;
            var foregroundWindow = GetForegroundWindow();

            return activeWindow != IntPtr.Zero &&
                foregroundWindow != IntPtr.Zero &&
                GetAncestor(activeWindow, GA_ROOT) == GetAncestor(foregroundWindow, GA_ROOT);
        }

        /// <summary>
        /// Maps a key + modifier combination to an alignment action tag, or null.
        /// </summary>
        public static string GetAlignmentAction(Keys key, bool control, bool shift, bool alt)
        {
            if (control && shift && !alt)
            {
                switch (key)
                {
                    case Keys.Up: return "Top";
                    case Keys.Down: return "Bottom";
                    case Keys.Left: return "Left";
                    case Keys.Right: return "Right";
                }
            }
            else if (control && alt && !shift)
            {
                switch (key)
                {
                    case Keys.Down: return "Center";
                    case Keys.Up: return "Middle";
                }
            }
            else if (alt && shift && !control)
            {
                switch (key)
                {
                    case Keys.Right: return "Horizontal";
                    case Keys.Left: return "Vertical";
                }
            }

            return null;
        }

        public static string GetTableCommand(Keys key, bool control, bool shift, bool alt)
        {
            if (!control || !shift || !alt)
            {
                return null;
            }

            switch (key)
            {
                case Keys.Up: return "TableInsertRowsAbove";
                case Keys.Down: return "TableInsertRowsBelow";
                case Keys.Left: return "TableInsertColumnsLeft";
                case Keys.Right: return "TableInsertColumnsRight";
                case Keys.R: return "TableDeleteRows";
                case Keys.C: return "TableDeleteColumns";
                default: return null;
            }
        }

        public static int? GetFontColorIndex(Keys key, bool control, bool shift, bool alt)
        {
            if (!control || !shift || alt)
            {
                return null;
            }

            switch (key)
            {
                case Keys.D1: return 4;
                case Keys.D2: return 5;
                case Keys.D3: return 0;
                case Keys.D4: return 1;
                case Keys.D5: return 2;
                case Keys.D6: return 3;
                default: return null;
            }
        }

        private static bool IsKeyDown(int virtualKey) => (GetKeyState(virtualKey) & 0x8000) != 0;

        private IntPtr HookCallback(int nCode, IntPtr wParam, IntPtr lParam)
        {
            // Bit 31 of lParam is the transition state: 0 = key down.
            if (nCode >= 0 && (lParam.ToInt64() & 0x80000000) == 0)
            {
                var key = (Keys)wParam.ToInt32();
                var control = IsKeyDown(VK_CONTROL);
                var shift = IsKeyDown(VK_SHIFT);
                var alt = IsKeyDown(VK_MENU);
                var action = GetAlignmentAction(key, control, shift, alt);
                var handler = AlignmentRequested;
                if (action == null)
                {
                    action = GetTableCommand(key, control, shift, alt);
                    handler = TableCommandRequested;
                }
                var colorIndex = GetFontColorIndex(key, control, shift, alt);
                var colorHandler = FontColorRequested;
                if ((action != null && handler != null) || (colorIndex.HasValue && colorHandler != null))
                {
                    try
                    {
                        if ((action != null && handler != null && handler(action)) ||
                            (colorIndex.HasValue && colorHandler != null && colorHandler(colorIndex.Value)))
                        {
                            return (IntPtr)1;
                        }
                    }
                    catch (COMException)
                    {
                        // PowerPoint busy; let the key through.
                    }
                }
            }

            return CallNextHookEx(hookHandle, nCode, wParam, lParam);
        }

        public void Dispose()
        {
            if (hookHandle != IntPtr.Zero)
            {
                UnhookWindowsHookEx(hookHandle);
                hookHandle = IntPtr.Zero;
            }

            AlignmentRequested = null;
            TableCommandRequested = null;
            FontColorRequested = null;
            GC.SuppressFinalize(this);
        }

        ~FontColorShortcuts()
        {
            if (hookHandle != IntPtr.Zero)
            {
                UnhookWindowsHookEx(hookHandle);
            }
        }
    }
}
