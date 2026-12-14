using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace RibCaio03
{
    internal sealed class FontColorShortcuts : IDisposable
    {
        private const int WhKeyboard = 2;
        private const uint GaRoot = 2;

        // Existing Ribbon1 color order:
        // Accent 1–4, Background 1, Text 1.
        private readonly int[] colorIndexes = { 4, 5, 0, 1, 2, 3 };
        private readonly bool[] handledKeys = new bool[256];
        private readonly Func<string, bool> applyAlignment;
        private readonly KeyboardProc keyboardProc;
        private IntPtr hook;

        public FontColorShortcuts(
            Func<int, bool> applyColor,
            Func<string, bool> applyAlignment)
        {
            this.applyColor = applyColor;
            this.applyAlignment = applyAlignment;
            keyboardProc = HandleKeyboard;

            hook = SetWindowsHookEx(
                WhKeyboard,
                keyboardProc,
                IntPtr.Zero,
                GetCurrentThreadId());

            if (hook == IntPtr.Zero)
            {
                throw new Win32Exception(Marshal.GetLastWin32Error());
            }
        }

        public static bool IsForegroundWindow(int windowHandle)
        {
            var root = GetAncestor(new IntPtr(windowHandle), GaRoot);

            return root != IntPtr.Zero &&
                root == GetForegroundWindow() &&
                IsWindowEnabled(root);
        }

        private IntPtr HandleKeyboard(
            int code,
            IntPtr wParam,
            IntPtr lParam)
        {
            // Only process messages removed from the message queue.
            if (code == 0)
            {
                int key = unchecked((int)wParam.ToInt64());

                if (key >= 0 && key < handledKeys.Length)
                {
                    long flags = lParam.ToInt64();
                    bool keyUp = (flags & 0x80000000L) != 0;
                    bool repeated = (flags & 0x40000000L) != 0;

                    if (keyUp)
                    {
                        if (handledKeys[key])
                        {
                            handledKeys[key] = false;
                            return new IntPtr(1);
                        }
                    }
                    else if (repeated && handledKeys[key])
                    {
                        return new IntPtr(1);
                    }
                    else if (!repeated)
                    {
                        handledKeys[key] = false;

                        try
                        {
                            if (TryHandleShortcut(key))
                            {
                                handledKeys[key] = true;
                                return new IntPtr(1);
                            }
                        }
                        catch (Exception exception)
                        {
                            // Never let managed exceptions cross the
                            // native keyboard callback boundary.
                            Trace.TraceError(exception.ToString());
                        }
                    }
                }
            }

            return CallNextHookEx(hook, code, wParam, lParam);
        }

        private bool TryHandleShortcut(int key)
        {
            if (IsDown(0x5B) || IsDown(0x5C))
            {
                return false;
            }

            bool control = IsDown(0x11);
            bool shift = IsDown(0x10);
            bool alt = IsDown(0x12);

            if (control && shift && !alt)
            {
                int colorIndex = key - 0x31;

                if (colorIndex >= 0 && colorIndex < colorIndexes.Length)
                {
                    return applyColor(colorIndexes[colorIndex]);
                }

                switch (key)
                {
                    case 0x26: // Up
                        return applyAlignment("Top");

                    case 0x28: // Down
                        return applyAlignment("Bottom");

                    case 0x25: // Left
                        return applyAlignment("Left");

                    case 0x27: // Right
                        return applyAlignment("Right");
                }
            }
            else if (control && alt && !shift)
            {
                switch (key)
                {
                    case 0x28: // Down
                        return applyAlignment("Center");

                    case 0x26: // Up
                        return applyAlignment("Middle");
                }
            }
            else if (alt && shift && !control)
            {
                switch (key)
                {
                    case 0x27: // Right
                        return applyAlignment("Horizontal");

                    case 0x25: // Left
                        return applyAlignment("Vertical");
                }
            }

            return false;
        }

        private static bool IsDown(int key)
        {
            return (GetKeyState(key) & 0x8000) != 0;
        }

        public void Dispose()
        {
            if (hook != IntPtr.Zero)
            {
                UnhookWindowsHookEx(hook);
                hook = IntPtr.Zero;
            }

            GC.KeepAlive(keyboardProc);
        }

        private delegate IntPtr KeyboardProc(
            int code,
            IntPtr wParam,
            IntPtr lParam);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern IntPtr SetWindowsHookEx(
            int idHook,
            KeyboardProc callback,
            IntPtr module,
            uint threadId);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool UnhookWindowsHookEx(IntPtr hook);

        [DllImport("user32.dll")]
        private static extern IntPtr CallNextHookEx(
            IntPtr hook,
            int code,
            IntPtr wParam,
            IntPtr lParam);

        [DllImport("user32.dll")]
        private static extern short GetKeyState(int key);

        [DllImport("user32.dll")]
        private static extern IntPtr GetForegroundWindow();

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(
            IntPtr window,
            uint flags);

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool IsWindowEnabled(IntPtr window);

        [DllImport("kernel32.dll")]
        private static extern uint GetCurrentThreadId();
    }
}