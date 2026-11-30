using System;
using System.Runtime.InteropServices;
using System.Text;

namespace FormulaExplorer.AddIn
{
    internal static class Native
    {
        [StructLayout(LayoutKind.Sequential)] internal struct Rect { public int Left, Top, Right, Bottom; }
        [DllImport("user32.dll")] internal static extern bool GetWindowRect(IntPtr hwnd, out Rect rect);
        [DllImport("dwmapi.dll")] private static extern int DwmGetWindowAttribute(IntPtr hwnd,int attribute,out Rect rect,int size);
        internal static Rect VisibleFrame(IntPtr hwnd) { if(DwmGetWindowAttribute(hwnd,9,out var rect,Marshal.SizeOf(typeof(Rect)))!=0)GetWindowRect(hwnd,out rect);return rect; }
        [DllImport("user32.dll")] internal static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] internal static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint process);
        [DllImport("user32.dll")] internal static extern bool IsIconic(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern bool IsWindow(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern bool SetForegroundWindow(IntPtr hwnd);
        [DllImport("user32.dll")] internal static extern IntPtr SetFocus(IntPtr hwnd);
        [DllImport("user32.dll", CharSet = CharSet.Unicode)] internal static extern int GetClassName(IntPtr hwnd, StringBuilder text, int count);
        [DllImport("user32.dll")] internal static extern bool EnumChildWindows(IntPtr hwnd, EnumProc callback, IntPtr parameter);
        internal delegate bool EnumProc(IntPtr hwnd, IntPtr param);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongW")] private static extern int GetWindowLong32(IntPtr hwnd, int index);
        [DllImport("user32.dll", EntryPoint = "GetWindowLongPtrW")] private static extern IntPtr GetWindowLong64(IntPtr hwnd, int index);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongW")] private static extern int SetWindowLong32(IntPtr hwnd, int index, int value);
        [DllImport("user32.dll", EntryPoint = "SetWindowLongPtrW")] private static extern IntPtr SetWindowLong64(IntPtr hwnd, int index, IntPtr value);
        internal static long GetStyle(IntPtr hwnd) => IntPtr.Size == 8 ? GetWindowLong64(hwnd, -20).ToInt64() : GetWindowLong32(hwnd, -20);
        internal static void SetStyle(IntPtr hwnd, long style) { if (IntPtr.Size == 8) SetWindowLong64(hwnd, -20, new IntPtr(style)); else SetWindowLong32(hwnd, -20, (int)style); }
        [DllImport("user32.dll")] internal static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
        [DllImport("user32.dll")] internal static extern uint GetClipboardSequenceNumber();
        [DllImport("user32.dll")] internal static extern IntPtr GetClipboardOwner();
        [DllImport("user32.dll")] internal static extern IntPtr GetFocus();
        [StructLayout(LayoutKind.Sequential)] internal struct GuiThreadInfo { public uint Size, Flags; public IntPtr Active, Focus, Capture, MenuOwner, MoveSize, Caret; public Rect CaretRect; }
        [DllImport("user32.dll")] private static extern bool GetGUIThreadInfo(uint thread, ref GuiThreadInfo info);
        internal static bool InMenuOrMoveSize()
        { var info = new GuiThreadInfo { Size = (uint)Marshal.SizeOf(typeof(GuiThreadInfo)) }; return GetGUIThreadInfo(0, ref info) && (info.Flags & 0x1c) != 0; }
        internal static IntPtr Grid(IntPtr excel)
        { var result = IntPtr.Zero; EnumChildWindows(excel, (hwnd, p) => { var text = new StringBuilder(128); GetClassName(hwnd, text, text.Capacity); if (text.ToString() == "EXCEL7") { result = hwnd; return false; } return true; }, IntPtr.Zero); return result; }
        internal static void FocusExcel(IntPtr hwnd) { if (!IsWindow(hwnd)) return; SetForegroundWindow(hwnd); var grid = Grid(hwnd); if (grid != IntPtr.Zero) SetFocus(grid); }
    }
}
