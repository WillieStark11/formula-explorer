using System;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Excel = Microsoft.Office.Interop.Excel;

internal static class KeyboardLayoutRegression
{
    [DllImport("user32.dll")] private static extern IntPtr SendMessage(IntPtr window, uint message, IntPtr wParam, IntPtr lParam);
    [DllImport("user32.dll")] private static extern uint GetWindowThreadProcessId(IntPtr window, out uint process);
    [DllImport("user32.dll")] private static extern IntPtr GetKeyboardLayout(uint thread);
    [DllImport("user32.dll")] private static extern IntPtr GetForegroundWindow();
    [DllImport("user32.dll")] private static extern bool SetForegroundWindow(IntPtr window);
    [DllImport("user32.dll")] private static extern void keybd_event(byte key, byte scan, uint flags, UIntPtr extra);

    private static void SetLayout(IntPtr window, string name)
    {
        var layout = InputLanguage.InstalledInputLanguages.Cast<InputLanguage>().First(l => l.Culture.Name == name);
        SendMessage(window, 0x0050 /* WM_INPUTLANGCHANGEREQUEST */, IntPtr.Zero, layout.Handle);
        var thread = GetWindowThreadProcessId(window, out _);
        if (GetKeyboardLayout(thread) != layout.Handle) throw new Exception("Excel did not switch to " + name);
    }

    private static void PressShortcut(IntPtr window, params Keys[] keys)
    {
        SetForegroundWindow(window);
        if (GetForegroundWindow() != window) throw new Exception("The test workbook must have focus");
        // Use the physical keys, independent of the test runner's input language.
        foreach (var key in keys) keybd_event((byte)key, 0, 0, UIntPtr.Zero);
        foreach (var key in keys.Reverse()) keybd_event((byte)key, 0, 2, UIntPtr.Zero);
    }

    private static void WaitFor(Func<bool> ready, string check)
    {
        var timer = Stopwatch.StartNew();
        // Let Excel finish the command and process key-up messages before sending another chord.
        do
        {
            Thread.Sleep(100);
            if (ready())
            {
                Console.WriteLine("PASS " + check);
                return;
            }
        } while (timer.Elapsed.TotalSeconds < 10);
        throw new TimeoutException(check);
    }

    internal static void Run(Excel.Application excel, Excel.Workbook book, string xll, string initialLayout)
    {
        excel.Visible = true;
        book.Activate();
        var window = new IntPtr(excel.Hwnd);
        var sheet = (Excel.Worksheet)book.ActiveSheet;
        var cell = sheet.Range["A1"];
        var destination = sheet.Range["B1"];
        const string formula = "=C1+2";
        cell.Formula = formula;
        cell.Select();
        var originalFill = cell.Interior.Color;
        SetLayout(window, initialLayout);
        if (!excel.RegisterXLL(xll)) throw new Exception("RegisterXLL failed");
        WaitFor(() => ((string)excel.Run("FormulaExplorer_PrivacyState")).StartsWith("indexMemory=True;requested=False;cells=0"), "startup in " + initialLayout);
        excel.Run("FormulaExplorer_TestMode");
        var otherLayout = initialLayout == "en-US" ? "ru-RU" : "en-US";
        foreach (var layout in new[] { initialLayout, otherLayout })
        {
            SetLayout(window, layout);
            PressShortcut(window, Keys.ControlKey, Keys.ShiftKey, Keys.M);
            WaitFor(() => !Equals(cell.Interior.Color, originalFill), "Ctrl+Shift+M enables map in " + layout);
            PressShortcut(window, Keys.ControlKey, Keys.ShiftKey, Keys.M);
            WaitFor(() => Equals(cell.Interior.Color, originalFill), "Ctrl+Shift+M restores fill in " + layout);
            destination.ClearContents();
            cell.Select();
            PressShortcut(window, Keys.ControlKey, Keys.C);
            WaitFor(() => ((string)excel.Run("FormulaExplorer_PrivacyState")).Contains("copy=True"), "Ctrl+C captures source in " + layout);
            destination.Select();
            PressShortcut(window, Keys.ControlKey, Keys.Menu, Keys.F);
            WaitFor(() => Equals(destination.Formula, formula), "Ctrl+Alt+F pastes the original reference in " + layout);
        }
        excel.Run("FormulaExplorer_TestMode"); // Re-register after the layout switch.
        PressShortcut(window, Keys.ControlKey, Keys.ShiftKey, Keys.M);
        WaitFor(() => !Equals(cell.Interior.Color, originalFill), "shortcut after re-registration in " + otherLayout);
        PressShortcut(window, Keys.ControlKey, Keys.ShiftKey, Keys.M);
        WaitFor(() => Equals(cell.Interior.Color, originalFill), "final fill restored");
    }
}
