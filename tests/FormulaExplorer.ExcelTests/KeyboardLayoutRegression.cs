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
            bool done;
            try { done = ready(); }
            catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x80010001) || ex.ErrorCode == unchecked((int)0x8001010A))
            { continue; }
            if (done)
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
        void CheckTrace(bool dependents, string layout)
        {
            string mode = dependents ? "Dependents" : "Precedents";
            string chord = dependents ? "Ctrl+Shift+Tab" : "Ctrl+Tab";
            var source = dependents ? sheet.Range["C1"] : cell;
            source.Select();
            if (dependents) PressShortcut(window, Keys.ControlKey, Keys.ShiftKey, Keys.Tab);
            else PressShortcut(window, Keys.ControlKey, Keys.Tab);
            WaitFor(() => (string)excel.Run("FormulaExplorer_TraceMode") == mode &&
                ((string)excel.Run("FormulaExplorer_TraceFocus")).Contains("foreground=True;tree=True"),
                chord + " opens " + mode + " in " + layout);
            var trace = GetForegroundWindow();
            GetWindowThreadProcessId(window, out var owner);
            GetWindowThreadProcessId(trace, out var current);
            if (trace == window || current != owner) throw new Exception("Trace lost the keyboard focus");
            PressShortcut(trace, Keys.Escape);
            WaitFor(() => (string)excel.Run("FormulaExplorer_TraceMode") == "closed" &&
                excel.ActiveCell.Address == source.Address, "Esc closes " + mode + " in " + layout);
        }
        var otherLayout = initialLayout == "en-US" ? "ru-RU" : "en-US";
        foreach (var layout in new[] { initialLayout, otherLayout })
        {
            SetLayout(window, layout);
            CheckTrace(false, layout);
            CheckTrace(true, layout);
            cell.Select();
            PressShortcut(window, Keys.ControlKey, Keys.ShiftKey, Keys.M);
            WaitFor(() => !Equals(cell.Interior.Color, originalFill), "Ctrl+Shift+M enables map in " + layout);
            PressShortcut(window, Keys.ControlKey, Keys.ShiftKey, Keys.M);
            WaitFor(() => Equals(cell.Interior.Color, originalFill), "Ctrl+Shift+M restores fill in " + layout);
            var number = sheet.Range["C1"];
            number.Value2 = -125d; number.NumberFormat = "0.0000"; number.ColumnWidth = 12d; number.Select();
            PressShortcut(window, Keys.ControlKey, Keys.Menu, Keys.D1);
            WaitFor(() => (string)number.Text == "(125)" && Equals(number.Value2, -125d),
                "Ctrl+Alt+1 formats without changing the value in " + layout);

            var label = sheet.Range["D1"];
            label.Value2 = "Column width regression"; label.ColumnWidth = 3d; sheet.Range["D1:D2"].Select();
            var adjacentWidth = number.ColumnWidth;
            PressShortcut(window, Keys.ControlKey, Keys.ShiftKey, Keys.W);
            WaitFor(() => (double)label.ColumnWidth > 10d && Equals(number.ColumnWidth, adjacentWidth),
                "Ctrl+Shift+W fits only the selected column in " + layout);

            foreach (var copy in new[] { Keys.C, Keys.Insert })
            {
                destination.ClearContents();
                cell.Select();
                PressShortcut(window, Keys.ControlKey, copy);
                WaitFor(() => ((string)excel.Run("FormulaExplorer_PrivacyState")).Contains("copy=True"),
                    "Ctrl+" + copy + " captures source in " + layout);
                destination.Select();
                PressShortcut(window, Keys.ControlKey, Keys.Menu, Keys.F);
                WaitFor(() => Equals(destination.Formula, formula), "Ctrl+Alt+F pastes the original reference in " + layout);
            }
        }
        excel.Run("FormulaExplorer_TestMode"); // Re-register after the layout switch.
        PressShortcut(window, Keys.ControlKey, Keys.ShiftKey, Keys.M);
        WaitFor(() => !Equals(cell.Interior.Color, originalFill), "shortcut after re-registration in " + otherLayout);
        PressShortcut(window, Keys.ControlKey, Keys.ShiftKey, Keys.M);
        WaitFor(() => Equals(cell.Interior.Color, originalFill), "final fill restored");
    }
}
