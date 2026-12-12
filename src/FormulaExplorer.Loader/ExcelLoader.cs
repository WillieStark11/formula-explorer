using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using Extensibility;
using Microsoft.Win32;
using Excel = Microsoft.Office.Interop.Excel;

[assembly: ComVisible(false)]

namespace FormulaExplorer.Loader
{
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    [Guid("B41261BB-1BA2-483A-AAB9-A22013F52583")]
    [ProgId("FormulaExplorer.Loader")]
    public sealed class ExcelLoader : IDTExtensibility2
    {
        private Excel.Application? _startup;

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr GetModuleHandle(string name);

        public void OnConnection(object application, ext_ConnectMode mode, object addIn, ref Array custom)
        {
            var excel = (Excel.Application)application;
            if (mode == ext_ConnectMode.ext_cm_Startup)
                _startup = excel;
            else
                Load(excel);
        }

        public void OnStartupComplete(ref Array custom)
        {
            var excel = _startup;
            _startup = null;
            if (excel != null) Load(excel);
        }

        private static void Load(Excel.Application excel)
        {
            string name = Environment.Is64BitProcess ? "FormulaExplorer-AddIn64.xll" : "FormulaExplorer-AddIn.xll";
            if (GetModuleHandle(name) != IntPtr.Zero || HasUserRegistration(name)) return;

            var folder = Path.GetDirectoryName(typeof(ExcelLoader).Assembly.Location)!;
            var path = Path.Combine(folder, name);
            if (!File.Exists(path)) throw new FileNotFoundException("Отсутствует модуль Formula Explorer.", path);
            if (!excel.RegisterXLL(path)) throw new COMException("Excel не загрузил " + path);
        }

        // A previous per-user or portable installation may still be queued
        // in Excel's startup list. Never execute a path read from the profile.
        private static bool HasUserRegistration(string name)
        {
            using (var options = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Excel\Options"))
            {
                if (options == null) return false;
                foreach (string value in options.GetValueNames())
                {
                    if (!Regex.IsMatch(value, @"^OPEN\d*$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)) continue;
                    if (!(options.GetValue(value) is string command)) continue;
                    var path = command.Trim();
                    if (path.StartsWith("/R ", StringComparison.OrdinalIgnoreCase)) path = path.Substring(3).Trim();
                    path = path.Trim('"');
                    if (path.EndsWith(@"\" + name, StringComparison.OrdinalIgnoreCase) && File.Exists(path)) return true;
                }
                return false;
            }
        }

        public void OnDisconnection(ext_DisconnectMode mode, ref Array custom) => _startup = null;
        public void OnBeginShutdown(ref Array custom) => _startup = null;
        public void OnAddInsUpdate(ref Array custom) { }
    }
}
