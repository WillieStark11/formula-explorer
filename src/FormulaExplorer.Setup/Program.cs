using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Reflection;
using System.Security.Principal;
using System.Collections.Generic;
using System.Windows.Forms;
using Microsoft.Win32;

internal static class Program
{
    private static readonly string InstallRoot = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "FormulaExplorer", "AddIn");
    private static readonly string ReleaseVersion = Application.ProductVersion;
    private const string Options = UserInstallation.Options;
    private const string ProductKey = UserInstallation.Product;
    [STAThread]
    private static int Main(string[] args)
    {
        var options = args.Select(a => a.ToLowerInvariant()).ToArray();
        bool quiet = !Environment.UserInteractive || options.Contains("--quiet") || options.Contains("/quiet")
            || options.Contains("/s") || options.Contains("/qn") || options.Contains("--verify-package");
        try
        {
            using (var identity = WindowsIdentity.GetCurrent())
            {
                quiet |= identity.IsSystem;
                var accepted = new[] { "--machine", "--current-user", "--quiet", "/quiet", "/s", "/qn",
                    "--uninstall", "--verify-package", "/norestart" };
                bool machine = identity.IsSystem || options.Contains("--machine");
                bool uninstall = options.Contains("--uninstall");
                if (options.Except(accepted).Any() || (machine && options.Contains("--current-user")) ||
                    (uninstall && options.Contains("--verify-package")))
                    return Report(87, "Проверьте параметры запуска Formula Explorer.", quiet);
                if (options.Contains("--verify-package"))
                {
                    VerifyPayload();
                    Console.WriteLine(machine ? "PASS machine payload" : "PASS package integrity; Excel architecture=" + Architecture());
                    return 0;
                }
                if (machine) return MachineSetup.Run(identity, uninstall, quiet);
                if (!Environment.UserInteractive && !options.Contains("--current-user")) return 87;
                if (identity.User == null || !(identity.User.Value.StartsWith("S-1-5-21-", StringComparison.Ordinal)
                    || identity.User.Value.StartsWith("S-1-12-1-", StringComparison.Ordinal))) return 87;
                if (quiet)
                {
                    if (Process.GetProcessesByName("EXCEL").Length > 0) return 1618;
                    if (uninstall) Uninstall(true); else Install(true);
                    return 0;
                }
                return RunPersonal(uninstall);
            }
        }
        catch (UnauthorizedAccessException ex) { return Report(5, ex.Message, quiet); }
        catch (Exception ex) { return Report(1603, ex.Message, quiet); }
    }

    internal static int Report(int code, string message, bool quiet)
    {
        if (quiet) Console.Error.WriteLine(message);
        else MessageBox.Show(message, "Formula Explorer", MessageBoxButtons.OK, MessageBoxIcon.Information);
        return code;
    }

    private static int RunPersonal(bool uninstall)
    {
        // Run from a temporary copy when updating or removing the installed setup.
        var own = Path.GetFullPath(Assembly.GetExecutingAssembly().Location);
        if (own.StartsWith(InstallRoot + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase))
        { var temporary = Path.Combine(Path.GetTempPath(), "FormulaExplorer-Setup-" + Guid.NewGuid().ToString("N") + ".exe"); File.Copy(own, temporary); Process.Start(new ProcessStartInfo(temporary, uninstall ? "--uninstall" : "") { UseShellExecute = true }); return 0; }
        Application.EnableVisualStyles(); Application.SetCompatibleTextRenderingDefault(false);
        if (uninstall) return Execute(() => Uninstall(false)) ? 0 : 1603;
        var form = new Form { Text = "Установка Formula Explorer " + ReleaseVersion, Width = 500, Height = 290, FormBorderStyle = FormBorderStyle.FixedDialog, MaximizeBox = false, StartPosition = FormStartPosition.CenterScreen };
        var label = new Label { Left = 22, Top = 20, Width = 445, Height = 130, Text = "Formula Explorer для Excel 2016 и новее\r\n\r\nУстановка для текущего пользователя.\r\nПеред установкой или обновлением закройте Excel.\r\nНадстройка работает локально и не требует аккаунта.\r\n\r\nПапка: " + InstallRoot }; form.Controls.Add(label);
        var install = new Button { Left = 210, Top = 185, Width = 125, Height = 34, Text = "Установить" }; install.Click += (s, e) => { if (Execute(() => Install(false))) form.Close(); }; form.Controls.Add(install);
        var remove = new Button { Left = 345, Top = 185, Width = 120, Height = 34, Text = "Удалить" }; remove.Click += (s, e) => { if (Execute(() => Uninstall(false))) form.Close(); }; form.Controls.Add(remove); Application.Run(form);
        return 0;
    }
    private static bool Execute(Action action)
    { try { if (Process.GetProcessesByName("EXCEL").Length > 0) throw new InvalidOperationException("Закройте Excel и повторите действие. Установщик не закрывает ваши книги автоматически."); action(); return true; } catch (Exception e) { MessageBox.Show(e.Message, "Formula Explorer", MessageBoxButtons.OK, MessageBoxIcon.Information); return false; } }
    private static string Architecture()
    {
        foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            using (var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view)) using (var key = machine.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\excel.exe"))
            {
                var path = (key?.GetValue("") as string)?.Trim('"'); if (path == null || !File.Exists(path)) continue;
                return BinaryArchitecture(path);
            }
        foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            using (var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view)) using (var key = machine.OpenSubKey(@"SOFTWARE\Microsoft\Office\ClickToRun\Configuration"))
            { var root = key?.GetValue("InstallationPath") as string; if (root != null) { var path = Path.Combine(root, "root", "Office16", "EXCEL.EXE"); if (!File.Exists(path)) path = Path.Combine(root, "Office16", "EXCEL.EXE"); if (File.Exists(path)) return BinaryArchitecture(path); } }
        throw new InvalidOperationException("Установленный Excel не найден. Требуется настольный Excel 2016 или новее.");
    }
    private static string BinaryArchitecture(string path)
    {
        if (FileVersionInfo.GetVersionInfo(path).FileMajorPart < 16) throw new InvalidOperationException("Требуется Excel 2016 или новее.");
        using (var reader = new BinaryReader(File.OpenRead(path))) { reader.BaseStream.Position = 0x3c; var offset = reader.ReadInt32(); reader.BaseStream.Position = offset; if (reader.ReadUInt32() != 0x4550) throw new InvalidDataException("Некорректный EXCEL.EXE"); var machine = reader.ReadUInt16(); if (machine == 0x8664) return "x64"; if (machine == 0x14c) return "x86"; throw new InvalidOperationException("Поддерживаются Excel x86 и x64."); }
    }
    private static void VerifyPayload()
    {
        MachineSetup.Verify();
        using (var uninstaller = Assembly.GetExecutingAssembly().GetManifestResourceStream(UserInstallation.FileName))
            if (uninstaller == null || uninstaller.Length == 0) throw new InvalidDataException("Нет программы удаления. Запустите scripts/build.ps1.");
        using (var payload = Assembly.GetExecutingAssembly().GetManifestResourceStream("payload.zip") ?? throw new InvalidDataException("Нет пакета установки"))
        using (var zip = new ZipArchive(payload, ZipArchiveMode.Read))
        {
            foreach (var required in new[] { "FormulaExplorer-AddIn.xll", "FormulaExplorer-AddIn64.xll", "FormulaExplorer.dll", "FormulaExplorer.Core.dll", "runtimes/win-x86/native/e_sqlite3.dll", "runtimes/win-x64/native/e_sqlite3.dll" })
                if (!zip.Entries.Any(entry => entry.FullName.Replace('\\', '/') == required && entry.Length > 0)) throw new InvalidDataException("Отсутствует " + required);
            foreach (var entry in zip.Entries) { if (entry.FullName.Split('/', '\\').Any(segment => segment == "..") || Path.IsPathRooted(entry.FullName)) throw new InvalidDataException("Небезопасный путь пакета"); using (var source = entry.Open()) source.CopyTo(Stream.Null); }
        }
    }
    private static void Install(bool quiet)
    {
        if (MachineInstallation.IsInstalled())
            throw new InvalidOperationException("Formula Explorer уже установлен для всех пользователей компьютера. Откройте Excel.");
        VerifyPayload(); var arch = Architecture(); var parent = Path.GetDirectoryName(InstallRoot)!; Directory.CreateDirectory(parent); var staging = Path.Combine(parent, "stage-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(staging);
        try
        {
            using (var payload = Assembly.GetExecutingAssembly().GetManifestResourceStream("payload.zip") ?? throw new InvalidOperationException("Пакет установки отсутствует. Запустите scripts/build.ps1."))
            using (var zip = new ZipArchive(payload, ZipArchiveMode.Read))
            {
                foreach (var entry in zip.Entries)
                {
                    var destination = Path.GetFullPath(Path.Combine(staging, entry.FullName)); if (!destination.StartsWith(staging + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)) throw new InvalidDataException("Недопустимый путь в пакете");
                    if (string.IsNullOrEmpty(entry.Name)) { Directory.CreateDirectory(destination); continue; }
                    Directory.CreateDirectory(Path.GetDirectoryName(destination)!); entry.ExtractToFile(destination, true);
                }
            }
            var xllName = arch == "x64" ? "FormulaExplorer-AddIn64.xll" : "FormulaExplorer-AddIn.xll"; if (!File.Exists(Path.Combine(staging, xllName))) throw new FileNotFoundException("В пакете отсутствует сборка " + arch);
            File.Copy(Assembly.GetExecutingAssembly().Location, Path.Combine(staging, "FormulaExplorer.Setup.exe"), true);
            using (var removal = Assembly.GetExecutingAssembly().GetManifestResourceStream(UserInstallation.FileName)!)
            using (var output = File.Create(Path.Combine(staging, UserInstallation.FileName)))
                removal.CopyTo(output);
            var registrations = new RegistrySnapshot(new[] { Options, ProductKey, UserInstallation.Uninstall });
            var backup = InstallRoot + ".previous"; if (Directory.Exists(backup)) DeleteOwned(backup);
            if (Directory.Exists(InstallRoot)) Directory.Move(InstallRoot, backup);
            try
            {
                Directory.Move(staging, InstallRoot); var xll = Path.Combine(InstallRoot, xllName);
                var version = ReleaseVersion;
                using (var options = Registry.CurrentUser.CreateSubKey(Options)) using (var product = Registry.CurrentUser.CreateSubKey(ProductKey))
                {
                    var old = product.GetValue("OpenValue") as string; var slot = old;
                    if (slot == null || options.GetValue(slot) is string existing && existing.IndexOf(InstallRoot, StringComparison.OrdinalIgnoreCase) < 0)
                    { slot = "OPEN"; var i = 1; while (options.GetValue(slot) != null) slot = "OPEN" + i++; }
                    options.SetValue(slot, "/R \"" + xll + "\"", RegistryValueKind.String); product.SetValue("OpenValue", slot); product.SetValue("InstallPath", InstallRoot); product.SetValue("Version", version);
                }
                var command = "\"" + Path.Combine(InstallRoot, UserInstallation.FileName) + "\" --current-user";
                using (var uninstall = Registry.CurrentUser.CreateSubKey(UserInstallation.Uninstall))
                {
                    uninstall.SetValue("DisplayName", "Formula Explorer");
                    uninstall.SetValue("DisplayVersion", version);
                    uninstall.SetValue("Publisher", "Formula Explorer");
                    uninstall.SetValue("UninstallString", command);
                    uninstall.SetValue("QuietUninstallString", command + " --quiet");
                    uninstall.SetValue("InstallLocation", InstallRoot);
                    uninstall.SetValue("NoModify", 1);
                    uninstall.SetValue("NoRepair", 1);
                }
                if (Directory.Exists(backup)) DeleteOwned(backup);
            }
            catch { registrations.Restore(); if (Directory.Exists(InstallRoot)) DeleteOwned(InstallRoot); if (Directory.Exists(backup)) Directory.Move(backup, InstallRoot); throw; }
            RemoveLegacyData();
            if (!quiet) MessageBox.Show("Надстройка установлена. Откройте Excel: появится вкладка Formula Explorer.", "Formula Explorer");
        }
        finally { if (Directory.Exists(staging)) DeleteOwned(staging); }
    }
    private static void Uninstall(bool quiet)
    {
        var local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        bool removed = UserInstallation.ProcessProfile(Registry.CurrentUser, local, false);
        if (!quiet) MessageBox.Show(removed ? "Надстройка удалена. Настройки сочетаний сохранены." :
            "Установка Formula Explorer в текущем профиле не найдена.", "Formula Explorer");
    }
    private static void DeleteOwned(string path)
    { var root = Path.GetFullPath(Path.GetDirectoryName(InstallRoot)!) + Path.DirectorySeparatorChar; var full = Path.GetFullPath(path); if (!full.StartsWith(root, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException("Путь за пределами папки установки"); Directory.Delete(full, true); }
    private static void RemoveLegacyData()
    {
        // Versions <= 0.4 wrote formula caches and error logs here. Upgrade runs with Excel closed.
        var root = Path.GetFullPath(Path.GetDirectoryName(InstallRoot)!);
        if (!Directory.Exists(root)) return;
        if ((File.GetAttributes(root) & FileAttributes.ReparsePoint) != 0) throw new IOException("Папка FormulaExplorer перенаправлена: очистите старые Cache/Logs вручную.");
        foreach (var name in new[] { "Cache", "Logs" })
        {
            var full = Path.GetFullPath(Path.Combine(root, name));
            if (!string.Equals(Path.GetDirectoryName(full), root, StringComparison.OrdinalIgnoreCase)) throw new IOException("Недопустимый путь очистки");
            if (!Directory.Exists(full)) continue;
            CheckNoLinks(full); Directory.Delete(full, true);
        }
    }
    private static void CheckNoLinks(string directory)
    {
        if ((File.GetAttributes(directory) & FileAttributes.ReparsePoint) != 0) throw new IOException("Ссылка внутри старого кэша: требуется ручная очистка.");
        foreach (var item in Directory.GetFileSystemEntries(directory))
        {
            var attributes = File.GetAttributes(item);
            if ((attributes & FileAttributes.ReparsePoint) != 0) throw new IOException("Ссылка внутри старого кэша: требуется ручная очистка.");
            if ((attributes & FileAttributes.Directory) != 0) CheckNoLinks(item);
        }
    }
    private sealed class RegistrySnapshot
    {
        private readonly Dictionary<string, Dictionary<string, Tuple<object, RegistryValueKind>>?> _keys = new Dictionary<string, Dictionary<string, Tuple<object, RegistryValueKind>>?>();
        public RegistrySnapshot(IEnumerable<string> paths)
        { foreach (var path in paths) using (var key = Registry.CurrentUser.OpenSubKey(path)) { _keys[path] = key == null ? null : key.GetValueNames().ToDictionary(name => name, name => Tuple.Create(key.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames)!, key.GetValueKind(name))); } }
        public void Restore()
        {
            foreach (var entry in _keys)
            {
                if (entry.Value == null) { Registry.CurrentUser.DeleteSubKeyTree(entry.Key, false); continue; }
                using (var key = Registry.CurrentUser.CreateSubKey(entry.Key))
                { foreach (var name in key.GetValueNames()) if (!entry.Value.ContainsKey(name)) key.DeleteValue(name, false); foreach (var value in entry.Value) key.SetValue(value.Key, value.Value.Item1, value.Value.Item2); }
            }
        }
    }
}
