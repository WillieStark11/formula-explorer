using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Security.Principal;
using System.Text.RegularExpressions;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;

internal static class Program
{
    private const string ProfileList = @"SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList";
    private const string Usage = "FormulaExplorer.Uninstall.exe [--machine | --current-user | --all-users | --user-sid SID] [--check] [--quiet]";
    private static readonly Regex UserSid = new Regex(@"^S-1-(5-21|12-1)(-[0-9]+){4}$", RegexOptions.CultureInvariant);

    [STAThread]
    private static int Main(string[] args)
    {
        bool quiet = args.Contains("--quiet") || !Environment.UserInteractive;
        try
        {
            bool check = args.Contains("--check");
            var scope = args.Where(a => a != "--quiet" && a != "--check").ToArray();
            bool current = scope.Length == 0 || scope.SequenceEqual(new[] { "--current-user" });
            bool all = scope.SequenceEqual(new[] { "--all-users" });
            bool enterprise = scope.SequenceEqual(new[] { "--machine" });
            bool specific = scope.Length == 2 && scope[0] == "--user-sid" && UserSid.IsMatch(scope[1]);
            if (!current && !all && !specific && !enterprise) return Report(87, Usage, quiet);
            if (!check && !Environment.UserInteractive && !args.Contains("--quiet")) return 87;
            if (enterprise)
            {
                if (!MachineInstallation.IsInstalled()) return Report(0, "Корпоративная версия Formula Explorer отсутствует.", quiet);
                if (check) return Report(1, "Корпоративная версия Formula Explorer установлена.", quiet);
            }
            using (var identity = WindowsIdentity.GetCurrent())
            {
                if (current && (identity.IsSystem || identity.User == null || !UserSid.IsMatch(identity.User.Value)))
                    return Report(87, "Для служебной учётной записи требуется явный выбор профилей.", quiet);
                if (!current && !identity.IsSystem && !new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator))
                    return Report(5, "Для этой операции нужны права администратора.", quiet);
            }
            string target = enterprise ? "корпоративную версию Formula Explorer с этого компьютера" :
                current ? "Formula Explorer для текущего пользователя" :
                all ? "пользовательские установки Formula Explorer из всех профилей" : "Formula Explorer из профиля " + scope[1];
            if (!check && !quiet && MessageBox.Show("Удалить " + target +
                "?\nЛичные настройки сохранятся.", "Formula Explorer", MessageBoxButtons.YesNo,
                MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return 1602;

            using (var mutex = new Mutex(false, @"Global\FormulaExplorer.Uninstall.1"))
            {
                try { if (!mutex.WaitOne(0)) return 1618; }
                catch (AbandonedMutexException) { }
                try
                {
                    if (!check && Process.GetProcessesByName("EXCEL").Length > 0)
                        return Report(1618, "Закройте Excel и повторите удаление.", quiet);
                    if (enterprise)
                    {
                        int result = MachineInstallation.Uninstall();
                        if (result == 0) return Report(0, "Корпоративная версия Formula Explorer удалена.", quiet);
                        if (result == 3010) return Report(result, "Удаление завершено. Требуется перезагрузка Windows.", quiet);
                        return Report(result, "Windows Installer вернул код " + result + ".", quiet);
                    }
                    int count = 0;
                    if (current)
                    {
                        var local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                        if (UserInstallation.ProcessProfile(Registry.CurrentUser, local, check)) count++;
                    }
                    else
                    {
                        var errors = new List<string>();
                        using (var machine = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64))
                        using (var list = machine.OpenSubKey(ProfileList) ?? throw new IOException("Список профилей недоступен."))
                        {
                            var ids = all ? list.GetSubKeyNames().Where(s => UserSid.IsMatch(s)).ToArray() : new[] { scope[1] };
                            foreach (var id in ids)
                            {
                                try { if (ProcessUser(list, Registry.Users, id, check)) count++; }
                                catch (Exception ex) { errors.Add(id + ": " + ex.Message); }
                            }
                        }
                        if (errors.Count != 0) return Report(1603, string.Join(Environment.NewLine, errors), quiet);
                    }
                    if (check) return Report(count > 0 ? 1 : 0, "Найдено установок: " + count, quiet);
                    return Report(0, count == 0 ? "Установок Formula Explorer не найдено." : "Удалено установок: " + count, quiet);
                }
                finally { mutex.ReleaseMutex(); }
            }
        }
        catch (UnauthorizedAccessException ex) { return Report(5, ex.Message, quiet); }
        catch (Exception ex) { return Report(1603, ex.Message, quiet); }
    }

    private static int Report(int code, string message, bool quiet)
    {
        if (!quiet) MessageBox.Show(message, "Formula Explorer", MessageBoxButtons.OK,
            code <= 1 ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
        else Console.Error.WriteLine(message);
        return code;
    }

    private static bool ProcessUser(RegistryKey list, RegistryKey users, string id, bool check)
    {
        using (var profile = list.OpenSubKey(id))
        {
            var root = profile?.GetValue("ProfileImagePath") as string;
            if (string.IsNullOrEmpty(root)) throw new IOException("Профиль Windows не найден.");
            var local = Path.Combine(root, "AppData", "Local");
            using (var loaded = users.OpenSubKey(id, !check))
                if (loaded != null) return UserInstallation.ProcessProfile(loaded, local, check);

            var hivePath = Path.Combine(root, "NTUSER.DAT");
            if (!PackageFiles.ExistsWithoutLinks(hivePath))
            {
                if (PackageFiles.ExistsWithoutLinks(Path.Combine(local, "FormulaExplorer", "AddIn")))
                    throw new IOException("Файлы найдены, но реестр профиля недоступен.");
                return false;
            }
            var mount = "FormulaExplorer_" + Guid.NewGuid().ToString("N");
            RunRegistryTool("load HKU\\" + mount + " \"" + hivePath + "\"");
            try
            {
                using (var hive = users.OpenSubKey(mount, !check) ?? throw new IOException("Профиль недоступен."))
                    return UserInstallation.ProcessProfile(hive, local, check);
            }
            finally
            {
                for (int attempt = 0; ; attempt++)
                {
                    try { RunRegistryTool("unload HKU\\" + mount); break; }
                    catch (IOException) when (attempt < 3) { Thread.Sleep(250); }
                }
            }
        }
    }

    private static void RunRegistryTool(string arguments)
    {
        var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "reg.exe"), arguments)
        {
            UseShellExecute = false, CreateNoWindow = true, RedirectStandardError = true
        };
        using (var process = Process.Start(start) ?? throw new IOException("Не удалось запустить reg.exe."))
        {
            string error = process.StandardError.ReadToEnd();
            process.WaitForExit();
            if (process.ExitCode != 0) throw new IOException("Ошибка reg.exe " + arguments + ". " + error);
        }
    }
}
