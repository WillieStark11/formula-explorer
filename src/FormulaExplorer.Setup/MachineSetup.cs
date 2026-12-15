using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Security.Principal;
using System.Windows.Forms;

internal static class MachineSetup
{
    private static readonly string X64 = "FormulaExplorer-" + Application.ProductVersion + "-Enterprise.msi";
    private static readonly string X86 = "FormulaExplorer-" + Application.ProductVersion + "-Enterprise-x86.msi";

    private static Stream OpenPackage(string name)
        => Assembly.GetExecutingAssembly().GetManifestResourceStream(name)
           ?? throw new InvalidDataException("Отсутствует компонент установки " + name);

    internal static void Verify()
    {
        var signature = new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };
        foreach (var name in new[] { X64, X86 })
            using (var stream = OpenPackage(name))
            using (var reader = new BinaryReader(stream))
                if (!signature.SequenceEqual(reader.ReadBytes(signature.Length)))
                    throw new InvalidDataException("Повреждён компонент установки " + name);
    }

    internal static int Run(WindowsIdentity identity, bool uninstall, bool quiet)
    {
        if (!identity.IsSystem && !new WindowsPrincipal(identity).IsInRole(WindowsBuiltInRole.Administrator))
            return Program.Report(5, "Для установки или удаления на всём компьютере нужны права администратора.", quiet);
        // A 1.0 installation is eligible for the MSI major upgrade. Only the
        // current ProductCode makes a repeated deployment a no-op.
        if (uninstall ? !MachineInstallation.IsInstalled() : MachineInstallation.IsCurrentInstalled())
            return Program.Report(0, uninstall ? "Общая установка отсутствует." : "Formula Explorer уже установлен для всех пользователей.", quiet);
        if (Process.GetProcessesByName("EXCEL").Length != 0)
            return Program.Report(1618, "Закройте Excel во всех сеансах и повторите операцию.", quiet);
        if (!quiet && MessageBox.Show(uninstall ? "Удалить Formula Explorer со всего компьютера?" :
            "Установить Formula Explorer для всех пользователей компьютера?", "Formula Explorer",
            MessageBoxButtons.YesNo, MessageBoxIcon.Question, MessageBoxDefaultButton.Button2) != DialogResult.Yes) return 1602;

        int result = uninstall ? MachineInstallation.Uninstall() : Install();
        if (result == 0 && (uninstall ? MachineInstallation.IsInstalled() : !MachineInstallation.IsCurrentInstalled()))
            return Program.Report(1603, "Windows Installer не подтвердил изменение состояния установки.", quiet);
        if (result == 0) return Program.Report(0, uninstall ? "Надстройка удалена." : "Надстройка установлена для всех пользователей.", quiet);
        if (result == 3010) return Program.Report(result, "Требуется перезагрузка Windows.", quiet);
        return Program.Report(result, "Код Windows Installer " + result, quiet);
    }

    private static int Install()
    {
        Verify();
        // Never run an elevated installer out of a user's writable profile.
        var programFiles = Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles);
        if (string.IsNullOrEmpty(programFiles)) throw new DirectoryNotFoundException("Program Files");
        var staging = Path.Combine(programFiles, "FormulaExplorer-Setup-" + Guid.NewGuid().ToString("N"));
        var name = Environment.Is64BitOperatingSystem ? X64 : X86;
        var msi = Path.Combine(staging, name);
        Directory.CreateDirectory(staging);
        try
        {
            using (var source = OpenPackage(name))
            using (var output = new FileStream(msi, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                source.CopyTo(output);
            var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "msiexec.exe"),
                "/i \"" + msi + "\" ALLUSERS=1 /qn /norestart")
                { UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = staging };
            using (var process = Process.Start(start) ?? throw new IOException("Не удалось запустить Windows Installer."))
            {
                process.WaitForExit();
                return process.ExitCode;
            }
        }
        finally
        {
            File.Delete(msi);
            Directory.Delete(staging, false);
        }
    }
}
