using System;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;

internal static class MachineInstallation
{
    // Product codes follow Windows architecture. The Excel loader selects the XLL independently.
    private static readonly string ProductCode = Environment.Is64BitOperatingSystem
        ? "{3D3805F4-E07C-4EA2-A9C9-32A4C8E45A57}"
        : "{9563FC68-1340-4FA1-9FCE-8EB84A840AFF}";
    private static readonly string ProductCode10 = Environment.Is64BitOperatingSystem
        ? "{4C9EE9BF-674F-455C-BF45-FB8EDB90431C}"
        : "{600B70C2-98A8-4FBB-8A96-118DBF6DF15C}";
    private const int MachineContext = 4;
    private const int UnknownProduct = 1605;

    [DllImport("msi.dll", CharSet = CharSet.Unicode)]
    private static extern int MsiGetProductInfoEx(string product, string? userSid, int context,
        string property, StringBuilder value, ref int length);

    internal static bool IsCurrentInstalled() => IsRegistered(ProductCode);
    internal static bool IsInstalled() => IsCurrentInstalled() || IsRegistered(ProductCode10);

    private static bool IsRegistered(string productCode)
    {
        var state = new StringBuilder(16);
        int length = state.Capacity;
        int result = MsiGetProductInfoEx(productCode, null, MachineContext, "State", state, ref length);
        if (result == UnknownProduct) return false;
        if (result != 0) throw new Win32Exception(result);
        return state.ToString() == "5"; // INSTALLSTATE_DEFAULT
    }

    internal static int Uninstall()
    {
        var product = IsCurrentInstalled() ? ProductCode : IsRegistered(ProductCode10) ? ProductCode10 : null;
        if (product == null) return 0;
        var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "msiexec.exe"),
            "/x " + product + " /qn /norestart") { UseShellExecute = false, CreateNoWindow = true };
        using (var process = Process.Start(start) ?? throw new IOException("Не удалось запустить Windows Installer."))
        {
            process.WaitForExit();
            // A concurrent SCCM deployment may have completed removal after detection.
            if (process.ExitCode == UnknownProduct && !IsInstalled()) return 0;
            if (process.ExitCode == 0 && IsInstalled()) return 1603;
            return process.ExitCode;
        }
    }
}
