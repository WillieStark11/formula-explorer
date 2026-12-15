using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text.RegularExpressions;
using Microsoft.Win32;

internal static class UserInstallation
{
    internal const string Options = @"Software\Microsoft\Office\16.0\Excel\Options";
    internal const string Product = @"Software\FormulaExplorer";
    internal const string Uninstall = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\FormulaExplorer";
    internal const string FileName = "FormulaExplorer.Uninstall.exe";
    private static readonly StringComparer Paths = StringComparer.OrdinalIgnoreCase;
    private static readonly Regex OpenName = new Regex(@"^OPEN([1-9][0-9]*)?$", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    // Fixed names from the 0.5.7, 0.5.8, 1.0 and 1.1 packages. Never use a profile's
    // manifest, install path or uninstall command to choose files to delete.
    private static readonly string[] InstalledFiles =
    {
        "FormulaExplorer-AddIn.xll", "FormulaExplorer-AddIn64.xll", "FormulaExplorer-AddIn.dna",
        "FormulaExplorer-AddIn64.dna", "FormulaExplorer.dll", "FormulaExplorer.Core.dll",
        "ClosedXML.Parser.dll", "Microsoft.Data.Sqlite.dll", "Microsoft.Office.Interop.Excel.dll",
        "SQLitePCLRaw.batteries_v2.dll", "SQLitePCLRaw.core.dll", "SQLitePCLRaw.provider.dynamic_cdecl.dll",
        "System.Buffers.dll", "System.Memory.dll", "System.Numerics.Vectors.dll", "System.Runtime.CompilerServices.Unsafe.dll",
        @"runtimes\win-x64\native\e_sqlite3.dll", @"runtimes\win-x86\native\e_sqlite3.dll",
        @"docs\ARIXCEL-COMPARISON.md", @"docs\REQUIREMENTS.md", @"docs\SECURITY.md", @"docs\VALIDATION.md",
        @"docs\FormulaExplorer-SCCM.txt",
        @"licenses\ClosedXML.Parser-MIT.txt", @"licenses\DotNet-MIT.txt", @"licenses\Excel-DNA-Zlib.txt",
        @"licenses\Microsoft.Data.Sqlite-MIT.txt", @"licenses\SQLitePCLRaw-Apache-2.0.txt",
        "DEPENDENCIES.json", "LICENSE", "PACKAGE-SHA256.txt", "README.md", "THIRD-PARTY-NOTICES.md",
        "FormulaExplorer.Setup.exe", FileName
    };

    private static bool OurLoader(string value, string folder)
    {
        var path = value.Trim();
        if (path.StartsWith("/R ", StringComparison.OrdinalIgnoreCase)) path = path.Substring(3).Trim();
        path = path.Trim('"');
        return Paths.Equals(path, Path.Combine(folder, "FormulaExplorer-AddIn.xll")) ||
               Paths.Equals(path, Path.Combine(folder, "FormulaExplorer-AddIn64.xll"));
    }

    private static int OpenIndex(string name) => name.Length == 4 ? 0 : int.Parse(name.Substring(4));

    private static bool UpdateLoaders(RegistryKey hive, string folder, bool checkOnly)
    {
        using (var options = hive.OpenSubKey(Options, !checkOnly))
        {
            if (options == null) return false;
            var entries = options.GetValueNames().Where(name => OpenName.IsMatch(name)).OrderBy(OpenIndex)
                .Select(name => new {
                    Name = name, Kind = options.GetValueKind(name),
                    Value = options.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames)
                }).ToList();
            bool found = entries.Any(e => e.Value is string text && OurLoader(text, folder));
            if (!found || checkOnly) return found;

            // Close only gaps created by removing our loaders. Keep pre-existing gaps.
            var changed = new List<int>();
            try
            {
                for (int first = 0; first < entries.Count;)
                {
                    int end = first + 1;
                    while (end < entries.Count && OpenIndex(entries[end].Name) == OpenIndex(entries[end - 1].Name) + 1)
                        end++;
                    int dest = first;
                    for (int i = first; i < end; i++)
                    {
                        var entry = entries[i];
                        if (entry.Value is string text && OurLoader(text, folder)) continue;
                        if (dest != i)
                        {
                            options.SetValue(entries[dest].Name, entry.Value!, entry.Kind);
                            changed.Add(dest);
                        }
                        dest++;
                    }
                    for (int i = dest; i < end; i++)
                    {
                        options.DeleteValue(entries[i].Name);
                        changed.Add(i);
                    }
                    first = end;
                }
            }
            catch
            {
                foreach (int i in changed)
                    options.SetValue(entries[i].Name, entries[i].Value!, entries[i].Kind);
                throw;
            }
            return true;
        }
    }

    internal static bool ProcessProfile(RegistryKey hive, string localAppData, bool checkOnly)
    {
        var folder = Path.Combine(localAppData, "FormulaExplorer", "AddIn");
        bool registered;
        using (var product = hive.OpenSubKey(Product))
        using (var uninstall = hive.OpenSubKey(Uninstall))
        {
            registered = product != null || uninstall != null;
            var installPath = product?.GetValue("InstallPath") as string;
            var uninstallPath = uninstall?.GetValue("InstallLocation") as string;
            if (registered && ((installPath == null && uninstallPath == null) ||
                (installPath != null && !Paths.Equals(installPath, folder)) ||
                (uninstallPath != null && !Paths.Equals(uninstallPath, folder))))
                throw new IOException("Нестандартный путь установки. Выполните проверку в профиле владельца.");
        }

        bool hasLoader = UpdateLoaders(hive, folder, true);
        bool hasFiles = PackageFiles.ExistsWithoutLinks(folder);
        if (!registered && hasFiles && PackageFiles.ExistsWithoutLinks(Path.Combine(folder, "FormulaExplorer.dll")))
            throw new IOException("Найдены файлы без регистрации. Проверьте расположение надстройки: " + folder);
        if (!registered && !hasLoader) return false;
        if (checkOnly) return true;
        if (hasFiles && registered)
        {
            var running = Assembly.GetEntryAssembly()!.Location;
            if (Paths.Equals(running, Path.Combine(folder, FileName)))
            {
                var temp = Path.Combine(Path.GetTempPath(), "FormulaExplorer-" + Guid.NewGuid().ToString("N") + ".tmp");
                if (!Paths.Equals(Path.GetPathRoot(temp), Path.GetPathRoot(folder)))
                    throw new IOException("Запустите отдельный файл удаления вне папки установки.");
                File.Move(running, temp);
            }
            PackageFiles.Remove(folder, InstalledFiles);
        }
        if (hasLoader) UpdateLoaders(hive, folder, false);
        if (registered)
        {
            hive.DeleteSubKey(Uninstall, false);
            hive.DeleteSubKey(Product, false);
        }
        return true;
    }
}
