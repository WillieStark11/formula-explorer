using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

internal static class PackageFiles
{
    private const uint ReadAttributes = 0x80, ListDirectory = 1, Delete = 0x10000;
    private const uint OpenReparsePoint = 0x00200000, BackupSemantics = 0x02000000;
    private const int FileDispositionInfo = 4;
    private const int FileNotFound = 2, PathNotFound = 3, DirectoryNotEmpty = 145;

    [StructLayout(LayoutKind.Sequential)]
    private struct FileInformation
    {
        internal FileAttributes Attributes;
        internal System.Runtime.InteropServices.ComTypes.FILETIME Creation, Access, Write;
        internal uint Volume, SizeHigh, SizeLow, Links, IndexHigh, IndexLow;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFile(string path, uint access, FileShare share,
        IntPtr security, FileMode mode, uint flags, IntPtr template);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetFileInformationByHandle(SafeFileHandle file, out FileInformation information);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool SetFileInformationByHandle(SafeFileHandle file, int infoClass, ref byte disposition, uint size);

    private static void ValidatePath(string path)
    {
        if (path.Length < 4 || path[1] != ':' || path[2] != '\\' ||
            !string.Equals(Path.GetFullPath(path), path, StringComparison.OrdinalIgnoreCase) ||
            new DriveInfo(path.Substring(0, 3)).DriveType != DriveType.Fixed ||
            path.Substring(3).Split('\\').Any(part => part.Length == 0 || part.EndsWith(".") ||
                part.EndsWith(" ") || part.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0))
            throw new IOException("Ожидается абсолютный локальный путь профиля: " + path);
    }

    private static SafeFileHandle? Open(string path, bool? directory, bool remove)
    {
        // A directory handle with list access and no write/delete sharing pins
        // the checked component while its children are opened.
        uint access = ReadAttributes;
        if (directory == true) access |= ListDirectory;
        if (remove) access |= Delete;
        var handle = CreateFile(path, access, FileShare.Read, IntPtr.Zero, FileMode.Open,
            OpenReparsePoint | BackupSemantics, IntPtr.Zero);
        if (handle.IsInvalid)
        {
            int error = Marshal.GetLastWin32Error();
            handle.Dispose();
            if (error == FileNotFound || error == PathNotFound) return null;
            throw new Win32Exception(error, path + ": " + new Win32Exception(error).Message);
        }
        try
        {
            if (!GetFileInformationByHandle(handle, out var info)) throw new Win32Exception(Marshal.GetLastWin32Error());
            bool isDirectory = (info.Attributes & FileAttributes.Directory) != 0;
            if ((info.Attributes & FileAttributes.ReparsePoint) != 0 || (!isDirectory && info.Links != 1))
                throw new IOException("Обнаружена ссылка или перенаправление: " + path);
            if (directory.HasValue && directory.Value != isDirectory)
                throw new IOException("Неожиданный тип объекта: " + path);
            if (remove && !isDirectory && (info.Attributes & FileAttributes.ReadOnly) != 0)
                throw new IOException("Файл доступен только для чтения: " + path);
            return handle;
        }
        catch { handle.Dispose(); throw; }
    }

    internal static bool ExistsWithoutLinks(string path)
    {
        ValidatePath(path);
        return Visit(path, null, null);
    }

    // Hold each parent until the operation on the leaf has completed.
    private static bool Visit(string path, bool? directory, Action? action)
    {
        var parent = Path.GetDirectoryName(path)!;
        bool found = false;
        void OpenChild()
        {
            using (var handle = Open(path, directory, false))
            {
                if (handle == null) return;
                found = true;
                action?.Invoke();
            }
        }
        if (parent.Length == 3) OpenChild();
        else Visit(parent, true, OpenChild);
        return found;
    }

    internal static void Remove(string folder, IEnumerable<string> relativeNames)
    {
        ValidatePath(folder);
        if (!folder.EndsWith(@"\FormulaExplorer\AddIn", StringComparison.OrdinalIgnoreCase))
            throw new IOException("Неожиданный каталог надстройки: " + folder);
        var paths = new Dictionary<string, bool>(StringComparer.OrdinalIgnoreCase) { [folder] = true };
        foreach (var name in relativeNames)
        {
            if (Path.IsPathRooted(name)) throw new IOException("Ожидается относительный путь файла.");
            var file = Path.Combine(folder, name);
            ValidatePath(file);
            paths.Add(file, false);
            for (var dir = Path.GetDirectoryName(file)!; !paths.ContainsKey(dir); dir = Path.GetDirectoryName(dir)!)
                paths.Add(dir, true);
        }

        Visit(Path.GetDirectoryName(folder)!, true, () =>
        {
            var opened = new Stack<(string Path, bool Directory, SafeFileHandle Handle)>();
            var available = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            try
            {
                // Parents precede children. Never descend into a missing directory,
                // even if another process creates it during the preflight.
                foreach (var entry in paths.OrderBy(pair => pair.Key.Length))
                {
                    if (entry.Key != folder && !available.Contains(Path.GetDirectoryName(entry.Key)!)) continue;
                    var handle = Open(entry.Key, entry.Value, true);
                    if (handle == null) continue;
                    opened.Push((entry.Key, entry.Value, handle));
                    if (entry.Value) available.Add(entry.Key);
                }
                while (opened.Count != 0)
                {
                    var item = opened.Pop();
                    using (item.Handle)
                    {
                        byte disposition = 1;
                        if (SetFileInformationByHandle(item.Handle, FileDispositionInfo, ref disposition, 1)) continue;
                        int error = Marshal.GetLastWin32Error();
                        if (item.Directory && error == DirectoryNotEmpty) continue;
                        throw new Win32Exception(error, item.Path + ": " + new Win32Exception(error).Message);
                    }
                }
            }
            finally { foreach (var item in opened) item.Handle.Dispose(); }
        });
    }
}
