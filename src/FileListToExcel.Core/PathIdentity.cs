using System.Runtime.InteropServices;
using Microsoft.Win32.SafeHandles;

namespace FileListToExcel.Core;

/// <summary>Path keys reflect the lookup rules of each parent directory. Keep one instance per operation.</summary>
internal sealed class PathIdentity
{
    private readonly Dictionary<string, DirectoryRules> directories = new(StringComparer.Ordinal);
    private enum Lookup { Insensitive, Sensitive, StoredName, Blocked }
    private sealed record DirectoryRules(string Key, Lookup Mode);

    public string Key(string path)
    {
        // Invalid/missing entries must still reach the caller's ordinary per-file error reporting.
        if (string.IsNullOrEmpty(path) || !Path.IsPathFullyQualified(path)) return path ?? string.Empty;
        string full;
        try { full = Path.TrimEndingDirectorySeparator(Path.GetFullPath(path)); }
        catch (Exception ex) when (DuplicatePathPolicy.IsFileError(ex)) { return path; }
        if (!OperatingSystem.IsWindows()) return full;

        string? parent = Path.GetDirectoryName(full);
        if (parent is null) return full.ToUpperInvariant();
        if (directories.TryGetValue(parent, out var known)) return ChildKey(known, full);
        var missing = new Stack<string>();
        string? current = parent;
        while (current is not null && !directories.ContainsKey(current))
        {
            missing.Push(current);
            current = Path.GetDirectoryName(current);
        }
        DirectoryRules? rules = current is null ? null : directories[current];
        while (missing.TryPop(out string? directory))
        {
            string key = rules is null ? directory.ToUpperInvariant() : ChildKey(rules, directory);
            var mode = rules?.Mode == Lookup.Blocked ? Lookup.Blocked : DirectoryLookup(directory);
            directories[directory] = rules = new(key, mode);
        }
        return ChildKey(rules!, full);
    }

    public bool Same(string left, string right) => string.Equals(left, right, StringComparison.Ordinal) ||
        (string.Equals(left, right, StringComparison.OrdinalIgnoreCase) && Key(left) == Key(right));

    private static string ChildKey(DirectoryRules parent, string path)
    {
        string name = Path.GetFileName(path);
        // These are identity keys, never filesystem paths. Tag every component so an insensitive
        // uppercase key cannot become the key of a distinct literal name after a directory changes mode.
        string component = parent.Mode switch
        {
            Lookup.Sensitive => "s:" + name,
            Lookup.Insensitive => "i:" + name.ToUpperInvariant(),
            // Redirectors may not implement FileCaseSensitiveInfo. Use the actual entry spelling
            // when available; otherwise retain the input so distinct entries cannot be merged.
            Lookup.StoredName => "n:" + (FileScanner.StoredName(path) ?? name),
            _ => "b:" + name
        };
        return Path.Join(parent.Key, component);
    }

    private static Lookup DirectoryLookup(string path)
    {
        const uint readAttributes = 0x80, shareAll = 7, openExisting = 3;
        const uint openNoRecall = 0x00100000, openReparsePoint = 0x00200000, backupSemantics = 0x02000000;
        using var handle = CreateFileW(NativePath(path), readAttributes, shareAll, IntPtr.Zero, openExisting,
            openNoRecall | openReparsePoint | backupSemantics, IntPtr.Zero);
        if (handle.IsInvalid || !GetFileInformationByHandleEx(handle, 9 /* FileAttributeTagInfo */, out AttributeTag tag, 8) ||
            (tag.Attributes & (FileAttributes.ReparsePoint | FileAttributes.Offline | LocalFileContentPolicy.RecallOnOpen | LocalFileContentPolicy.RecallOnDataAccess)) != 0)
            return Lookup.Blocked;
        if (!GetFileInformationByHandleEx(handle, 23 /* FileCaseSensitiveInfo */, out uint flags, sizeof(uint))) return Lookup.StoredName;
        return (flags & 1) != 0 ? Lookup.Sensitive : Lookup.Insensitive;
    }

    internal static string NativePath(string path)
    {
        if (path.StartsWith(@"\\?\", StringComparison.Ordinal) || path.StartsWith(@"\\.\", StringComparison.Ordinal)) return path;
        return path.StartsWith(@"\\", StringComparison.Ordinal) ? @"\\?\UNC\" + path[2..] : @"\\?\" + path;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern SafeFileHandle CreateFileW(string path, uint access, uint share, IntPtr security, uint creation, uint flags, IntPtr template);

    [DllImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetFileInformationByHandleEx(SafeFileHandle handle, int infoClass, out uint flags, uint size);

    [StructLayout(LayoutKind.Sequential)]
    private struct AttributeTag
    {
        public FileAttributes Attributes;
        public uint ReparseTag;
    }

    [DllImport("kernel32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool GetFileInformationByHandleEx(SafeFileHandle handle, int infoClass, out AttributeTag tag, uint size);
}
