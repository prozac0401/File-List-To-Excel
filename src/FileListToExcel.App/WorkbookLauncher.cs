using Microsoft.Win32;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;

namespace FileListToExcel.App;

internal static class WorkbookLauncher
{
    internal static void Open(string path)
    {
        foreach (var hive in new[] { RegistryHive.CurrentUser, RegistryHive.LocalMachine })
        foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
        {
            try
            {
                using var registry = RegistryKey.OpenBaseKey(hive, view);
                using var key = registry.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\App Paths\excel.exe");
                var executable = (key?.GetValue(null) as string)?.Trim('"');
                if (string.IsNullOrEmpty(executable) || !Path.IsPathFullyQualified(executable) || !File.Exists(executable)) continue;
                var start = new ProcessStartInfo(executable) { UseShellExecute = false };
                start.ArgumentList.Add(path);
                using var process = Process.Start(start);
                if (process != null) return;
            }
            catch (Exception ex) when (ex is Win32Exception or IOException or UnauthorizedAccessException or System.Security.SecurityException) { }
        }
        try
        {
            using var process = Process.Start(new ProcessStartInfo(path) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is Win32Exception or IOException or UnauthorizedAccessException or System.Security.SecurityException)
        {
            using var recovery = new WorkbookRecoveryDialog(path, Clipboard.SetText, RevealInExplorerAsync);
            recovery.ShowDialog();
        }
    }

    private static Task<bool> RevealInExplorerAsync(string path) => Task.Run(() =>
    {
        if (!File.Exists(path) || CoInitializeEx(0, 0) < 0) return false;
        try
        {
            if (SHParseDisplayName(path, 0, out var item, 0, 0) < 0) return false;
            // With a count of zero, the absolute item PIDL selects the file in its parent folder.
            try { return SHOpenFolderAndSelectItems(item, 0, 0, 0) >= 0; }
            finally { Marshal.FreeCoTaskMem(item); }
        }
        finally { CoUninitialize(); }
    });

    [DllImport("ole32.dll")]
    private static extern int CoInitializeEx(nint reserved, uint flags);

    [DllImport("ole32.dll")]
    private static extern void CoUninitialize();

    [DllImport("shell32.dll", CharSet = CharSet.Unicode, ExactSpelling = true)]
    private static extern int SHParseDisplayName(string path, nint bindContext, out nint item, uint attributes, nint resultAttributes);

    [DllImport("shell32.dll", ExactSpelling = true)]
    private static extern int SHOpenFolderAndSelectItems(nint item, uint count, nint selection, uint flags);
}
