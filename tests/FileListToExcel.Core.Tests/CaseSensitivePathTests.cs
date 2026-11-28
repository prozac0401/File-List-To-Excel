using System.Diagnostics;
using System.IO.Compression;
using System.Xml.Linq;
using FileListToExcel.Core;
using Microsoft.Data.Sqlite;
using Xunit;

namespace FileListToExcel.Core.Tests;

public sealed class CaseSensitivePathTests : IDisposable
{
    private readonly DirectoryInfo temporary = Directory.CreateTempSubdirectory("FileListToExcel.Case-");
    public void Dispose() => temporary.Delete(true);

    private string SensitiveDirectory()
    {
        string path = temporary.CreateSubdirectory("sensitive").FullName;
        if (OperatingSystem.IsWindows()) EnableCaseSensitivity(path);
        return path;
    }

    private static void EnableCaseSensitivity(string path)
    {
        var start = new ProcessStartInfo("fsutil.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardError = true };
        foreach (string arg in new[] { "file", "setCaseSensitiveInfo", path, "enable" }) start.ArgumentList.Add(arg);
        using var process = Process.Start(start)!;
        process.WaitForExit();
        Assert.True(process.ExitCode == 0, process.StandardError.ReadToEnd());
    }

    private static string Write(string parent, string name, byte contents)
    {
        string path = Path.Combine(parent, name);
        using (var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write)) output.WriteByte(contents);
        File.SetLastWriteTimeUtc(path, new DateTime(2025, 1, 1, 0, 0, 0, DateTimeKind.Utc));
        return path;
    }

    private static FileEntry[] Select(params string[] paths) => new FileScanner()
        .Enumerate(new(paths, ScanMode.SelectedItems)).Select(item => item.Entry!).ToArray();

    private static CollectRow ToRow(FileEntry entry)
    {
        string id = Guid.NewGuid().ToString("D");
        return new(id, entry.AbsolutePath, FileCollectContract.CreateSourceRecord(entry, id, out _));
    }

    [Fact]
    public async Task CaseOnlySiblingsSurviveSelectionWarmCacheAndMatchesExport()
    {
        string parent = SensitiveDirectory();
        string upper = Write(parent, "A.txt", 1), lower = Write(parent, "a.txt", 2), copy = Write(parent, "copy.txt", 1);
        var entries = Select(upper, lower, copy, upper);
        Assert.Equal(3, entries.Length);
        if (OperatingSystem.IsWindows())
        {
            var plan = new CopyPlanner().BuildPlan(entries.Select(ToRow).ToArray());
            Assert.Empty(plan.Outcomes);
            Assert.Equal(3, plan.EligibleFiles.Count);
            Assert.Equal("a (2).txt", plan.EligibleFiles[1].DestinationName);
            var result = await new CopyService().CopyAsync(plan, temporary.CreateSubdirectory("delivery").FullName);
            try
            {
                Assert.Equal(3, result.CopiedCount);
                Assert.Equal(new byte[] { 1 }, File.ReadAllBytes(Path.Combine(result.OutputDirectory!, "A.txt")));
                Assert.Equal(new byte[] { 2 }, File.ReadAllBytes(Path.Combine(result.OutputDirectory!, "a (2).txt")));
            }
            finally { if (result.ReportPath is { } report) File.Delete(report); }
        }
        string database = Path.Combine(temporary.FullName, "cache.sqlite");
        using (var cache = new SqliteHashCache(database))
        {
            var cold = await new DuplicateScanService(cache).ScanAsync(new([parent], DuplicateMode.Folders));
            Assert.Equal(3, cold.Stats.ScannedFiles);
            Assert.Equal(2, Assert.Single(cold.Groups).Files.Count);
        }
        using var reopened = new SqliteHashCache(database);
        var service = new DuplicateScanService(reopened);
        var warm = await service.ScanAsync(new([parent], DuplicateMode.Folders));
        Assert.Equal(3, warm.Stats.CacheHitCount);
        Assert.Equal(0, warm.Stats.BytesRead);
        var group = Assert.Single(warm.Groups);
        Assert.Equal(2, group.Files.Count);
        Assert.DoesNotContain(group.Files, file => file.Entry.AbsolutePath == lower);

        File.WriteAllBytes(lower, [1]);
        File.SetLastWriteTimeUtc(lower, File.GetLastWriteTimeUtc(upper).AddMinutes(1));
        var matches = await service.ScanAsync(new([lower], DuplicateMode.Matches));
        Assert.Equal(lower, matches.ReferenceFile!.Entry.AbsolutePath);
        string workbook = Path.Combine(temporary.FullName, "matches.xlsx");
        Assert.Equal(2, new WorkbookWriter().WriteDuplicates(workbook, matches, matches: true).EntryCount);
        using var zip = ZipFile.OpenRead(workbook);
        using var sheet = zip.GetEntry("xl/worksheets/sheet1.xml")!.Open();
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        Assert.Contains(XDocument.Load(sheet).Descendants(main + "t"), cell => cell.Value == upper);
    }

    [Fact]
    public async Task NestedRootsDifferingByCaseRemainDistinct()
    {
        string parent = SensitiveDirectory();
        string first = Directory.CreateDirectory(Path.Combine(parent, "Dir")).FullName;
        string second = Directory.CreateDirectory(Path.Combine(parent, "dir")).FullName;
        Write(first, "same.txt", 1); Write(second, "same.txt", 1);
        var result = await new DuplicateScanService().ScanAsync(new([first, second, parent], DuplicateMode.Folders));
        Assert.Equal(2, result.Stats.ScannedFiles);
        Assert.Equal(2, Assert.Single(result.Groups).Files.Count);
    }

    [Fact]
    public void OrdinaryWindowsAliasesStillSelectAndPlanOnce()
    {
        if (!OperatingSystem.IsWindows()) return;
        string path = Write(temporary.FullName, "ordinary.txt", 1);
        string alias = Path.Combine(temporary.FullName, "ORDINARY.TXT");
        Assert.Single(Select(path, alias));
        var plan = new CopyPlanner().BuildPlan([ToRow(Select(path)[0]), ToRow(Select(alias)[0])]);
        Assert.Single(plan.EligibleFiles);
        Assert.Equal(CopyStatus.Duplicate, Assert.Single(plan.Outcomes).Status);
    }

    [Fact]
    public async Task SwitchingDirectoryModeInvalidatesOldHashEvenWithTheSameOpenCache()
    {
        if (!OperatingSystem.IsWindows()) return;
        string parent = temporary.CreateSubdirectory("changing").FullName;
        string old = Write(parent, "a.txt", 1);
        string reference = Write(temporary.FullName, "reference.txt", 1);
        using var cache = new SqliteHashCache(Path.Combine(temporary.FullName, "cache.sqlite"));
        var service = new DuplicateScanService(cache);
        var first = await service.ScanAsync(new([old, reference], DuplicateMode.SelectedFiles));
        Assert.Single(first.Groups);
        File.Delete(old);
        EnableCaseSensitivity(parent);
        string replacement = Write(parent, "A.TXT", 2);
        var key = new HashCacheKey(replacement, 1, File.GetLastWriteTimeUtc(replacement).Ticks, FileContentHasher.Algorithm);
        Assert.False(cache.TryGet(key, out _));
        var second = await service.ScanAsync(new([replacement, reference], DuplicateMode.SelectedFiles));
        Assert.Empty(second.Groups);
        Assert.Equal(1, second.Stats.CacheHitCount);
        Assert.Equal(1, second.Stats.BytesRead);
    }

    [Fact]
    public void LegacyUppercaseRowsAreDiscardedWhenCacheIsReopened()
    {
        string database = Path.Combine(temporary.FullName, "cache.sqlite");
        var key = new HashCacheKey(Path.Combine(temporary.FullName, "A.txt"), 1, 1234, FileContentHasher.Algorithm);
        using (var cache = new SqliteHashCache(database)) Assert.True(cache.IsAvailable, cache.LastError);
        using (var connection = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = database, Pooling = false }.ToString()))
        {
            connection.Open();
            using var sql = connection.CreateCommand();
            sql.CommandText = "PRAGMA user_version=1; INSERT INTO hashes VALUES($path,$algorithm,1,1234,$hash,$hash,5678)";
            sql.Parameters.AddWithValue("$path", key.AbsolutePath.ToUpperInvariant());
            sql.Parameters.AddWithValue("$algorithm", key.Algorithm);
            sql.Parameters.AddWithValue("$hash", new string('A', 64));
            sql.ExecuteNonQuery();
        }
        using var upgraded = new SqliteHashCache(database);
        Assert.True(upgraded.IsAvailable, upgraded.LastError);
        Assert.False(upgraded.TryGet(key, out _));
        using var check = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = database, Pooling = false }.ToString());
        check.Open();
        using var verify = check.CreateCommand();
        verify.CommandText = "SELECT count(*) FROM hashes";
        Assert.Equal(0L, verify.ExecuteScalar());
    }
}
