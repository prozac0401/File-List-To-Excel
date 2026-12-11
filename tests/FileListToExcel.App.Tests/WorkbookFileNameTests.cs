using System.Reflection;
using FileListToExcel.App;
using FileListToExcel.Core;
using Xunit;

namespace FileListToExcel.App.Tests;

public sealed class WorkbookFileNameTests
{
    private static readonly Assembly App = typeof(CommandLine).Assembly;
    private static readonly MethodInfo CreateName = App.GetType("FileListToExcel.App.WorkbookFileName", true)!
        .GetMethod("Create", BindingFlags.Static | BindingFlags.NonPublic)!;

    [Theory]
    [InlineData("--files", @"C:\자료\메모 😀.txt", "FileList_메모 😀.txt_")]
    [InlineData("--folder", @"C:\자료\계약서\", "FileList_계약서_")]
    [InlineData("--recursive", @"D:\", "FileList_D 드라이브_")]
    [InlineData("--folder", @"\\server\공유 자료\", "FileList_공유 자료_")]
    [InlineData("--recursive", @"\\?\C:\", "FileList_C 드라이브_")]
    [InlineData("--matches", @"C:\자료\원본.pdf", "Matches_원본.pdf_")]
    [InlineData("--duplicates", @"C:\자료\보관", "Duplicates_보관_")]
    [InlineData("--duplicate-files", @"C:\자료\파일.txt", "Duplicates_파일.txt_")]
    public void SelectionNamesAndRootsIdentifyTheWorkbook(string command, string path, string expected)
    {
        string name = Name(CommandLine.Parse([command, path]));
        Assert.StartsWith(expected, name);
        Assert.EndsWith(".xlsx", name);
        Assert.Equal(name, Path.GetFileName(name));
    }

    [Fact]
    public void MultiSelectionNamesTheFirstItemAndKeepsTheOthersAsACount()
    {
        var options = CommandLine.Parse(["--files", @"C:\one\첫 파일.txt", @"C:\two\second.txt", @"C:\three\third.txt"]);
        string first = Name(options);
        Assert.StartsWith("FileList_첫 파일.txt 외 2개_", first);
        Assert.DoesNotContain("second", first);
        Assert.NotEqual(first, Name(options));
    }

    [Fact]
    public void LongAndReservedLabelsStayReadableAndValidForExcel()
    {
        string LabelFor(string leaf) => Name(new AppOptions(new([@"C:\자료\" + leaf], ScanMode.SelectedItems), null, false, false, false));
        string longName = LabelFor(new string('한', 46) + "👩‍💻각" + new string('긴', 195));
        Assert.StartsWith("FileList_" + new string('한', 46) + "…_", longName);
        Assert.True(longName.Length < 128);
        string reserved = LabelFor("CON.[초안]<수정>?*");
        Assert.StartsWith("FileList_CON. 초안 수정_", reserved);
        Assert.DoesNotContain(reserved, c => Path.GetInvalidFileNameChars().Contains(c) || c is '[' or ']');
        Assert.StartsWith("FileList_선택 항목_", LabelFor("[]... "));
    }

    [Fact]
    public void ExportUsesItsTempFolderByDefaultAndHonorsExplicitOutput()
    {
        var directory = Directory.CreateTempSubdirectory("FileListToExcel.Names-");
        string? generated = null;
        try
        {
            string source = Path.Combine(directory.FullName, "[최종] 견적.txt");
            File.WriteAllText(source, "fixture");
            var export = App.GetType("FileListToExcel.App.Program", true)!.GetMethod("Export", BindingFlags.NonPublic | BindingFlags.Static)!;
            ExportResult Run(params string[] arguments) =>
                (ExportResult)export.Invoke(null, [CommandLine.Parse(arguments), null, CancellationToken.None])!;

            generated = Run("--files", source, "--no-open").OutputPath;
            Assert.Equal(Path.Combine(Path.GetTempPath(), "FileListToExcel"), Path.GetDirectoryName(generated));
            Assert.StartsWith("FileList_최종 견적.txt_", Path.GetFileName(generated));
            Assert.True(File.Exists(generated));
            string specified = Path.Combine(directory.FullName, "제가 정한 이름.xlsx");
            Assert.Equal(specified, Run("--files", source, "--no-open", "--output", specified).OutputPath);
            Assert.True(File.Exists(specified));
            Assert.Throws<IOException>(() => CommandLine.Parse(["--files", source, "--output", specified]));
        }
        finally
        {
            if (generated is not null) File.Delete(generated);
            directory.Delete(true);
        }
    }

    private static string Name(AppOptions options) => (string)CreateName.Invoke(null, [options])!;
}
