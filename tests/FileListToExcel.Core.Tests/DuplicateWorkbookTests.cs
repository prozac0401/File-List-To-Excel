using System.Collections;
using System.Globalization;
using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using FileListToExcel.Core;
using Xunit;

namespace FileListToExcel.Core.Tests;

public sealed class DuplicateWorkbookTests : IDisposable
{
    private readonly string directory = Path.Combine(Path.GetTempPath(), "FileListToExcel.DuplicateWorkbookTests", Guid.NewGuid().ToString("N"));
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace PackageRel = "http://schemas.openxmlformats.org/package/2006/relationships";
    private static readonly string Hash = new('A', 64);
    public DuplicateWorkbookTests() => Directory.CreateDirectory(directory);
    public void Dispose() { try { Directory.Delete(directory, true); } catch (IOException) { } }
    private DuplicateFile File(string name, long size = 4096) => new(new FileEntry(name, Path.GetExtension(name).TrimStart('.'), false,
        size, new DateTime(2025, 1, 2, 3, 4, 5), new DateTime(2025, 2, 3, 4, 5, 6), "root",
        Path.Combine(directory, name), name, 1, FileAttributes.Normal, directory), Hash, Hash);
    private static DuplicateResult Result(IReadOnlyList<DuplicateGroup> groups, DuplicateFile? reference = null,
        IReadOnlyList<ScanError>? errors = null, IReadOnlyList<ScanError>? skipped = null) => new(groups, reference,
            new(groups.Sum(group => group.Files.Count), groups.Sum(group => group.Files.Count), groups.Sum(group => group.Files.Count), 0, 0, 0, 0, TimeSpan.FromMilliseconds(12)),
            errors ?? [], skipped ?? []);
    private static XDocument Read(ZipArchive zip, string name) { using var stream = zip.GetEntry(name)!.Open(); return XDocument.Load(stream); }
    private static XElement Cell(XDocument sheet, string address) => sheet.Descendants(Main + "c").Single(cell => (string?)cell.Attribute("r") == address);
    private static string[] Sheets(ZipArchive zip) => Read(zip, "xl/workbook.xml").Descendants(Main + "sheet").Select(sheet => (string)sheet.Attribute("name")!).ToArray();
    private static string[] ValuesFor(XDocument summary, string label) => summary.Descendants(Main + "row")
        .Select(row => row.Elements(Main + "c").ToArray())
        .Where(cells => cells.Length == 2 && cells[0].Value == label)
        .Select(cells => cells[1].Value).ToArray();
    private static void SchemaValid(string path)
    {
        using var document = SpreadsheetDocument.Open(path, false);
        var errors = new OpenXmlValidator().Validate(document).Select(error => $"{error.Path?.XPath}: {error.Description}").ToArray();
        Assert.True(errors.Length == 0, string.Join(Environment.NewLine, errors));
    }

    [Fact]
    public async Task RealDuplicateResultKeepsTypedCellsSortedGroupsAndSafeUnicodeLinks()
    {
        string special = "한글 # 100% 😀.txt";
        string[] names = ["small1", "small2", special, "largeCopy"];
        foreach (string name in names) System.IO.File.WriteAllBytes(Path.Combine(directory, name), name.StartsWith("small", StringComparison.Ordinal) ? [1] : [1, 2, 3, 4]);
        var result = await new DuplicateScanService().ScanAsync(new([directory], DuplicateMode.Folders));
        string destination = Path.Combine(directory, "duplicates.xlsx");
        var exported = new WorkbookWriter().WriteDuplicates(destination, result);
        Assert.Equal(4, exported.EntryCount); Assert.Equal(1, exported.FileSheetCount);
        SchemaValid(destination);
        using var zip = ZipFile.OpenRead(destination);
        Assert.Equal(new[] { "Duplicates", "Summary", "Errors", "Skipped" }, Sheets(zip));
        var sheet = Read(zip, "xl/worksheets/sheet1.xml");
        Assert.Equal(5, sheet.Descendants(Main + "row").Count());
        Assert.Equal("1", Cell(sheet, "A2").Value); Assert.Equal("2", Cell(sheet, "B2").Value);
        Assert.Equal("4", Cell(sheet, "C2").Value); Assert.Equal("4", Cell(sheet, "F2").Value);
        Assert.Null(Cell(sheet, "C2").Attribute("t")); Assert.Null(Cell(sheet, "F2").Attribute("t"));
        Assert.Equal("2", (string?)Cell(sheet, "H2").Attribute("s"));
        Assert.True(double.Parse(Cell(sheet, "H2").Value, CultureInfo.InvariantCulture) > 40000);
        Assert.Equal(64, Cell(sheet, "K2").Value.Length);
        Assert.Equal("frozen", (string?)sheet.Descendants(Main + "pane").Single().Attribute("state"));
        Assert.Equal("A2", (string?)sheet.Descendants(Main + "pane").Single().Attribute("topLeftCell"));
        Assert.Equal(4, sheet.Descendants(Main + "hyperlink").Count());
        Assert.All(sheet.Descendants(Main + "hyperlink"), link => Assert.StartsWith("D", (string)link.Attribute("ref")!));
        var table = Read(zip, "xl/tables/table1.xml");
        Assert.Equal("A1:M5", (string?)table.Root?.Attribute("ref")); Assert.Single(table.Descendants(Main + "autoFilter"));
        Assert.Equal(13, table.Descendants(Main + "tableColumn").Count());
        var rels = Read(zip, "xl/worksheets/_rels/sheet1.xml.rels");
        var target = rels.Descendants(PackageRel + "Relationship").Select(rel => (string?)rel.Attribute("Target")).Single(value => value?.Contains("😀", StringComparison.Ordinal) == true)!;
        Assert.Contains("%23", target); Assert.Contains("%25", target); Assert.Contains("%20", target);
        Assert.Equal(Path.Combine(directory, special), new Uri(target).LocalPath);
        Assert.Empty(sheet.Descendants(Main + "f"));
        var summary = Read(zip, "xl/worksheets/sheet2.xml");
        Assert.Contains(summary.Descendants(Main + "c"), cell => cell.Attribute("t") is null && cell.Element(Main + "v")?.Value == "5");
    }

    [Fact]
    public void MatchesShowsReferenceMetadataAndExcludesReferenceFromRows()
    {
        DuplicateFile reference = File("기준 파일.txt"), match = File("same bytes other name.txt");
        string destination = Path.Combine(directory, "matches.xlsx");
        var exported = new WorkbookWriter().WriteDuplicates(destination, Result([new(1, [reference, match])], reference), matches: true);
        Assert.Equal(1, exported.EntryCount); SchemaValid(destination);
        using var zip = ZipFile.OpenRead(destination);
        Assert.Equal(new[] { "Matches", "Summary", "Errors", "Skipped" }, Sheets(zip));
        var sheet = Read(zip, "xl/worksheets/sheet1.xml");
        var metadata = sheet.Descendants(Main + "row").Where(row => (int)row.Attribute("r")! <= 3).Select(row => row.Value).ToArray();
        Assert.Contains(metadata, value => value.Contains(reference.Entry.AbsolutePath, StringComparison.Ordinal));
        Assert.Contains(metadata, value => value.Contains(Hash, StringComparison.Ordinal));
        Assert.Contains(metadata, value => value.Contains("4 KB", StringComparison.Ordinal));
        Assert.Equal(match.Entry.Name, Cell(sheet, "A6").Value);
        Assert.Equal("4096", Cell(sheet, "C6").Value); Assert.Null(Cell(sheet, "C6").Attribute("t"));
        Assert.Equal("2", (string?)Cell(sheet, "E6").Attribute("s")); Assert.Equal(Hash, Cell(sheet, "H6").Value);
        Assert.Equal(match.Entry.AbsolutePath, Cell(sheet, "G6").Value);
        Assert.DoesNotContain(sheet.Descendants(Main + "row").Where(row => (int)row.Attribute("r")! > 5), row => row.Value.Contains(reference.Entry.AbsolutePath, StringComparison.Ordinal));
        Assert.Equal("A6", (string?)sheet.Descendants(Main + "pane").Single().Attribute("topLeftCell"));
        Assert.Equal("5", (string?)sheet.Descendants(Main + "pane").Single().Attribute("ySplit"));
        Assert.Equal("A6", (string?)sheet.Descendants(Main + "hyperlink").Single().Attribute("ref"));
        Assert.Equal("A5:J6", (string?)Read(zip, "xl/tables/table1.xml").Root?.Attribute("ref"));
    }

    [Fact]
    public async Task SavedFolderScopeIncludesNormalizedUniqueEmptyAndMissingRoots()
    {
        string duplicates = Directory.CreateDirectory(Path.Combine(directory, "duplicates")).FullName;
        string unique = Directory.CreateDirectory(Path.Combine(directory, "unique")).FullName;
        string empty = Directory.CreateDirectory(Path.Combine(directory, "empty")).FullName;
        string missing = Path.Combine(directory, "missing");
        System.IO.File.WriteAllText(Path.Combine(duplicates, "one"), "same");
        System.IO.File.WriteAllText(Path.Combine(duplicates, "two"), "same");
        System.IO.File.WriteAllText(Path.Combine(unique, "three"), "different");
        string[] requested = [Path.Combine(duplicates, "."), unique + Path.DirectorySeparatorChar, empty, missing];
        var result = await new DuplicateScanService().ScanAsync(new(requested, DuplicateMode.Folders));
        Assert.Single(result.Groups);
        Assert.Contains(result.Errors, error => error.Path == missing);
        requested[0] = "selection changed after scan";

        string output = Path.Combine(directory, "folder-scope.xlsx");
        new WorkbookWriter().WriteDuplicates(output, result);
        SchemaValid(output);
        using var zip = ZipFile.OpenRead(output);
        var summary = Read(zip, "xl/worksheets/sheet2.xml");
        Assert.Equal("전체 SHA-256 계산 횟수", Cell(summary, "A13").Value);
        Assert.Equal(result.Stats.FullHashCount.ToString(CultureInfo.InvariantCulture), Cell(summary, "B13").Value);
        Assert.Equal("캐시 재사용 파일수", Cell(summary, "A14").Value);
        Assert.Equal(result.Stats.CacheHitCount.ToString(CultureInfo.InvariantCulture), Cell(summary, "B14").Value);
        Assert.Equal("폴더 중복 파일 찾기", Assert.Single(ValuesFor(summary, "요청한 검사 방식")));
        Assert.Equal("예", Assert.Single(ValuesFor(summary, "하위 폴더 포함")));
        Assert.Equal("4", Assert.Single(ValuesFor(summary, "요청한 폴더 수")));
        Assert.Equal(new[] { duplicates, unique, empty, missing }, ValuesFor(summary, "요청한 검사 폴더"));
    }

    [Fact]
    public async Task SelectedFileScopeRecordsRequestedCountWithoutListingIndividualPaths()
    {
        string first = Path.Combine(directory, "first"), second = Path.Combine(directory, "second"), missing = Path.Combine(directory, "missing");
        System.IO.File.WriteAllText(first, "one"); System.IO.File.WriteAllText(second, "two");
        var result = await new DuplicateScanService().ScanAsync(new([first, second, missing], DuplicateMode.SelectedFiles));
        string output = Path.Combine(directory, "file-scope.xlsx");
        new WorkbookWriter().WriteDuplicates(output, result);
        using var zip = ZipFile.OpenRead(output);
        var summary = Read(zip, "xl/worksheets/sheet2.xml");
        Assert.Equal("선택 파일 중 중복 찾기", Assert.Single(ValuesFor(summary, "요청한 검사 방식")));
        Assert.Equal("아니요", Assert.Single(ValuesFor(summary, "하위 폴더 포함")));
        Assert.Equal("3", Assert.Single(ValuesFor(summary, "요청한 파일 수")));
        Assert.Empty(ValuesFor(summary, "요청한 검사 폴더"));
        Assert.DoesNotContain(directory, summary.Root!.Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task MatchScopeKeepsTheRequestedReferenceAndSearchParent(bool exists)
    {
        string reference = Path.Combine(directory, "reference");
        if (exists) System.IO.File.WriteAllText(reference, "unique");
        var result = await new DuplicateScanService().ScanAsync(new([Path.Combine(directory, ".", "reference")], DuplicateMode.Matches));
        Assert.Equal(exists, result.ReferenceFile is not null);
        string output = Path.Combine(directory, "match-scope.xlsx");
        new WorkbookWriter().WriteDuplicates(output, result, matches: true);
        using var zip = ZipFile.OpenRead(output);
        var summary = Read(zip, "xl/worksheets/sheet2.xml");
        Assert.Equal("같은 파일 찾기", Assert.Single(ValuesFor(summary, "요청한 검사 방식")));
        Assert.Equal("예", Assert.Single(ValuesFor(summary, "하위 폴더 포함")));
        Assert.Equal(reference, Assert.Single(ValuesFor(summary, "요청한 기준 파일")));
        Assert.Equal(directory, Assert.Single(ValuesFor(summary, "요청한 검사 폴더")));
        Assert.Equal(reference, Cell(Read(zip, "xl/worksheets/sheet1.xml"), "B1").Value);
    }

    [Fact]
    public void LargeRequestedFolderScopeContinuesWithoutDroppingPaths()
    {
        var folders = Enumerable.Range(1, WorkbookWriter.RowsPerSheet).Select(i => Path.Combine(directory, $"root-{i}")).ToArray();
        var result = Result([]) with { Scope = new(DuplicateMode.Folders, folders.Length, folders) };
        string output = Path.Combine(directory, "large-scope.xlsx");
        new WorkbookWriter().WriteDuplicates(output, result);
        using var zip = ZipFile.OpenRead(output);
        Assert.Equal(new[] { "Duplicates", "Summary", "Summary_2", "Errors", "Skipped" }, Sheets(zip));
        Assert.Equal(WorkbookWriter.RowsPerSheet + 1, Count(zip, "xl/worksheets/sheet2.xml", "row"));
        var lastPaths = ValuesFor(Read(zip, "xl/worksheets/sheet3.xml"), "요청한 검사 폴더");
        Assert.Equal(folders[^20..], lastPaths);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EmptyResultsKeepValidFilterableSheetsWithoutInventedMatches(bool matches)
    {
        string destination = Path.Combine(directory, "empty.xlsx");
        var reference = matches ? File("reference") with { FullSha256 = null, QuickHash = null } : null;
        var result = Result([], reference);
        result = result with { Stats = result.Stats with { ScannedFiles = 2 } };
        var exported = new WorkbookWriter().WriteDuplicates(destination, result, matches);
        Assert.Equal(0, exported.EntryCount); SchemaValid(destination);
        using var zip = ZipFile.OpenRead(destination);
        Assert.Equal(4, Sheets(zip).Length); Assert.Contains("Errors", Sheets(zip)); Assert.Contains("Skipped", Sheets(zip));
        var sheet = Read(zip, "xl/worksheets/sheet1.xml"); Assert.Empty(sheet.Descendants(Main + "hyperlink"));
        string tableRange = matches ? "A5:J6" : "A1:M2";
        var table = Read(zip, "xl/tables/table1.xml");
        Assert.Equal(tableRange, (string?)table.Root?.Attribute("ref"));
        Assert.Equal(tableRange, (string?)Assert.Single(table.Descendants(Main + "autoFilter")).Attribute("ref"));
        Assert.Equal(matches ? "기준 파일과 내용이 같은 다른 파일이 없습니다." : "내용이 같은 파일이 없습니다.",
            Cell(sheet, matches ? "A8" : "A4").Value);
        Assert.DoesNotContain(sheet.Descendants(Main + "row"), row => (int?)row.Attribute("r") == (matches ? 6 : 2));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void IncompleteEmptyResultsShowIssueCountsOnTheFirstSheet(bool matches)
    {
        var reference = matches ? File("reference") with { FullSha256 = null } : null;
        var result = Result([], reference, errors: [new("other", "AccessDenied", "권한 없음")],
            skipped: [new("remote-one", "CloudOnly", "온라인 전용"), new("remote-two", "CloudOnly", "온라인 전용")]);
        var destination = Path.Combine(directory, "partial.xlsx");
        var exported = new WorkbookWriter().WriteDuplicates(destination, result, matches);
        Assert.Equal(0, exported.EntryCount);
        using var zip = ZipFile.OpenRead(destination);
        var sheet = Read(zip, "xl/worksheets/sheet1.xml");
        Assert.Contains("확인된 범위", Cell(sheet, matches ? "A8" : "A4").Value);
        Assert.Contains("오류 1건 · Errors", Cell(sheet, matches ? "A9" : "A5").Value);
        Assert.Contains("건너뛴 항목 2건 · Skipped", Cell(sheet, matches ? "A10" : "A6").Value);
        var links = sheet.Descendants(Main + "hyperlink").ToDictionary(
            link => (string)link.Attribute("ref")!, link => (string?)link.Attribute("location"));
        Assert.Equal("'Errors'!A2", links[matches ? "A9" : "A5"]);
        Assert.Equal("'Skipped'!A2", links[matches ? "A10" : "A6"]);
        Assert.Equal(matches ? "A5:J6" : "A1:M2", (string?)Read(zip, "xl/tables/table1.xml").Root?.Attribute("ref"));
    }

    [Theory]
    [InlineData("missing")]
    [InlineData("locked")]
    [InlineData("offline")]
    public void UnavailableReferenceNeverClaimsThereAreNoMatches(string reason)
    {
        var reference = File("reference") with { FullSha256 = null, QuickHash = null };
        var issue = new ScanError(reference.Entry.AbsolutePath, reason, reason);
        var result = Result([], reason == "missing" ? null : reference,
            errors: reason == "offline" ? [] : [issue], skipped: reason == "offline" ? [issue] : []);
        var destination = Path.Combine(directory, "unavailable.xlsx");
        new WorkbookWriter().WriteDuplicates(destination, result, matches: true);
        using var zip = ZipFile.OpenRead(destination);
        var sheet = Read(zip, "xl/worksheets/sheet1.xml");
        Assert.Contains("기준 파일을 검사할 수 없어", Cell(sheet, "A8").Value);
        Assert.Contains(reason == "offline" ? "Skipped" : "Errors", Cell(sheet, "A9").Value);
        var link = Assert.Single(sheet.Descendants(Main + "hyperlink"));
        Assert.Equal("A9", (string?)link.Attribute("ref"));
        Assert.Equal(reason == "offline" ? "'Skipped'!A2" : "'Errors'!A2", (string?)link.Attribute("location"));
    }

    [Fact]
    public void EmptyFolderShowsThereWereNoFilesToInspect()
    {
        var destination = Path.Combine(directory, "empty-folder.xlsx");
        new WorkbookWriter().WriteDuplicates(destination, Result([]));
        using var zip = ZipFile.OpenRead(destination);
        Assert.Equal("검사할 파일이 없습니다.", Cell(Read(zip, "xl/worksheets/sheet1.xml"), "A4").Value);
    }

    [Fact]
    public void ErrorsSkippedAndFormulaLookingNamesRemainLiteralAndSeparate()
    {
        DuplicateFile first = File("=HYPERLINK _x000A_한글.txt"), second = File("+cmd.txt");
        var result = Result([new(1, [first, second])], errors: [new(first.Entry.AbsolutePath, "AccessDenied", "<권한> & 오류")],
            skipped: [new(second.Entry.AbsolutePath, "CloudOnly", "건너뜀: Cloud-only 파일")]);
        string destination = Path.Combine(directory, "issues.xlsx");
        var exported = new WorkbookWriter().WriteDuplicates(destination, result);
        Assert.Equal(1, exported.ErrorCount); SchemaValid(destination);
        using var zip = ZipFile.OpenRead(destination);
        var main = Read(zip, "xl/worksheets/sheet1.xml");
        Assert.Empty(main.Descendants(Main + "f"));
        Assert.Contains(main.Descendants(Main + "c"), cell => cell.Value.Contains("_x005F_x000A_", StringComparison.Ordinal));
        var errors = Read(zip, "xl/worksheets/sheet3.xml"); var skipped = Read(zip, "xl/worksheets/sheet4.xml");
        Assert.Contains("AccessDenied", errors.ToString()); Assert.Contains("CloudOnly", skipped.ToString());
        Assert.DoesNotContain("CloudOnly", errors.ToString()); Assert.Empty(errors.Descendants(Main + "f"));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PositivePartialResultsShowCountsAndLinkToTheMatchingIssueRows(bool matches)
    {
        var reference = File("reference");
        var longPath = File("long") with { Entry = File("long").Entry with { AbsolutePath = Path.Combine(directory, new string('a', 2100)) } };
        var result = Result([new(1, [reference, longPath, File("copy")])], matches ? reference : null,
            errors: [new("unreadable", "AccessDenied", "권한 없음")], skipped: [new("remote", "CloudOnly", "온라인 전용")]);
        string destination = Path.Combine(directory, "mixed-issues.xlsx");
        var exported = new WorkbookWriter().WriteDuplicates(destination, result, matches);
        Assert.Equal(matches ? 2 : 3, exported.EntryCount);
        Assert.Equal(2, exported.ErrorCount);
        SchemaValid(destination);
        using var zip = ZipFile.OpenRead(destination);
        Assert.Equal(new[] { matches ? "Matches" : "Duplicates", "Summary", "Errors", "Skipped" }, Sheets(zip));
        var first = Read(zip, "xl/worksheets/sheet1.xml");
        var links = first.Descendants(Main + "hyperlink").Where(link => link.Attribute("location") is not null)
            .ToDictionary(link => (string)link.Attribute("location")!, link => Cell(first, (string)link.Attribute("ref")!).Value);
        Assert.Equal(3, links.Count);
        Assert.Contains("검사 오류 1건", links["'Errors'!A2"]);
        Assert.Contains("건너뛴 항목 1건", links["'Skipped'!A2"]);
        Assert.Contains("Excel 링크·복사 정보 경고 1건", links["'Errors'!A3"]);
        Assert.Contains(first.Descendants(Main + "c"), cell => cell.Value.Contains("확인된 결과", StringComparison.Ordinal));
        Assert.Equal("AccessDenied", Cell(Read(zip, "xl/worksheets/sheet3.xml"), "B2").Value);
        Assert.Equal("HyperlinkUnavailable", Cell(Read(zip, "xl/worksheets/sheet3.xml"), "B3").Value);
        Assert.Equal("CloudOnly", Cell(Read(zip, "xl/worksheets/sheet4.xml"), "B2").Value);
        var rows = first.Descendants(Main + "row").ToArray();
        var header = rows.Single(row => row.Elements(Main + "c").Any(cell => cell.Value == FileCollectContract.ItemIdColumn));
        int headerRow = (int)header.Attribute("r")!;
        var data = rows.Where(row => (int)row.Attribute("r")! > headerRow).ToArray();
        Assert.Equal(exported.EntryCount, data.LongLength);
        Assert.All(data, row => Assert.Contains(row.Elements(Main + "c"), cell => FileCollectContract.IsValidId(cell.Value)));
        Assert.Equal($"A{headerRow}:{(matches ? "J" : "M")}{headerRow + data.Length}",
            (string?)Read(zip, "xl/tables/table1.xml").Root?.Attribute("ref"));
    }

    [Fact]
    public void UnrepresentableLinkKeepsPathAndAddsAnError()
    {
        var first = File("first") with { Entry = File("first").Entry with { AbsolutePath = Path.Combine(directory, new string('a', 2200), "first") } };
        var second = File("copy");
        string destination = Path.Combine(directory, "longlink.xlsx");
        var exported = new WorkbookWriter().WriteDuplicates(destination, Result([new(1, [first, second])]));
        Assert.Equal(2, exported.EntryCount); Assert.Equal(1, exported.ErrorCount); SchemaValid(destination);
        using var zip = ZipFile.OpenRead(destination);
        var sheet = Read(zip, "xl/worksheets/sheet1.xml");
        Assert.Contains(sheet.Descendants(Main + "c"), cell => cell.Value == first.Entry.AbsolutePath);
        Assert.Single(sheet.Descendants(Main + "hyperlink"), link => link.Attribute("location") is null);
        var warning = Assert.Single(sheet.Descendants(Main + "hyperlink"), link => link.Attribute("location") is not null);
        Assert.Equal("'Errors'!A2", (string?)warning.Attribute("location"));
        Assert.Contains("Excel 링크·복사 정보 경고 1건", Cell(sheet, (string)warning.Attribute("ref")!).Value);
        Assert.DoesNotContain("일부 항목을 검사하지 못했습니다", sheet.ToString());
        Assert.Contains("HyperlinkUnavailable", Read(zip, "xl/worksheets/sheet3.xml").ToString());
    }

    [Fact]
    public void SplitResultsKeepAllRowsAndShowLateExportWarningsOnTheFirstSheet()
    {
        var files = Enumerable.Range(0, WorkbookWriter.RowsPerSheet + 2).Select(index => File($"file{index:D5}.txt", 1)).ToArray();
        files[^1] = files[^1] with { Entry = files[^1].Entry with { AbsolutePath = Path.Combine(directory, new string('a', 2100)) } };
        string destination = Path.Combine(directory, "large.xlsx");
        var exported = new WorkbookWriter().WriteDuplicates(destination, Result([new(1, files)]));
        Assert.Equal(65002, exported.EntryCount); Assert.Equal(2, exported.FileSheetCount); Assert.Equal(1, exported.ErrorCount);
        using var zip = ZipFile.OpenRead(destination);
        Assert.Equal(new[] { "Duplicates", "Duplicates_2", "Summary", "Errors", "Skipped" }, Sheets(zip));
        Assert.Equal(65001, Count(zip, "xl/worksheets/sheet1.xml", "hyperlink")); // 65,000 file links plus the notice
        Assert.Equal(1, Count(zip, "xl/worksheets/sheet2.xml", "hyperlink"));
        Assert.Equal("A3:M65003", (string?)Read(zip, "xl/tables/table1.xml").Root?.Attribute("ref"));
        Assert.Equal("A1:M3", (string?)Read(zip, "xl/tables/table2.xml").Root?.Attribute("ref"));
    }

    [Fact]
    public void CancellationAndExistingDestinationNeverPublishIncompleteOrReplaceUserWork()
    {
        string cancelled = Path.Combine(directory, "cancelled.xlsx");
        using var cancellation = new CancellationTokenSource();
        var files = new CancelingList<DuplicateFile>([File("first"), File("second"), File("third")], cancellation);
        var result = Result([new(1, files)]);
        Assert.ThrowsAny<OperationCanceledException>(() => new WorkbookWriter().WriteDuplicates(cancelled, result, cancellationToken: cancellation.Token));
        Assert.False(System.IO.File.Exists(cancelled)); Assert.Empty(Directory.GetFiles(directory, "*.partial"));
        string existing = Path.Combine(directory, "existing.xlsx"); System.IO.File.WriteAllText(existing, "user workbook preserved");
        Assert.Throws<IOException>(() => new WorkbookWriter().WriteDuplicates(existing, Result([])));
        Assert.Equal("user workbook preserved", System.IO.File.ReadAllText(existing)); Assert.Empty(Directory.GetFiles(directory, "*.partial"));
    }

    private static int Count(ZipArchive zip, string part, string name)
    {
        using var stream = zip.GetEntry(part)!.Open(); using var reader = System.Xml.XmlReader.Create(stream);
        int count = 0; while (reader.Read()) if (reader.NodeType == System.Xml.XmlNodeType.Element && reader.LocalName == name) count++;
        return count;
    }
    private sealed class CancelingList<T>(IReadOnlyList<T> items, CancellationTokenSource cancellation) : IReadOnlyList<T>
    {
        public int Count => items.Count;
        public T this[int index] => items[index];
        public IEnumerator<T> GetEnumerator()
        {
            for (int index = 0; index < items.Count; index++)
            {
                if (index == 1) cancellation.Cancel();
                yield return items[index];
            }
        }
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
