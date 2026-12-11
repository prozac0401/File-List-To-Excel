using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace FileListToExcel.Core;

public sealed partial class WorkbookWriter
{
    private static readonly string[] DuplicateHeaders = ["그룹", "그룹 파일수", "중복 절약 가능 크기", "이름", "종류", "크기", "크기(표시)", "수정일", "상대경로", "전체경로", "SHA-256", FileCollectContract.ItemIdColumn, FileCollectContract.SourceRecordColumn];
    private static readonly string[] MatchHeaders = ["이름", "종류", "크기", "크기(표시)", "수정일", "상대경로", "전체경로", "SHA-256", FileCollectContract.ItemIdColumn, FileCollectContract.SourceRecordColumn];

    public ExportResult WriteDuplicates(string destinationPath, DuplicateResult result, bool matches = false,
        CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(destinationPath);
        ArgumentNullException.ThrowIfNull(result);
        cancellationToken.ThrowIfCancellationRequested();
        string destination = Path.GetFullPath(destinationPath);
        string parent = Path.GetDirectoryName(destination)!;
        Directory.CreateDirectory(parent);
        string staging = Path.Combine(parent, $".{Path.GetFileName(destination)}.{Guid.NewGuid():N}.partial");
        var errors = result.Errors.ToList();
        long rowCount = 0;
        int resultSheets = 1;
        var comparer = OperatingSystem.IsWindows() ? StringComparer.OrdinalIgnoreCase : StringComparer.Ordinal;
        var identity = new PathIdentity();
        try
        {
            using (var output = new FileStream(staging, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            using (var archive = new ZipArchive(output, ZipArchiveMode.Create))
            {
                string resultName = matches ? "Matches" : "Duplicates";
                var firstInfo = new SheetInfo(1, resultName, matches ? MatchHeaders : DuplicateHeaders, matches ? "matches" : "duplicates");
                var sheets = new List<SheetInfo> { firstInfo };
                IReadOnlyList<(string Label, string Value)>? metadata = matches ?
                [
                    ("기준 파일", result.ReferenceFile?.Entry.AbsolutePath ?? result.Scope?.ReferencePath ?? "검사할 수 없음 — Errors/Skipped 확인"),
                    ("크기", result.ReferenceFile?.Entry.SizeBytes is { } size ? FileSizeFormatter.Format(size) : "알 수 없음"),
                    ("SHA-256", result.ReferenceFile?.FullSha256 ?? "미계산 (비교 후보 없음 또는 검사 불가)")
                ] : null;
                SheetBuilder OpenResultSheet(SheetInfo info, IReadOnlyList<(string Text, string? TargetLocation)>? notices = null) =>
                    new(archive, info,
                        matches ? [36, 12, 18, 16, 22, 45, 70, 68, 38, 80] : [10, 14, 24, 36, 12, 18, 16, 22, 45, 70, 68, 38, 80],
                        matches ? 0 : 3, metadata, notices);
                SheetBuilder NextResultSheet()
                {
                    resultSheets++;
                    var info = firstInfo with { Id = sheets.Count + 1, Name = $"{resultName}_{resultSheets}" };
                    sheets.Add(info);
                    return OpenResultSheet(info);
                }
                // Only the first sheet needs final issue counts. Keep references into the scan result
                // and spool its already-encoded row fields so long paths cannot exhaust memory.
                var firstRows = new List<(DuplicateGroup Group, DuplicateFile File)>();
                string spoolPath = Path.Combine(Path.GetTempPath(), $"FileListToExcel-duplicate-rows-{Guid.NewGuid():N}.tmp");
                using var spool = new FileStream(spoolPath, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 65536, FileOptions.DeleteOnClose);
                SheetBuilder? sheet = null;
                try
                {
                    using var buffer = new BinaryWriter(spool, Encoding.UTF8, leaveOpen: true);
                    foreach (var group in result.Groups.OrderByDescending(group => group.RecoverableBytes).ThenBy(group => group.GroupId))
                    foreach (var file in group.Files.OrderBy(file => file.Entry.RelativePath, comparer).ThenBy(file => file.Entry.AbsolutePath, comparer))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (matches && result.ReferenceFile is { } reference && identity.Same(file.Entry.AbsolutePath, reference.Entry.AbsolutePath)) continue;
                        var link = FileLink(file.Entry.AbsolutePath);
                        if (link is null) errors.Add(new(file.Entry.AbsolutePath, "HyperlinkUnavailable", "전체경로는 보존했지만 Excel 하이퍼링크로 표현할 수 없습니다."));
                        string itemId = Guid.NewGuid().ToString("D");
                        string sourceRecord = FileCollectContract.CreateSourceRecord(file.Entry, itemId, out string? unavailableReason);
                        if (unavailableReason is not null) errors.Add(new(file.Entry.AbsolutePath, "FileCollectUnavailable", $"선택 파일 복사 불가: {unavailableReason}. 기존 목록 조회는 사용할 수 있습니다."));
                        if (rowCount < RowsPerSheet)
                        {
                            firstRows.Add((group, file));
                            buffer.Write(link ?? string.Empty);
                            buffer.Write(itemId);
                            buffer.Write(sourceRecord);
                        }
                        else
                        {
                            if (sheet is null || sheet.Rows == RowsPerSheet) { sheet?.Dispose(); sheet = NextResultSheet(); }
                            sheet.WriteDuplicate(group, file, link, matches, itemId, sourceRecord);
                        }
                        rowCount++;
                    }
                }
                finally { sheet?.Dispose(); }

                spool.Position = 0;
                using (var reader = new BinaryReader(spool, Encoding.UTF8, leaveOpen: true))
                using (var first = OpenResultSheet(firstInfo, rowCount == 0 ? null : DuplicateNotices(result, errors.Count - result.Errors.Count)))
                {
                    foreach (var (group, file) in firstRows)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        string link = reader.ReadString();
                        first.WriteDuplicate(group, file, link.Length == 0 ? null : link, matches, reader.ReadString(), reader.ReadString());
                    }
                    if (rowCount == 0) first.WriteEmptyDuplicateNotice(result, matches);
                }

                int summaryPart = 1;
                using var scopeRows = ScopeRows(result.Scope).GetEnumerator();
                bool moreScopeRows = scopeRows.MoveNext();
                do
                {
                    var summaryInfo = new SheetInfo(sheets.Count + 1, summaryPart == 1 ? "Summary" : $"Summary_{summaryPart}", ["항목", "값"]);
                    sheets.Add(summaryInfo);
                    using var summary = new SheetBuilder(archive, summaryInfo, [34, 90]);
                    if (summaryPart == 1)
                    {
                        summary.WriteValues(["검사 파일수", result.Stats.ScannedFiles]);
                        summary.WriteValues(["중복 그룹", result.Groups.Count]);
                        summary.WriteValues([matches ? "발견한 동일 파일" : "중복 그룹 내 파일수", matches ? rowCount : result.DuplicateFileCount]);
                        summary.WriteValues(["예상 중복 용량 (byte)", result.RecoverableBytes]);
                        summary.WriteValues(["예상 중복 용량", FileSizeFormatter.Format(result.RecoverableBytes)]);
                        summary.WriteValues(["용량 설명", "각 그룹에서 한 파일을 남긴다고 가정한 이론적 값입니다. 삭제 권고가 아닙니다."]);
                        summary.WriteValues(["건너뛴 항목", result.Skipped.Count]);
                        summary.WriteValues(["오류", errors.Count]);
                        summary.WriteValues(["크기 후보", result.Stats.SizeCandidates]);
                        summary.WriteValues(["Quick Fingerprint 통과 후보", result.Stats.QuickCandidates]);
                        summary.WriteValues(["Quick Fingerprint 계산 횟수", result.Stats.QuickHashCount]);
                        summary.WriteValues(["전체 SHA-256 계산 횟수", result.Stats.FullHashCount]);
                        summary.WriteValues(["캐시 재사용 파일수", result.Stats.CacheHitCount]);
                        summary.WriteValues(["원본 읽기량 (byte)", result.Stats.BytesRead]);
                        summary.WriteValues(["검사 시간 (초)", result.Stats.Elapsed.TotalSeconds]);
                        summary.WriteValues(["비교 방법", "크기 → Quick Fingerprint → SHA-256. 1 MiB 이하는 전체 SHA-256을 한 번 계산합니다."]);
                        summary.WriteValues(["안전 정책", "원본 변경 없음. Cloud-only 및 Reparse Point는 제외합니다."]);
                    }
                    while (moreScopeRows && summary.Rows < RowsPerSheet)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        summary.WriteValues(scopeRows.Current);
                        moreScopeRows = scopeRows.MoveNext();
                    }
                    summaryPart++;
                } while (moreScopeRows);
                WriteIssues("Errors", errors);
                WriteIssues("Skipped", result.Skipped);
                cancellationToken.ThrowIfCancellationRequested();
                WriteStyles(archive);
                WritePackage(archive, sheets);

                void WriteIssues(string name, IReadOnlyList<ScanError> issues)
                {
                    int part = 0;
                    SheetBuilder? builder = null;
                    try
                    {
                        do
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            var info = new SheetInfo(sheets.Count + 1, part == 0 ? name : $"{name}_{part + 1}", ["경로", "구분", "내용"]);
                            sheets.Add(info);
                            builder = new SheetBuilder(archive, info, [70, 28, 100]);
                            foreach (var issue in issues.Skip(part * RowsPerSheet).Take(RowsPerSheet))
                            {
                                cancellationToken.ThrowIfCancellationRequested();
                                builder.WriteError(issue);
                            }
                            builder.Dispose(); builder = null;
                            part++;
                        } while ((long)part * RowsPerSheet < issues.Count);
                    }
                    finally { builder?.Dispose(); }
                }
            }
            cancellationToken.ThrowIfCancellationRequested();
            File.Move(staging, destination, overwrite: false);
            return new(destination, rowCount, errors.Count, resultSheets);
        }
        finally
        {
            try { if (File.Exists(staging)) File.Delete(staging); } catch (IOException) { }
        }
    }

    private static IEnumerable<object[]> ScopeRows(DuplicateScanScope? scope)
    {
        // Results produced directly by DuplicateDetector carry no Explorer/CLI selection.
        if (scope is null) yield break;
        string mode = scope.Mode switch
        {
            DuplicateMode.Folders => "폴더 중복 파일 찾기",
            DuplicateMode.SelectedFiles => "선택 파일 중 중복 찾기",
            DuplicateMode.Matches => "같은 파일 찾기",
            _ => throw new ArgumentOutOfRangeException(nameof(scope))
        };
        yield return ["요청한 검사 방식", mode];
        yield return ["하위 폴더 포함", scope.Mode == DuplicateMode.SelectedFiles ? "아니요" : "예"];
        if (scope.Mode == DuplicateMode.Matches)
            yield return ["요청한 기준 파일", scope.ReferencePath ?? ""];
        else
            yield return [scope.Mode == DuplicateMode.Folders ? "요청한 폴더 수" : "요청한 파일 수", scope.SelectedCount];
        foreach (string path in scope.RequestedFolders)
            yield return ["요청한 검사 폴더", path];
    }

    private static List<(string Text, string? TargetLocation)> DuplicateNotices(DuplicateResult result, int exportWarnings)
    {
        var notices = new List<(string, string?)>();
        if (result.Errors.Count > 0 || result.Skipped.Count > 0)
            notices.Add(("일부 항목을 검사하지 못했습니다. 확인된 결과를 표시합니다.", null));
        if (result.Errors.Count > 0)
            notices.Add(($"검사 오류 {result.Errors.Count:N0}건 · 상세 보기", IssueLocation("Errors", 0)));
        if (result.Skipped.Count > 0)
            notices.Add(($"건너뛴 항목 {result.Skipped.Count:N0}건 · 상세 보기", IssueLocation("Skipped", 0)));
        if (exportWarnings > 0)
            notices.Add(($"Excel 링크·복사 정보 경고 {exportWarnings:N0}건 · 상세 보기", IssueLocation("Errors", result.Errors.Count)));
        return notices;
    }

    private sealed partial class SheetBuilder
    {
        public void WriteEmptyDuplicateNotice(DuplicateResult result, bool matches)
        {
            // Leave the table's reserved empty data row and one spacer intact. Notices must never
            // become filterable file rows or appear in the Excel add-in's copy selection.
            int row = headerRow + 3;
            string? reference = result.ReferenceFile?.Entry.AbsolutePath;
            bool incomplete = result.Errors.Count != 0 || result.Skipped.Count != 0;
            bool referenceUnavailable = matches && (reference is null ||
                result.Errors.Any(issue => issue.Path == reference) || result.Skipped.Any(issue => issue.Path == reference));

            string message = (matches, referenceUnavailable, incomplete) switch
            {
                (true, true, _) => "기준 파일을 검사할 수 없어 같은 파일이 있는지 확인하지 못했습니다.",
                (true, false, true) => "일부 항목을 검사하지 못했습니다. 확인된 범위에서는 기준 파일과 내용이 같은 다른 파일이 없습니다.",
                (true, false, false) => "기준 파일과 내용이 같은 다른 파일이 없습니다.",
                (false, _, true) => "일부 항목을 검사하지 못했습니다. 확인된 범위에서는 내용이 같은 파일이 없습니다.",
                _ when result.Stats.ScannedFiles == 0 => "검사할 파일이 없습니다.",
                _ => "내용이 같은 파일이 없습니다."
            };
            WriteLine(message);
            if (result.Errors.Count > 0) WriteLine($"오류 {result.Errors.Count:N0}건 · Errors 시트에서 확인하세요.", IssueLocation("Errors", 0));
            if (result.Skipped.Count > 0) WriteLine($"건너뛴 항목 {result.Skipped.Count:N0}건 · Skipped 시트에서 확인하세요.", IssueLocation("Skipped", 0));

            void WriteLine(string text, string? target = null)
            {
                writer.WriteStartElement("row", Main);
                writer.WriteAttributeString("r", row.ToString(CultureInfo.InvariantCulture));
                TextCell(writer, Cell(0, row), text, target is null ? 0 : 3);
                if (target is not null) noticeRows.Add((row, target));
                writer.WriteEndElement();
                row++;
            }
        }

        public void WriteDuplicate(DuplicateGroup group, DuplicateFile file, string? link, bool matches, string itemId, string sourceRecord)
        {
            var entry = file.Entry;
            object[] values = matches
                ? [entry.Name, entry.Extension, entry.SizeBytes ?? 0, FileSizeFormatter.Format(entry.SizeBytes ?? 0), entry.ModifiedAt, entry.RelativePath, entry.AbsolutePath, file.FullSha256 ?? ""]
                : [group.GroupId, group.Files.Count, group.RecoverableBytes, entry.Name, entry.Extension, entry.SizeBytes ?? 0,
                    FileSizeFormatter.Format(entry.SizeBytes ?? 0), entry.ModifiedAt, entry.RelativePath, entry.AbsolutePath, file.FullSha256 ?? ""];
            WriteValues([.. values, itemId, sourceRecord], link);
        }

        public void WriteValues(object[] values, string? link = null)
        {
            int row = ++Rows + headerRow;
            writer.WriteStartElement("row", Main); writer.WriteAttributeString("r", row.ToString(CultureInfo.InvariantCulture));
            for (int column = 0; column < values.Length; column++)
            {
                string cell = Cell(column, row);
                switch (values[column])
                {
                    case DateTime date: DateCell(writer, cell, date); break;
                    case long number: NumberCell(writer, cell, number, 1); break;
                    case int number: NumberCell(writer, cell, number, 1); break;
                    case double number: NumberCell(writer, cell, number); break;
                    default: TextCell(writer, cell, values[column].ToString() ?? "", column == linkColumn && link is not null ? 3 : 0); break;
                }
            }
            writer.WriteEndElement();
            links.Add(link ?? "");
        }
    }
}
