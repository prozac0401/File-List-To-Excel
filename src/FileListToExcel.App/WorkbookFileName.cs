using System.Buffers.Text;
using System.Globalization;
using FileListToExcel.Core;

namespace FileListToExcel.App;

internal static class WorkbookFileName
{
    // Square brackets are legal in Windows filenames but problematic in Excel workbook names.
    private static readonly char[] InvalidLabelCharacters = [.. Path.GetInvalidFileNameChars(), '[', ']'];

    internal static string Create(AppOptions options)
    {
        var prefix = options.DuplicateRequest?.Mode switch
        {
            null => "FileList",
            DuplicateMode.Matches => "Matches",
            _ => "Duplicates"
        };
        var paths = options.Request?.Paths ?? options.DuplicateRequest!.Paths;
        var label = SourceLabel(paths[0]);
        string additional = paths.Count > 1 ? $" 외 {paths.Count - 1}개" : "";
        string id = Base64Url.EncodeToString(Guid.NewGuid().ToByteArray());
        return $"{prefix}_{label}{additional}_{DateTime.Now:yyyyMMdd_HHmmss}_{id}.xlsx";
    }

    private static string SourceLabel(string path)
    {
        // Taking the last segment also gives a UNC share root its share name.
        string trimmed = path.Replace('/', '\\').TrimEnd('\\');
        string leaf = trimmed[(trimmed.LastIndexOf('\\') + 1)..];
        if (leaf.Length == 2 && char.IsAsciiLetter(leaf[0]) && leaf[1] == ':')
            return $"{char.ToUpperInvariant(leaf[0])} 드라이브";

        string label = string.Join(' ', leaf.Split(InvalidLabelCharacters, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)).Trim(' ', '.');
        if (label.Length == 0) return "선택 항목";
        const int maxLength = 48;
        if (label.Length <= maxLength) return label;
        // Keep combining sequences and emoji intact when shortening a long source name.
        int cut = StringInfo.ParseCombiningCharacters(label).Last(index => index < maxLength);
        return cut == 0 ? "선택 항목" : label[..cut] + "…";
    }
}
