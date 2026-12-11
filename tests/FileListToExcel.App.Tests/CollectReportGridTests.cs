using System.Reflection;
using System.Windows.Forms;
using FileListToExcel.App;
using FileListToExcel.Core;
using Xunit;

namespace FileListToExcel.App.Tests;

public sealed class CollectReportGridTests
{
    private static readonly Type Window = typeof(CommandLine).Assembly.GetType("FileListToExcel.App.CollectWindow", throwOnError: true)!;
    private static CopyResult Result(bool cancelled, params CopyStatus[] statuses) => new(
        statuses.Contains(CopyStatus.Copied) ? @"C:\delivery" : null, null,
        statuses.Select((status, index) => new CopyOutcome(index, Guid.NewGuid().ToString("D"),
            @"C:\fixtures\=literal.txt", status == CopyStatus.Copied ? @"C:\delivery\=literal.txt" : null,
            status, "Code", "상세 결과")).ToArray(), cancelled);

    private static Form Report(CopyResult result) =>
        (Form)Window.GetMethod("CreateReportForm", BindingFlags.NonPublic | BindingFlags.Static)!.Invoke(null, [result])!;

    private static async Task OnSta(Action verify)
    {
        var completed = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try { verify(); completed.SetResult(); }
            catch (Exception error) { completed.SetException(error); }
        }) { IsBackground = true };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        await completed.Task.WaitAsync(TimeSpan.FromSeconds(30));
    }

    [Fact]
    public Task MixedReportStartsFilteredAndRestoresAllFormattedRows() => OnSta(() =>
    {
        var result = Result(true, CopyStatus.Copied, CopyStatus.Excluded, CopyStatus.Failed, CopyStatus.Cancelled, CopyStatus.Duplicate);
        using var report = Report(result);
        var grid = report.Controls.OfType<DataGridView>().Single();
        var filter = report.Controls.OfType<CheckBox>().Single();
        var errors = new List<Exception>();
        grid.DataError += (_, error) => { if (error.Exception is not null) errors.Add(error.Exception); error.ThrowException = false; };
        _ = report.Handle;
        _ = grid.Handle;
        Assert.True(filter.Checked);
        Assert.Contains("4개", filter.Text);
        Assert.Equal(4, grid.Rows.Count);
        Assert.Equal("2", grid.Rows[0].Cells[nameof(CopyOutcome.RowIndex)].FormattedValue);
        Assert.Equal("제외", grid.Rows[0].Cells[nameof(CopyOutcome.Status)].FormattedValue);
        Assert.Equal("=literal.txt", grid.Rows[0].Cells["FileName"].FormattedValue);
        Assert.Equal(@"C:\fixtures\=literal.txt", grid.Rows[0].Cells[nameof(CopyOutcome.SourcePath)].FormattedValue);
        Assert.True(grid.Columns["FileName"]!.DisplayIndex < grid.Columns[nameof(CopyOutcome.SourcePath)]!.DisplayIndex);
        filter.Checked = false;
        var expected = new[] { "복사 완료", "제외", "실패", "취소", "중복 선택" };
        Assert.Equal(expected.Length, grid.Rows.Count);
        for (int i = 0; i < expected.Length; i++)
        {
            foreach (DataGridViewCell cell in grid.Rows[i].Cells) _ = cell.FormattedValue;
            Assert.Equal((i + 1).ToString(), grid.Rows[i].Cells[nameof(CopyOutcome.RowIndex)].FormattedValue);
            Assert.Equal(expected[i], grid.Rows[i].Cells[nameof(CopyOutcome.Status)].FormattedValue);
        }
        filter.Checked = true;
        Assert.Equal(4, grid.Rows.Count);
        Assert.Empty(errors);
    });

    [Theory]
    [InlineData(CopyStatus.Copied)]
    [InlineData(CopyStatus.Failed)]
    public Task ReportShowsEveryRowWhenFilterWouldBeRedundant(CopyStatus status) => OnSta(() =>
    {
        using var report = Report(Result(false, status, status));
        var grid = report.Controls.OfType<DataGridView>().Single();
        _ = report.Handle;
        _ = grid.Handle;
        Assert.Empty(report.Controls.OfType<CheckBox>());
        Assert.Equal(2, grid.Rows.Count);
    });

    [Fact]
    public Task CompletionShowsEveryOutcomeAndAccurateCancellationContext() => OnSta(() =>
    {
        string Summary(CopyResult result, string? cancellationMessage = null)
        {
            var request = new CollectRequest(Guid.NewGuid(), Guid.NewGuid(), "FileListTable1", []);
            using var window = (Form)Activator.CreateInstance(Window, BindingFlags.NonPublic | BindingFlags.Instance, null, [request], null)!;
            Window.GetMethod("ShowResult", BindingFlags.NonPublic | BindingFlags.Instance)!.Invoke(window,
                [result, result.Outcomes.Count, cancellationMessage, (Func<Task>)(() => Task.CompletedTask)]);
            var actions = window.Controls.OfType<FlowLayoutPanel>().Single().Controls.OfType<Button>();
            Assert.Equal(result.DestinationPreparationError is not null && !result.Cancelled, actions.Any(b => b.Text == "다른 폴더 선택"));
            // Check the control's own visibility independent of its unshown parent.
            using var progress = window.Controls.OfType<ProgressBar>().Single();
            window.Controls.Remove(progress);
            Assert.False(progress.Visible);
            return window.Controls.OfType<Label>().Single().Text;
        }

        string partial = Summary(Result(true, CopyStatus.Copied, CopyStatus.Excluded, CopyStatus.Duplicate, CopyStatus.Failed, CopyStatus.Cancelled));
        Assert.Contains("5개 선택 · 1개 복사 완료", partial);
        Assert.Contains("제외 1개 · 중복 선택 1개 · 실패 1개 · 취소 1개", partial);
        Assert.Contains("완료된 복사본", partial);
        string early = Summary(Result(true, CopyStatus.Cancelled, CopyStatus.Cancelled), "목적 폴더 선택을 취소했습니다.");
        Assert.Contains("2개 선택 · 0개 복사 완료", early);
        Assert.Contains("취소 2개", early);
        Assert.Contains("목적 폴더 선택을 취소했습니다.", early);
        Assert.DoesNotContain("완료된 복사본", early);
        Assert.Contains("취소 0개", Summary(Result(false, CopyStatus.Copied)));
        var badFolder = Result(false, CopyStatus.Failed, CopyStatus.Failed) with { DestinationPreparationError = "NTFS 드라이브의 폴더를 선택하세요." };
        string retry = Summary(badFolder);
        Assert.Contains(badFolder.DestinationPreparationError!, retry);
        Assert.Contains("선택한 2개 행", retry);
        Assert.DoesNotContain("실패 2개", retry);
    });
}
