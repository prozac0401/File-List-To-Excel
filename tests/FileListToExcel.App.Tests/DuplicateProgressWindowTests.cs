using System.Reflection;
using FileListToExcel.App;
using FileListToExcel.Core;
using Xunit;

namespace FileListToExcel.App.Tests;

public sealed class DuplicateProgressWindowTests
{
    [Fact]
    public async Task LocalAndUncPathsStayPairedWithTheirVisibleReadCountsAndClearWhenInactive()
    {
        var completed = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try
            {
                using var cancellation = new CancellationTokenSource();
                var type = typeof(CommandLine).Assembly.GetType("FileListToExcel.App.ProgressWindow", throwOnError: true)!;
                using var form = (Form)Activator.CreateInstance(type, BindingFlags.NonPublic | BindingFlags.Instance,
                    binder: null, args: [cancellation, true], culture: null)!;
                form.Opacity = 0;
                form.ShowInTaskbar = false;
                form.Show();
                var update = type.GetMethod("UpdateProgress", BindingFlags.NonPublic | BindingFlags.Instance)!;
                void Send(ScanProgress value) { update.Invoke(form, [value]); Application.DoEvents(); }
                var first = new FileHashProgress(@"\\server\share\긴 폴더\A&B.bin", 1536L * 1024 * 1024, 4L << 30);
                var second = new FileHashProgress(@"C:\다른 폴더\A&B.bin", 2 << 20, 16 << 20);
                var full = new DuplicateProgress(DuplicateStage.FullHash, 4, 4, 4, 2, second.Path)
                    { ActiveFullReads = [first, second] };
                Send(new(4, 0, second.Path, full));
                var panel = Assert.Single(form.Controls.OfType<TableLayoutPanel>());
                Assert.True(panel.Visible);
                Label Cell(int row) => Assert.IsType<Label>(panel.GetControlFromPosition(0, row));
                Assert.Equal(first.Path, Cell(0).Text);
                Assert.Equal("4 GB 중 1.5 GB 읽음", Cell(1).Text);
                Assert.Equal(second.Path, Cell(2).Text);
                Assert.Equal("16 MB 중 2 MB 읽음", Cell(3).Text);
                Assert.False(Cell(0).UseMnemonic);
                for (int row = 0; row < 4; ++row)
                {
                    var label = Cell(row);
                    Assert.True(panel.ClientRectangle.Contains(label.Bounds));
                    Assert.True(label.Height >= TextRenderer.MeasureText(label.Text, label.Font).Height);
                    if (row > 0) Assert.True(Cell(row - 1).Bottom <= label.Top);
                }
                Assert.Equal(ProgressBarStyle.Marquee, Assert.Single(form.Controls.OfType<ProgressBar>()).Style);
                Send(new(4, 0, first.Path, full with { CurrentPath = first.Path, ActiveFullReads = [first] }));
                Assert.Equal(first.Path, Cell(0).Text);
                Assert.Empty(Cell(2).Text);
                Assert.Empty(Cell(3).Text);
                Send(new(4, 0, "", new(DuplicateStage.Completed, 4, 4, 4, 4, "")));
                Assert.False(panel.Visible);
                Send(new(4, 0, "Excel 결과 저장 중…"));
                Assert.False(panel.Visible);
                Send(new(4, 0, second.Path, full));
                Assert.True(panel.Visible);
                var buttons = Assert.Single(form.Controls.OfType<FlowLayoutPanel>());
                Assert.Single(buttons.Controls.OfType<Button>()).PerformClick();
                Send(new(4, 0, second.Path, full));
                Assert.True(cancellation.IsCancellationRequested);
                Assert.False(panel.Visible);
                completed.SetResult();
            }
            catch (Exception ex) { completed.SetException(ex); }
        }) { IsBackground = true };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        await completed.Task.WaitAsync(TimeSpan.FromSeconds(30));
    }
}
