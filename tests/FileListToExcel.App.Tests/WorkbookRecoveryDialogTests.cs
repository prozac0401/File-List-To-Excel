using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using FileListToExcel.App;
using Xunit;

namespace FileListToExcel.App.Tests;

public sealed class WorkbookRecoveryDialogTests
{
    [Fact]
    public async Task CopyAndRevealUseExactWorkbookAndCanRetryWithoutLosingPath()
    {
        const string path = @"C:\Users\엑셀 사용자, #100% 😀\AppData\Local\Temp\FileListToExcel\Duplicates_20261129_135359_d23dcf8206c34dd2bfa4d03a13527546.xlsx";
        var completed = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        var thread = new Thread(() =>
        {
            try
            {
                string? copied = null, revealed = null;
                bool clipboardBusy = true, explorerAvailable = false;
                Action<string> copy = value =>
                {
                    if (clipboardBusy) throw new ExternalException("Clipboard is busy");
                    copied = value;
                };
                Func<string, Task<bool>> reveal = value => { revealed = value; return Task.FromResult(explorerAvailable); };
                var type = typeof(CommandLine).Assembly.GetType("FileListToExcel.App.WorkbookRecoveryDialog", throwOnError: true)!;
                using var dialog = (Form)Activator.CreateInstance(type, BindingFlags.Instance | BindingFlags.NonPublic,
                    binder: null, args: [path, copy, reveal], culture: null)!;
                dialog.Opacity = 0;
                dialog.ShowInTaskbar = false;
                dialog.Show();
                Application.DoEvents();
                var layout = Assert.Single(dialog.Controls.OfType<TableLayoutPanel>());
                var field = Assert.Single(layout.Controls.OfType<TextBox>());
                Assert.True(field.ReadOnly && field.TabStop);
                Assert.Equal(path, field.Text);
                Assert.False(string.IsNullOrWhiteSpace(field.AccessibleName));
                Assert.True(field.Multiline && field.WordWrap);
                Assert.Equal(ScrollBars.Vertical, field.ScrollBars);
                Assert.Equal(0, field.SelectionStart);
                Assert.Equal(0, field.SelectionLength);
                var first = field.GetPositionFromCharIndex(0);
                var last = field.GetPositionFromCharIndex(path.Length - 1);
                Assert.InRange(first.Y, 0, field.Font.Height);
                Assert.InRange(last.Y, first.Y + 1, field.ClientSize.Height - field.Font.Height);
                var buttons = Assert.Single(layout.Controls.OfType<FlowLayoutPanel>()).Controls.OfType<Button>().ToArray();
                var copyButton = buttons.Single(button => button.Text == "경로 복사");
                var revealButton = buttons.Single(button => button.Text == "폴더에서 보기");
                Assert.Same(dialog.CancelButton, buttons.Single(button => button.Text == "닫기"));

                copyButton.PerformClick();
                Assert.Equal(path, field.SelectedText);
                Assert.Contains(layout.Controls.OfType<Label>(), label => label.Text.Contains("클립보드"));
                clipboardBusy = false;
                copyButton.PerformClick();
                Assert.Equal(path, copied);
                revealButton.PerformClick();
                Assert.Equal(path, revealed);
                Assert.Equal(path, field.SelectedText);
                Assert.Contains(layout.Controls.OfType<Label>(), label => label.Text.Contains("찾을 수 없습니다"));
                Assert.True(revealButton.Enabled && dialog.Visible);
                explorerAvailable = true;
                revealButton.PerformClick();
                Assert.Contains(layout.Controls.OfType<Label>(), label => label.Text == "탐색기에서 파일을 표시했습니다.");
                dialog.Close();
                completed.SetResult();
            }
            catch (Exception ex) { completed.SetException(ex); }
        }) { IsBackground = true };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        await completed.Task.WaitAsync(TimeSpan.FromSeconds(30));
    }
}
