using System.Runtime.InteropServices;
using System.Windows.Forms.Automation;

namespace FileListToExcel.App;

internal sealed class WorkbookRecoveryDialog : Form
{
    internal WorkbookRecoveryDialog(string path, Action<string> copyPath, Func<string, Task<bool>> revealPath)
    {
        Text = "File List to Excel · 결과 파일";
        AutoScaleMode = AutoScaleMode.Dpi;
        AutoSize = true;
        AutoSizeMode = AutoSizeMode.GrowAndShrink;
        FormBorderStyle = FormBorderStyle.FixedDialog;
        StartPosition = FormStartPosition.CenterScreen;
        MaximizeBox = MinimizeBox = false;
        var layout = new TableLayoutPanel
        {
            AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(16),
            ColumnCount = 1, Dock = DockStyle.Fill
        };
        layout.Controls.Add(new Label { AutoSize = true, Text = "결과 파일을 저장했지만 자동으로 열 수 없습니다." });
        layout.Controls.Add(new Label { AutoSize = true, Text = "저장된 파일 경로", Margin = new Padding(3, 12, 3, 0) });
        var pathBox = new TextBox
        {
            Text = path, ReadOnly = true, Multiline = true, WordWrap = true, ScrollBars = ScrollBars.Vertical,
            Width = 510, Height = Font.Height * 3 + 8, Anchor = AnchorStyles.Left | AnchorStyles.Right,
            AccessibleName = "저장된 파일 경로"
        };
        layout.Controls.Add(pathBox);
        var status = new Label
        {
            AutoSize = true, MinimumSize = new Size(0, Font.Height), LiveSetting = AutomationLiveSetting.Polite
        };
        layout.Controls.Add(status);

        var reveal = new Button { Text = "폴더에서 보기", AutoSize = true };
        var copy = new Button { Text = "경로 복사", AutoSize = true };
        var close = new Button { Text = "닫기", AutoSize = true, DialogResult = DialogResult.Cancel };
        var actions = new FlowLayoutPanel
        {
            AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, WrapContents = false, Anchor = AnchorStyles.Right
        };
        actions.Controls.AddRange([reveal, copy, close]);
        layout.Controls.Add(actions);
        Controls.Add(layout);
        CancelButton = close;
        Shown += (_, _) =>
        {
            pathBox.Focus();
            pathBox.Select(0, 0);
            pathBox.ScrollToCaret();
        };

        copy.Click += (_, _) =>
        {
            try { copyPath(path); status.Text = "파일 경로를 복사했습니다."; }
            catch (ExternalException)
            {
                status.Text = "클립보드를 사용할 수 없습니다. 잠시 후 다시 시도하세요.";
                SelectPath();
            }
        };
        reveal.Click += async (_, _) =>
        {
            reveal.Enabled = false;
            status.Text = "탐색기에서 파일을 찾고 있습니다…";
            bool opened = await revealPath(path);
            if (IsDisposed || Disposing) return;
            reveal.Enabled = true;
            status.Text = opened ? "탐색기에서 파일을 표시했습니다." : "탐색기에서 파일을 찾을 수 없습니다. 저장된 경로를 확인하세요.";
            if (!opened) SelectPath();
        };

        void SelectPath()
        {
            pathBox.Focus();
            pathBox.SelectAll();
        }
    }
}
