using System.Diagnostics;
using FileListToExcel.Core;

namespace FileListToExcel.App;

internal sealed class CollectWindow : Form
{
    private readonly CollectRequest request;
    private readonly CancellationTokenSource cancellation = new();
    private readonly Label status = new() { AutoSize = false, Dock = DockStyle.Fill, Padding = new Padding(18), Text = "선택한 파일을 확인하고 있습니다…", AutoEllipsis = true };
    private readonly ProgressBar progressBar = new() { Dock = DockStyle.Bottom, Height = 20, Style = ProgressBarStyle.Marquee };
    private readonly FlowLayoutPanel actions = new() { Dock = DockStyle.Bottom, Height = 54, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(8) };
    private readonly Button cancel = new() { Text = "취소", AutoSize = true };
    private bool complete;
    internal int ExitCode { get; private set; }

    internal CollectWindow(CollectRequest request)
    {
        this.request = request;
        Text = "파일목록 · 선택한 파일 복사";
        ClientSize = new Size(660, 235);
        MinimumSize = new Size(550, 250);
        StartPosition = FormStartPosition.CenterScreen;
        actions.Controls.Add(cancel);
        Controls.Add(status);
        Controls.Add(progressBar);
        Controls.Add(actions);
        cancel.Click += (_, _) => RequestCancel();
        FormClosing += (_, e) => { if (!complete) { e.Cancel = true; RequestCancel(); } };
        Shown += async (_, _) => await RunAsync();
    }

    private void RequestCancel()
    {
        cancellation.Cancel();
        cancel.Enabled = false;
        status.Text = "취소 요청 중… 현재 네트워크/OS 호출이 끝날 때까지 시간이 걸릴 수 있습니다.";
    }

    private async Task RunAsync(CopyPlan? plan = null)
    {
        try
        {
            if (plan is null)
                plan = await Task.Run(() => new CopyPlanner().BuildPlan(request.Rows, cancellation.Token));
            else
            {
                complete = false;
                ClearActions();
                actions.Controls.Add(cancel);
                progressBar.Style = ProgressBarStyle.Marquee;
                progressBar.Visible = true;
            }
            CopyResult result;
            string? cancellationMessage = null;
            if (cancellation.IsCancellationRequested)
            {
                cancellationMessage = "파일 확인 단계에서 취소했습니다.";
                result = await new CopyService().RecordCancelledAsync(plan);
            }
            else if (plan.EligibleFiles.Count == 0)
                result = await new CopyService().RecordPlanAsync(plan);
            else
            {
                status.Text = $"복사 가능 {plan.EligibleFiles.Count:N0}개 · 예상 {FileSizeFormatter.Format(plan.TotalBytes)}\n제외 {plan.ExcludedCount:N0}개 · 같은 원본 중복 {plan.DuplicateCount:N0}개";
                var destination = CollectFolderPicker.Pick(plan, Handle);
                if (destination is null)
                {
                    cancellationMessage = "목적 폴더 선택을 취소했습니다.";
                    result = await new CopyService().RecordCancelledAsync(plan);
                }
                else
                {
                    var progress = new Progress<CopyProgress>(value =>
                    {
                        if (complete || cancellation.IsCancellationRequested) return;
                        status.Text = $"{value.FileName}\n\n처리 {value.CompletedCount:N0}/{value.TotalCount:N0}개\n전송 {FileSizeFormatter.Format(value.TransferredBytes)} · 예상 {FileSizeFormatter.Format(value.TotalBytes)}";
                        progressBar.Style = ProgressBarStyle.Continuous;
                        progressBar.Value = value.TotalBytes <= 0 ? 0 : (int)Math.Clamp((double)value.TransferredBytes / value.TotalBytes * 100, 0, 100);
                    });
                    result = await new CopyService().CopyAsync(plan, destination, progress, cancellation.Token);
                }
            }
            ShowResult(result, plan.SelectedCount, cancellationMessage, () => RunAsync(plan));
        }
        catch (Exception error)
        {
            complete = true;
            ExitCode = 1;
            status.Text = $"파일 복사를 마치지 못했습니다.\n\n{error.Message}";
            ShowClose();
        }
    }

    private void ShowResult(CopyResult result, int selected, string? cancellationMessage, Func<Task> chooseAnotherFolder)
    {
        complete = true;
        ExitCode = result.Cancelled ? 2 : result.FailedCount > 0 ? 1 : 0;
        int duplicates = result.Outcomes.Count(row => row.Status == CopyStatus.Duplicate);
        int excluded = result.Outcomes.Count(row => row.Status == CopyStatus.Excluded);
        if (result.Cancelled && cancellationMessage is null)
        {
            cancellationMessage = "복사를 취소했습니다.";
            if (result.CancelledCount == 0) cancellationMessage = "취소를 요청했을 때 모든 항목의 처리가 끝났습니다.";
            else if (result.CopiedCount > 0) cancellationMessage = "취소하기 전에 완료된 복사본은 모은 폴더에 있습니다.";
        }
        bool canChooseAnotherFolder = result.DestinationPreparationError is not null && !result.Cancelled;
        status.Text = (canChooseAnotherFolder
            ? $"선택한 위치에 복사를 시작할 수 없습니다.\n{result.DestinationPreparationError}\n\n선택한 {selected:N0}개 행을 유지한 채 다른 폴더를 고를 수 있습니다."
            : $"{selected:N0}개 선택 · {result.CopiedCount:N0}개 복사 완료\n제외 {excluded:N0}개 · 중복 선택 {duplicates:N0}개 · 실패 {result.FailedCount:N0}개 · 취소 {result.CancelledCount:N0}개") +
            (cancellationMessage is null ? "" : "\n" + cancellationMessage) +
            (string.IsNullOrEmpty(result.OutputDirectory) ? "" : $"\n\n{result.OutputDirectory}") +
            (result.ReportError is null ? "" : $"\n{result.ReportError}");
        ShowClose();
        if (!string.IsNullOrEmpty(result.OutputDirectory))
            AddAction("모은 폴더 열기", () => Process.Start(new ProcessStartInfo("explorer.exe") { UseShellExecute = true, ArgumentList = { result.OutputDirectory } }));
        if (result.Outcomes.Count > 0)
            AddAction("작업 결과 보기", () => ShowReport(result));
        if (canChooseAnotherFolder)
        {
            var retry = new Button { Text = "다른 폴더 선택", AutoSize = true };
            retry.Click += async (_, _) => await chooseAnotherFolder();
            actions.Controls.Add(retry);
            retry.Select();
        }
    }

    private void ShowReport(CopyResult result)
    {
        using var report = CreateReportForm(result);
        report.ShowDialog(this);
    }

    internal static Form CreateReportForm(CopyResult result)
    {
        var report = new Form { Text = "작업 결과 · 내부용 원본 경로 포함", Width = 1000, Height = 500, StartPosition = FormStartPosition.CenterParent };
        var grid = new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false, AllowUserToDeleteRows = false,
            AutoGenerateColumns = false, AccessibleName = "파일별 복사 결과", TabIndex = 1 };
        void AddColumn(string property, string header, int width, string? name = null) =>
            grid.Columns.Add(new DataGridViewTextBoxColumn { Name = name ?? property, DataPropertyName = property, HeaderText = header, Width = width });
        AddColumn(nameof(CopyOutcome.RowIndex), "선택 순번", 85);
        AddColumn(nameof(CopyOutcome.Status), "결과", 85);
        AddColumn(nameof(CopyOutcome.SourcePath), "파일 이름", 180, "FileName");
        AddColumn(nameof(CopyOutcome.Message), "내용", 300);
        AddColumn(nameof(CopyOutcome.SourcePath), "원본 경로", 240);
        AddColumn(nameof(CopyOutcome.DestinationPath), "복사 경로", 240);
        AddColumn(nameof(CopyOutcome.Code), "코드", 140);
        AddColumn(nameof(CopyOutcome.ItemId), "항목 ID", 250);
        var all = result.Outcomes.ToList();
        var notCopied = all.Where(row => row.Status != CopyStatus.Copied).ToList();
        report.Controls.Add(grid);
        bool filterAvailable = notCopied.Count > 0 && notCopied.Count < all.Count;
        grid.DataSource = filterAvailable ? notCopied : all;
        if (filterAvailable)
        {
            var filter = new CheckBox { Text = $"복사되지 않은 항목만 표시 ({notCopied.Count:N0}개)", Checked = true,
                Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(8), TabIndex = 0 };
            filter.CheckedChanged += (_, _) => grid.DataSource = filter.Checked ? notCopied : all;
            report.Controls.Add(filter);
        }
        grid.CellFormatting += (_, e) =>
        {
            if (e.ColumnIndex >= 0 && grid.Columns[e.ColumnIndex].Name == "FileName" && e.Value is string path)
            { e.Value = Path.GetFileName(path); e.FormattingApplied = true; }
            else if (e.ColumnIndex >= 0 && grid.Columns[e.ColumnIndex].DataPropertyName == nameof(CopyOutcome.RowIndex) && e.Value is int index)
            { e.Value = (index + 1).ToString(System.Globalization.CultureInfo.CurrentCulture); e.FormattingApplied = true; }
            else if (e.Value is CopyStatus outcome)
            {
                e.Value = outcome switch { CopyStatus.Copied => "복사 완료", CopyStatus.Excluded => "제외",
                    CopyStatus.Failed => "실패", CopyStatus.Cancelled => "취소", CopyStatus.Duplicate => "중복 선택", _ => outcome.ToString() };
                e.FormattingApplied = true;
            }
        };
        return report;
    }
    private void ShowClose()
    {
        progressBar.Visible = false;
        ClearActions();
        AddAction("닫기", Close);
    }
    private void ClearActions()
    {
        actions.Controls.Remove(cancel);
        foreach (var button in actions.Controls.OfType<Button>().ToArray()) button.Dispose();
    }
    private void AddAction(string text, Action action)
    {
        var button = new Button { Text = text, AutoSize = true };
        button.Click += (_, _) => { try { action(); } catch (Exception error) { MessageBox.Show(this, error.Message, Text); } };
        actions.Controls.Add(button);
    }
    protected override void Dispose(bool disposing)
    {
        if (disposing) { cancellation.Dispose(); cancel.Dispose(); }
        base.Dispose(disposing);
    }
}
