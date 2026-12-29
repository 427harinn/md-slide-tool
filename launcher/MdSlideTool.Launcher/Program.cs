using System.Diagnostics;
using System.Drawing;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace MdSlideTool.Launcher;

internal static class Program
{
    [STAThread]
    private static void Main()
    {
        ApplicationConfiguration.Initialize();
        Application.Run(new LauncherForm());
    }
}

internal sealed class LauncherForm : Form
{
    private const string Endpoint = "http://127.0.0.1:8765/mcp";
    private static readonly string StateDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "md-slide-tool", "launcher");
    private readonly string settingsPath = Path.Combine(StateDir, "settings.json");
    private readonly Label status = new() { AutoSize = true, Font = new Font(SystemFonts.MessageBoxFont!, FontStyle.Bold) };
    private readonly Label explanation = new() { AutoSize = true, MaximumSize = new Size(760, 0) };
    private readonly Label stage = new() { AutoSize = true, MaximumSize = new Size(760, 0) };
    private readonly Button startButton = new() { Text = "利用開始", AutoSize = true };
    private readonly Button stopButton = new() { Text = "停止", AutoSize = true, Enabled = false };
    private readonly Button copyButton = new() { Text = "接続先をコピー", AutoSize = true, Enabled = false };
    private readonly Button refreshButton = new() { Text = "再表示", AutoSize = true };
    private readonly Button pptxButton = new() { Text = "PowerPointで開く", AutoSize = true };
    private readonly Button qmdButton = new() { Text = "Markdown（.qmd）を編集", AutoSize = true };
    private readonly Button folderButton = new() { Text = "保存先を開く", AutoSize = true };
    private readonly Button templateButton = new() { Text = "新しいテンプレートを作る", AutoSize = true };
    private readonly Button templateFolderButton = new() { Text = "テンプレートの保存先を開く", AutoSize = true };
    private readonly Button detailsButton = new() { Text = "接続・エラーの詳細", AutoSize = true };
    private readonly Label emptyDecks = new() { Text = "作成済みスライドがありません。", AutoSize = true, Visible = false, Padding = new Padding(8) };
    private readonly ListView decks = new() { View = View.Details, FullRowSelect = true, MultiSelect = false, HideSelection = false, Dock = DockStyle.Fill };
    private readonly System.Windows.Forms.Timer progressTimer = new() { Interval = 1000 };
    private LauncherSettings settings;
    private bool busy;
    private bool formClosing;
    private long operationGeneration;
    private long observationGeneration;
    private string? observedRoot;
    private Task<LauncherObservation>? observationTask;
    private CancellationTokenSource? observationCancellation;
    private LauncherObservation cachedObservation = LauncherObservation.Unknown("状態を確認中です。");
    private readonly SemaphoreSlim checkOnlyGate = new(1, 1);
    private string activeStage = "dependency-check";
    private string lastErrorId = "none";
    private Stopwatch? activeWatch;

    public LauncherForm()
    {
        Text = "md-slide-tool";
        StartPosition = FormStartPosition.CenterScreen;
        MinimumSize = new Size(820, 700);
        Size = new Size(900, 780);
        AutoScaleMode = AutoScaleMode.Dpi;
        Font = SystemFonts.MessageBoxFont!;
        settings = LoadSettings();
        progressTimer.Tick += (_, _) => { if (busy && activeWatch is not null) stage.Text = activeStage == "mcp-ready" ? $"MCP ready通知を受信しました。最終確認中… 経過 {activeWatch.Elapsed.ToString(@"mm\:ss")}。" : activeWatch.Elapsed >= TimeSpan.FromSeconds(60) ? "起動PowerShellの終了を待っています。二重起動防止のため操作を保留中です。詳細で状態を確認してください。" : FriendlyStage(activeStage, activeWatch.Elapsed); };
        BuildUi();
        _ = RefreshStateAsync();
    }

    private void BuildUi()
    {
        var outer = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 7, Padding = new Padding(18), AutoSize = false };
        FormClosing += (_, _) => { formClosing = true; ++operationGeneration; };
        outer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        outer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        outer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        outer.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
        outer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        outer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        outer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        Controls.Add(outer);

        var header = new TableLayoutPanel { Dock = DockStyle.Top, ColumnCount = 2, AutoSize = true };
        header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
        header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        header.Controls.Add(new Label { Text = "md-slide-tool", AutoSize = true, Font = new Font(Font.FontFamily, 18, FontStyle.Bold), Anchor = AnchorStyles.Left });
        var settingsButton = new Button { Text = "設定", AutoSize = true, Anchor = AnchorStyles.Right };
        settingsButton.Click += (_, _) => ShowSettings();
        header.Controls.Add(settingsButton, 1, 0);
        outer.Controls.Add(header, 0, 0);

        var statusBox = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown, WrapContents = false, Dock = DockStyle.Top, Padding = new Padding(0, 8, 0, 8) };
        statusBox.Controls.Add(status);
        statusBox.Controls.Add(explanation);
        statusBox.Controls.Add(stage);
        outer.Controls.Add(statusBox, 0, 1);

        var mainActions = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Top, WrapContents = true, Padding = new Padding(0, 2, 0, 8) };
        startButton.BackColor = Color.FromArgb(0, 120, 212); startButton.ForeColor = Color.White; startButton.FlatStyle = FlatStyle.System;
        startButton.Click += async (_, _) => await StartServices();
        stopButton.Click += async (_, _) => await StopService();
        copyButton.Click += (_, _) => { Clipboard.SetText(Endpoint); stage.Text = "接続先をコピーしました。AIクライアントの設定は別途必要です。"; };
        mainActions.Controls.AddRange([startButton, stopButton, copyButton]);
        outer.Controls.Add(mainActions, 0, 2);

        var slideSection = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 3, Margin = new Padding(0, 8, 0, 8) };
        slideSection.RowStyles.Add(new RowStyle(SizeType.AutoSize)); slideSection.RowStyles.Add(new RowStyle(SizeType.Percent, 100)); slideSection.RowStyles.Add(new RowStyle(SizeType.AutoSize));
        var slideHeader = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill };
        slideHeader.Controls.Add(new Label { Text = "作成済みスライド", AutoSize = true, Font = new Font(Font, FontStyle.Bold), Padding = new Padding(0, 6, 8, 0) });
        refreshButton.Click += (_, _) => { if (!busy) _ = RefreshStateAsync(); }; slideHeader.Controls.Add(refreshButton);
        slideSection.Controls.Add(slideHeader, 0, 0);
        decks.Columns.Add("名称", 280); decks.Columns.Add("更新日時", 160); decks.Columns.Add("Markdown（.qmd）", 130); decks.Columns.Add("PPTX（ファイル存在のみ）", 170);
        decks.SelectedIndexChanged += (_, _) => UpdateDeckButtons();
        slideSection.Controls.Add(decks, 0, 1);
        slideSection.Controls.Add(emptyDecks, 0, 1);
        var deckButtons = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true, Padding = new Padding(0, 5, 0, 0) };
        pptxButton.Click += (_, _) => OpenSelected("pptx"); qmdButton.Click += (_, _) => OpenSelected("qmd"); folderButton.Click += (_, _) => OpenSelected("folder");
        deckButtons.Controls.AddRange([pptxButton, qmdButton, folderButton]); slideSection.Controls.Add(deckButtons, 0, 2);
        outer.Controls.Add(slideSection, 0, 3);

        var templateBox = new GroupBox { Text = "テンプレート", Dock = DockStyle.Top, AutoSize = true, Padding = new Padding(10) };
        var templateActions = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, WrapContents = true };
        templateButton.Click += async (_, _) => await CreateTemplateAsync(); templateFolderButton.Click += (_, _) => OpenPath(Path.Combine(settings.RepositoryPath, "mcp", "templates"));
        templateActions.Controls.AddRange([templateButton, templateFolderButton]); templateBox.Controls.Add(templateActions);
        outer.Controls.Add(templateBox, 0, 4);

        var bottom = new FlowLayoutPanel { Dock = DockStyle.Top, AutoSize = true, WrapContents = true, Padding = new Padding(0, 8, 0, 0) };
        detailsButton.Click += async (_, _) => await ShowDetailsAsync();
        bottom.Controls.Add(detailsButton); bottom.Controls.Add(new Label { Text = "バージョン 1.0.0", AutoSize = true, Padding = new Padding(10, 7, 0, 0) });
        outer.Controls.Add(bottom, 0, 5);
        outer.Controls.Add(new Label { Text = "利用開始を押すとAIによるスライド作成を使えます。初回は数分かかることがあります。", AutoSize = true, MaximumSize = new Size(760, 0), Padding = new Padding(0, 6, 0, 0) }, 0, 6);
        UpdateDeckButtons();
    }

    private LauncherSettings LoadSettings()
    {
        try { if (File.Exists(settingsPath)) return JsonSerializer.Deserialize<LauncherSettings>(File.ReadAllText(settingsPath)) ?? DefaultSettings(); } catch { }
        return DefaultSettings();
    }

    private LauncherSettings DefaultSettings()
    {
        var root = FindRepository(AppContext.BaseDirectory) ?? AppContext.BaseDirectory;
        return new LauncherSettings { RepositoryPath = root };
    }

    private static string? FindRepository(string start)
    {
        var dir = new DirectoryInfo(start);
        while (dir is not null)
        {
            if (File.Exists(Path.Combine(dir.FullName, "mcp", "server.py")) && File.Exists(Path.Combine(dir.FullName, "launch-md-slide-tool.ps1"))) return dir.FullName;
            dir = dir.Parent;
        }
        return null;
    }

    private async Task<LauncherObservation?> RefreshStateAsync()
    {
        if (IsDisposed || formClosing) return null;
        RefreshDecks();
        string root = settings.RepositoryPath;
        long generation = operationGeneration;
        if (busy) { ApplyBusyControls(); return cachedObservation; }
        InvalidateObservation();
        var state = await ObserveStateAsync(root, generation);
        if (IsDisposed || formClosing || busy || root != settings.RepositoryPath || generation != operationGeneration) return null;
        cachedObservation = state;
        bool ready = state.Initialize == InitializeState.Matching && state.Identity == IdentityState.Matching;
        bool unknownService = state.Initialize == InitializeState.Matching && state.Identity != IdentityState.Matching;
        status.Text = ready ? "● 選択した保存先で利用可能です" : unknownService ? "● MCP応答あり（管理対象の一致は未確認）" : state.Initialize == InitializeState.Unresponsive ? "● MCP応答を確認できません" : "● 状態を確認中／未確認";
        status.ForeColor = ready ? Color.DarkGreen : unknownService ? Color.DarkGoldenrod : Color.DimGray;
        var missing = MissingLaunchDependencies();
        explanation.Text = ready ? "選択した保存先のサービスが利用可能です。外部AIへの接続は未確認です。" : unknownService ? "MCP応答はありますが、選択した保存先の管理対象とは確認できていません。停止操作は無効です。\n次にすること：設定で起動元の保存先を選ぶか、起動元の管理元でサービスを停止してから［再表示］してください。" : state.Initialize == InitializeState.Unresponsive ? "MCP initialize応答を確認できません。プロセス停止とは限りません。\n次にすること：しばらく待って［再表示］し、続く場合は［接続・エラーの詳細］を確認してください。" : missing.Count > 0 ? $"スライド作成に必要なソフトがありません：{string.Join("、", missing)}。入手してから［利用開始］を押してください。" : "サービス状態を確認できません。しばらくしてから再表示してください。";
        stopButton.Enabled = !busy && ready;
        startButton.Enabled = !busy;
        copyButton.Enabled = !busy && ready;
        if (!ready && !unknownService) stage.Text = state.Note;
        return state;
    }

    private void InvalidateObservation()
    {
        cachedObservation = LauncherObservation.Unknown("状態を確認中です。");
        status.Text = "● 状態を確認中／未確認";
        status.ForeColor = Color.DimGray;
        explanation.Text = "サービス状態を確認しています。照合が完了するまで操作できません。";
        stopButton.Enabled = false;
        copyButton.Enabled = false;
    }

    private void ApplyBusyControls()
    {
        startButton.Enabled = !busy;
        stopButton.Enabled = !busy && cachedObservation.Initialize == InitializeState.Matching && cachedObservation.Identity == IdentityState.Matching;
        copyButton.Enabled = !busy && cachedObservation.Initialize == InitializeState.Matching && cachedObservation.Identity == IdentityState.Matching;
        templateButton.Enabled = !busy;
        refreshButton.Enabled = !busy;
    }

    private Task<LauncherObservation> ObserveStateAsync(string root, long generation, bool fresh = false)
    {
        if (fresh || observationTask is not { IsCompleted: false } || observedRoot != root || observationGeneration != generation || observationGeneration != operationGeneration)
        {
            observationCancellation?.Cancel();
            observedRoot = root;
            observationGeneration = generation;
            observationCancellation = new CancellationTokenSource();
            observationTask = ProbeStateAsync(root, observationCancellation.Token);
        }
        return observationTask;
    }

    private async Task<LauncherObservation> ProbeStateAsync(string root, CancellationToken cancellationToken)
    {
        var initializeWatch = Stopwatch.StartNew();
        var initializeTask = Task.Run(ProbeInitialize);
        var identityWatch = Stopwatch.StartNew();
        var identityTask = CheckManagedIdentityAsync(root, cancellationToken);
        await Task.WhenAll(initializeTask, identityTask);
        AppendDiagnostic("state", $"event=T1; source=launcher_initialize; elapsed_seconds={initializeWatch.Elapsed.TotalSeconds:F1}");
        AppendDiagnostic("state", $"event=initialize; result={initializeTask.Result.ToString().ToLowerInvariant()}; elapsed_seconds={initializeWatch.Elapsed.TotalSeconds:F1}");
        AppendDiagnostic("state", $"event=identity; result={identityTask.Result.Identity.ToString().ToLowerInvariant()}; exit_code={identityTask.Result.ExitCode?.ToString() ?? "-1"}; elapsed_seconds={identityWatch.Elapsed.TotalSeconds:F1}");
        string note = identityTask.Result.Identity switch
        {
            IdentityState.Matching when initializeTask.Result == InitializeState.Matching => "選択した保存先のサービスが利用可能です。",
            IdentityState.MutexBusy => "起動または停止処理中です。照合を保留しています。しばらくして再表示してください。",
            IdentityState.Timeout => "管理対象の照合が10秒で完了しませんでした。しばらくしてから再表示してください。",
            IdentityState.Error => "管理対象の照合でエラーが発生しました。詳細を確認してください。",
            IdentityState.Mismatch when initializeTask.Result == InitializeState.Matching => "MCP応答はありますが、選択した保存先の管理対象とは確認できていません。",
            IdentityState.Mismatch when initializeTask.Result == InitializeState.Mismatch => "別のMCP応答を確認しました。選択した保存先の管理対象とは確認できていません。",
            _ when initializeTask.Result == InitializeState.Error => "MCP応答を読み取りましたが、initialize結果を検証できませんでした。",
            _ when initializeTask.Result == InitializeState.Unresponsive => "MCP initialize応答を確認できません。プロセス停止とは限りません。",
            _ => "サービス状態を確認できません。しばらくしてから再表示してください。"
        };
        return new LauncherObservation(initializeTask.Result, identityTask.Result.Identity, note);
    }

    private async Task<(IdentityState Identity, int? ExitCode)> CheckManagedIdentityAsync(string root, CancellationToken cancellationToken)
    {
        var watch = Stopwatch.StartNew();
        try { if (!await checkOnlyGate.WaitAsync(TimeSpan.FromSeconds(10), cancellationToken)) return (IdentityState.Timeout, null); }
        catch (OperationCanceledException) { return (IdentityState.Timeout, null); }
        Task<(IdentityState Identity, int? ExitCode)> checkTask = RunCheckOnlyAsync(root, cancellationToken);
        TimeSpan remaining = TimeSpan.FromSeconds(10) - watch.Elapsed;
        if (remaining <= TimeSpan.Zero) return (IdentityState.Timeout, null);
        try { return await checkTask.WaitAsync(remaining, cancellationToken); }
        catch (TimeoutException) { return (IdentityState.Timeout, null); }
        catch (OperationCanceledException) { return (IdentityState.Timeout, null); }
    }

    private async Task<(IdentityState Identity, int? ExitCode)> RunCheckOnlyAsync(string root, CancellationToken cancellationToken)
    {
        string script = Path.Combine(AppContext.BaseDirectory, "stop-managed-mcp.ps1");
        if (!File.Exists(script)) script = Path.Combine(root, "launcher", "stop-managed-mcp.ps1");
        if (!File.Exists(script)) { checkOnlyGate.Release(); return (IdentityState.Error, null); }
        try
        {
            var psi = new ProcessStartInfo("powershell.exe") { UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = root };
            psi.ArgumentList.Add("-NoProfile"); psi.ArgumentList.Add("-ExecutionPolicy"); psi.ArgumentList.Add("Bypass"); psi.ArgumentList.Add("-File"); psi.ArgumentList.Add(script); psi.ArgumentList.Add("-RepositoryRoot"); psi.ArgumentList.Add(root); psi.ArgumentList.Add("-CheckOnly");
            using var process = Process.Start(psi);
            if (process is null) return (IdentityState.Error, null);
            using var cancellation = cancellationToken.Register(() => { try { if (!process.HasExited) process.Kill(entireProcessTree: false); } catch { } });
            Task exited = process.WaitForExitAsync();
            if (cancellationToken.IsCancellationRequested) { try { process.Kill(entireProcessTree: false); } catch { } }
            if (await Task.WhenAny(exited, Task.Delay(TimeSpan.FromSeconds(10))) != exited)
            {
                try { process.Kill(entireProcessTree: false); } catch { }
                await exited;
                return (IdentityState.Timeout, null);
            }
            await exited;
            return process.ExitCode switch { 0 => (IdentityState.Matching, 0), 3 => (IdentityState.Mismatch, 3), 5 => (IdentityState.MutexBusy, 5), _ => (IdentityState.Error, process.ExitCode) };
        }
        catch { return (IdentityState.Error, null); }
        finally { checkOnlyGate.Release(); }
    }

    private enum InitializeState { Matching, Mismatch, Unresponsive, Error }
    private enum IdentityState { Matching, Mismatch, MutexBusy, Timeout, Error }
    private sealed record LauncherObservation(InitializeState Initialize, IdentityState Identity, string Note)
    {
        public static LauncherObservation Unknown(string note) => new(InitializeState.Unresponsive, IdentityState.Error, note);
    }

    private void RefreshDecks()
    {
        decks.BeginUpdate(); decks.Items.Clear();
        string root = Path.Combine(settings.RepositoryPath, "projects");
        if (Directory.Exists(root))
        {
            foreach (string folder in Directory.EnumerateDirectories(root).OrderByDescending(Directory.GetLastWriteTimeUtc))
            {
                string metadataPath = Path.Combine(folder, "deck.json");
                if (!File.Exists(metadataPath)) continue;
                try
                {
                    using var doc = JsonDocument.Parse(File.ReadAllText(metadataPath));
                    var data = doc.RootElement;
                    if (data.ValueKind != JsonValueKind.Object || !data.TryGetProperty("deck_id", out var id) || id.ValueKind != JsonValueKind.String || string.IsNullOrWhiteSpace(id.GetString()) || !data.TryGetProperty("name", out var name) || name.ValueKind != JsonValueKind.String) continue;
                    string qmd = Path.Combine(folder, "deck.qmd"), pptx = Path.Combine(folder, "deck.pptx");
                    string updated = data.TryGetProperty("updated_at", out var timestamp) && timestamp.ValueKind == JsonValueKind.String ? timestamp.GetString() ?? "" : "不明";
                    var item = new ListViewItem(name.GetString() ?? "（名称なし）") { Tag = folder };
                    item.SubItems.Add(updated); item.SubItems.Add(File.Exists(qmd) ? "あり" : "なし"); item.SubItems.Add(File.Exists(pptx) ? "ファイルあり（生成成功か・最新版かは未確認）" : "なし");
                    decks.Items.Add(item);
                }
                catch (Exception ex) when (ex is IOException or JsonException or UnauthorizedAccessException or InvalidOperationException) { }
            }
        }
        decks.EndUpdate(); emptyDecks.Visible = decks.Items.Count == 0; UpdateDeckButtons();
    }

    private void UpdateDeckButtons()
    {
        string? folder = decks.SelectedItems.Count > 0 ? decks.SelectedItems[0].Tag as string : null;
        pptxButton.Enabled = folder is not null && File.Exists(Path.Combine(folder, "deck.pptx"));
        qmdButton.Enabled = folder is not null && File.Exists(Path.Combine(folder, "deck.qmd"));
        folderButton.Enabled = folder is not null && Directory.Exists(folder);
    }

    private async Task StartServices()
    {
        if (busy) return;
        string root = settings.RepositoryPath;
        long generation = ++operationGeneration;
        if (!Directory.Exists(root) || !File.Exists(Path.Combine(root, "launch-md-slide-tool.ps1")))
        { MessageBox.Show(this, "利用するリポジトリが見つかりません。設定でリポジトリ場所を選び直してください。", "md-slide-tool", MessageBoxButtons.OK, MessageBoxIcon.Warning); return; }
        var missing = MissingLaunchDependencies();
        if (missing.Count > 0) { MessageBox.Show(this, $"スライド作成に必要なソフトがありません：{string.Join("、", missing)}\n\nDocker Desktop: https://www.docker.com/products/docker-desktop/\nPython 3: https://www.python.org/downloads/windows/\n\nインストール後、もう一度［利用開始］を押してください。", "必要なソフト", MessageBoxButtons.OK, MessageBoxIcon.Information); return; }
        busy = true; ApplyBusyControls(); observationCancellation?.Cancel(); observationTask = null; observedRoot = root; cachedObservation = LauncherObservation.Unknown("起動処理中です。最終確認が終わるまで操作は保留されます。"); stage.Text = "起動処理を開始しています…";
        var watch = Stopwatch.StartNew(); activeWatch = watch; activeStage = "dependency-check"; lastErrorId = "none"; progressTimer.Start();
        AppendDiagnostic("start", $"event=T0; elapsed_seconds=0");
        bool processExited = false;
        bool processStarted = false;
        try
        {
            var psi = new ProcessStartInfo("powershell.exe") { UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true, StandardOutputEncoding = Encoding.UTF8, StandardErrorEncoding = Encoding.UTF8, WorkingDirectory = root };
            psi.ArgumentList.Add("-NoProfile"); psi.ArgumentList.Add("-ExecutionPolicy"); psi.ArgumentList.Add("Bypass"); psi.ArgumentList.Add("-File"); psi.ArgumentList.Add(Path.Combine(root, "launch-md-slide-tool.ps1")); psi.ArgumentList.Add("-MachineProgress");
            using var process = new Process { StartInfo = psi, EnableRaisingEvents = true };
            var exited = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var stdoutEof = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            var stderrEof = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
            int finalizing = 0;
            string observedErrorId = "none";
            EventHandler exitedHandler = (_, _) => exited.TrySetResult();
            DataReceivedEventHandler stdoutHandler = (_, e) =>
            {
                if (e.Data is null) { stdoutEof.TrySetResult(); return; }
                if (e.Data?.StartsWith("@@MDSTAGE:", StringComparison.Ordinal) == true)
                {
                    string key = e.Data[10..]; if (!IsAllowedStage(key)) return;
                    if (key == "mcp-ready") AppendDiagnostic("start", $"event=T1; source=launcher_progress; elapsed_seconds={watch.Elapsed.TotalSeconds:F1}");
                    PostUi(() => { if (generation != operationGeneration || Volatile.Read(ref finalizing) != 0) return; activeStage = key; stage.Text = key == "mcp-ready" ? "MCP ready通知を受信しました。最終確認中…" : FriendlyStage(key, watch.Elapsed); AppendDiagnostic("start", $"stage={key}; elapsed_seconds={watch.Elapsed.TotalSeconds:F0}"); });
                }
                else if (e.Data?.StartsWith("@@MDERROR:", StringComparison.Ordinal) == true)
                {
                    string key = e.Data[10..]; if (!IsAllowedErrorId(key)) return; Volatile.Write(ref observedErrorId, key); PostUi(() => { if (generation != operationGeneration || Volatile.Read(ref finalizing) != 0) return; lastErrorId = key; stage.Text = FriendlyError(key); AppendDiagnostic("start-failed", $"error_id={key}"); });
                }
            };
            DataReceivedEventHandler stderrHandler = (_, e) => { if (e.Data is null) { stderrEof.TrySetResult(); return; } PostUi(() => { if (generation != operationGeneration || Volatile.Read(ref finalizing) != 0) return; stage.Text = "起動処理でエラーが発生しました。接続・エラーの詳細を確認してください。"; AppendDiagnostic("start-error", "PowerShell error output received"); }); };
            process.Exited += exitedHandler;
            process.OutputDataReceived += stdoutHandler;
            process.ErrorDataReceived += stderrHandler;
            if (!process.Start()) throw new InvalidOperationException("起動PowerShellを開始できません。");
            processStarted = true;
            try { process.BeginOutputReadLine(); process.BeginErrorReadLine(); }
            catch
            {
                try { await process.WaitForExitAsync(); processExited = true; AppendDiagnostic("start", $"event=T2; exit_code={process.ExitCode}; elapsed_seconds={watch.Elapsed.TotalSeconds:F1}"); }
                catch { }
                try { process.CancelOutputRead(); } catch { }
                try { process.CancelErrorRead(); } catch { }
                throw;
            }
            if (process.HasExited) exited.TrySetResult();
            await exited.Task;
            processExited = true;
            int exitCode = process.ExitCode;
            AppendDiagnostic("start", $"event=T2; exit_code={exitCode}; elapsed_seconds={watch.Elapsed.TotalSeconds:F1}");
            Task eofWait = Task.WhenAll(stdoutEof.Task, stderrEof.Task);
            Task eofDeadline = Task.Delay(TimeSpan.FromSeconds(2));
            await Task.WhenAny(eofWait, eofDeadline);
            if (stdoutEof.Task.IsCompleted) AppendDiagnostic("start", $"event=stdout-eof; elapsed_seconds={watch.Elapsed.TotalSeconds:F1}");
            if (stderrEof.Task.IsCompleted) AppendDiagnostic("start", $"event=stderr-eof; elapsed_seconds={watch.Elapsed.TotalSeconds:F1}");
            if (!stdoutEof.Task.IsCompleted || !stderrEof.Task.IsCompleted) { AppendDiagnostic("start", "event=stream-eof-timeout; timeout_seconds=2"); try { process.CancelOutputRead(); } catch { } try { process.CancelErrorRead(); } catch { } }
            process.Exited -= exitedHandler;
            process.OutputDataReceived -= stdoutHandler;
            process.ErrorDataReceived -= stderrHandler;
            Interlocked.Exchange(ref finalizing, 1);
            string finalErrorId = Volatile.Read(ref observedErrorId);
            if (finalErrorId != "none") lastErrorId = finalErrorId;
            LauncherObservation readiness = exitCode == 0 ? await ObserveStateAsync(root, generation, fresh: true) : LauncherObservation.Unknown("起動PowerShellが失敗しました。接続・エラーの詳細を確認してください。");
            string outcome = exitCode != 0 ? "start-failed" : readiness.Initialize == InitializeState.Matching && readiness.Identity == IdentityState.Matching ? "ready" : "start-unverified";
            if (exitCode != 0) { if (lastErrorId == "none") lastErrorId = "unexpected"; stage.Text = FriendlyError(lastErrorId); }
            else if (readiness.Initialize == InitializeState.Matching && readiness.Identity == IdentityState.Matching) stage.Text = $"選択した保存先のサービスは利用可能です（{watch.Elapsed.ToString(@"mm\:ss")}）。AIクライアントの接続は別途設定してください。";
            else stage.Text = readiness.Note;
            AppendDiagnostic(outcome, $"exit_code={exitCode}; elapsed_seconds={watch.Elapsed.TotalSeconds:F1}");
            cachedObservation = readiness;
            status.Text = exitCode == 0 && readiness.Initialize == InitializeState.Matching && readiness.Identity == IdentityState.Matching ? "● 選択した保存先で利用可能です" : exitCode == 0 && readiness.Initialize == InitializeState.Matching ? "● MCP応答あり（管理対象の一致は未確認）" : "● 状態を確認中／未確認";
            explanation.Text = exitCode == 0 ? readiness.Note + " 外部AIへの接続は未確認です。" : "起動処理は失敗しました。サービス状態と開始結果を分けて表示しています。";
        }
        catch (Exception ex) { if (!processStarted) processExited = true; stage.Text = processExited ? "起動処理を実行できませんでした。接続・エラーの詳細を確認してください。" : "起動PowerShellがまだ終了していません。二重起動を防ぐため操作を保留しています。しばらく待ってから状態を再表示してください。"; AppendDiagnostic(processExited ? "start-failed" : "start-waiting", $"exception_type={SafeExceptionType(ex)}"); if (!processExited) return; }
        finally { if (processExited) { progressTimer.Stop(); activeWatch = null; busy = false; if (!IsDisposed && !formClosing) { ApplyBusyControls(); AppendDiagnostic("state", $"event=T3; elapsed_seconds={watch.Elapsed.TotalSeconds:F1}"); } } }
    }

    private static bool IsAllowedStage(string key) => key is "dependency-check" or "docker-start" or "docker-wait" or "mcp-dependencies" or "mcp-start" or "mcp-ready";
    private static bool IsAllowedErrorId(string key) => key is "dependency_docker_missing" or "dependency_python_missing" or "dependency_python_setup_failed" or "docker_timeout" or "port_in_use_unresponsive" or "mcp_root_unverified" or "mcp_dependencies_failed" or "mcp_start_failed" or "mcp_timeout" or "unexpected";

    private static string FriendlyStage(string key, TimeSpan elapsed)
    {
        string label = key switch { "dependency-check" => "必要なソフトを確認中…", "docker-start" => "Docker Desktopを起動中…", "docker-wait" => "Docker準備中…", "mcp-dependencies" => "MCPサービスを準備中…", "mcp-start" => "AI接続サービスを開始中…", "mcp-ready" => "利用可能です", _ => "準備中…" };
        return $"{label} 経過 {elapsed.ToString(@"mm\:ss")}。初回は数分かかることがあります。";
    }

    private static string FriendlyError(string key) => key switch
    {
        "dependency_docker_missing" => "できなかったこと：Docker Desktopを確認できませんでした。\n次にすること：Docker Desktopをインストールしてから、もう一度［利用開始］を押してください。",
        "dependency_python_missing" => "できなかったこと：Python 3を確認できませんでした。\n次にすること：Python 3とPython Launcherをインストールしてから、もう一度［利用開始］を押してください。",
        "dependency_python_setup_failed" => "できなかったこと：Pythonの実行環境を準備できませんでした。\n次にすること：Python 3のインストール状態を確認し、もう一度［利用開始］を押してください。",
        "docker_timeout" => "できなかったこと：スライド生成環境の準備が時間内に完了しませんでした。\n次にすること：Docker Desktopを開いて起動完了を確認し、［利用開始］をもう一度押してください。",
        "port_in_use_unresponsive" => "できなかったこと：AI接続用のポート8765は使用中ですが、md-slide-toolの応答を確認できませんでした。\n次にすること：詳細を確認し、ポートを使っているサービスを特定してから再確認してください。",
        "mcp_root_unverified" => "できなかったこと：応答中のMCPサービスが選択した保存先で起動されたことを確認できませんでした。\n次にすること：設定で起動元の保存先を選ぶか、起動元の管理元でサービスを停止してから再試行してください。この画面から自動停止はしません。",
        "mcp_dependencies_failed" => "できなかったこと：AI接続サービスの依存ソフトを準備できませんでした。\n次にすること：ネットワーク接続を確認し、詳細ログを見てから［利用開始］を押してください。",
        "mcp_start_failed" => "できなかったこと：このPCのAI接続サービスを開始できませんでした。\n次にすること：接続・エラーの詳細で診断ログを開き、内容を確認してください。",
        "mcp_timeout" => "できなかったこと：AI接続サービスの応答を確認できませんでした。\n次にすること：接続・エラーの詳細で診断ログを開き、内容を確認してください。",
        _ => "できなかったこと：AI接続サービスを開始できませんでした。\n次にすること：Docker Desktopの状態と接続・エラーの詳細を確認してください。"
    };

    private async Task StopService()
    {
        if (busy) return;
        var confirm = MessageBox.Show(this, "生成・更新中のスライドがある場合は停止しないでください。処理が終わっていることを確認してから停止します。\n\n選択した保存先の管理対象サービスだけを停止します。続けますか？", "AI接続サービスの停止", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
        if (confirm != DialogResult.Yes) return;
        string root = settings.RepositoryPath;
        ++operationGeneration;
        InvalidateObservation();
        busy = true; ApplyBusyControls(); stage.Text = "管理対象のAI接続サービスを確認しています…";
        try
        {
            string script = Path.Combine(AppContext.BaseDirectory, "stop-managed-mcp.ps1");
            if (!File.Exists(script)) script = Path.Combine(root, "launcher", "stop-managed-mcp.ps1");
            if (!File.Exists(script)) throw new FileNotFoundException("停止用スクリプトがありません。");
            var psi = new ProcessStartInfo("powershell.exe") { UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = root };
            psi.ArgumentList.Add("-NoProfile"); psi.ArgumentList.Add("-ExecutionPolicy"); psi.ArgumentList.Add("Bypass"); psi.ArgumentList.Add("-File"); psi.ArgumentList.Add(script); psi.ArgumentList.Add("-RepositoryRoot"); psi.ArgumentList.Add(root); psi.ArgumentList.Add("-ConfirmedByUser");
            using var proc = Process.Start(psi) ?? throw new InvalidOperationException("停止処理を開始できません。");
            await proc.WaitForExitAsync();
            stage.Text = proc.ExitCode == 0 ? "AI接続サービスを停止しました。Dockerはそのままです。" : "管理対象サービスを確認または停止できませんでした。プロセス情報は保持しています。詳細を確認してください。";
            string stopCode = proc.ExitCode == 0 ? "stop_success" : "stop_not_managed";
            AppendDiagnostic(proc.ExitCode == 0 ? "stop" : "stop-failed", $"error_id={stopCode}; exit_code={proc.ExitCode}");
        }
        catch (Exception ex) { stage.Text = "サービスを停止できませんでした。詳細を確認してください。"; AppendDiagnostic("stop-failed", $"error_id=stop_failed; exception_type={SafeExceptionType(ex)}"); }
        finally { InvalidateObservation(); busy = false; observationTask = null; if (!IsDisposed && !formClosing) { ApplyBusyControls(); await RefreshStateAsync(); } }
    }

    private InitializeState ProbeInitialize()
    {
        try
        {
            using var client = new HttpClient { Timeout = TimeSpan.FromSeconds(1) };
            var req = new HttpRequestMessage(HttpMethod.Post, Endpoint) { Content = new StringContent("{\"jsonrpc\":\"2.0\",\"id\":1,\"method\":\"initialize\",\"params\":{\"protocolVersion\":\"2025-03-26\",\"capabilities\":{},\"clientInfo\":{\"name\":\"md-slide-tool-launcher\",\"version\":\"1.0\"}}}", Encoding.UTF8, "application/json") };
            req.Headers.Accept.ParseAdd("application/json"); req.Headers.Accept.ParseAdd("text/event-stream");
            using var response = client.Send(req); string body = response.Content.ReadAsStringAsync().GetAwaiter().GetResult();
            string? sessionId = response.Headers.TryGetValues("Mcp-Session-Id", out var values) ? values.FirstOrDefault() : null;
            try
            {
                string jsonLine = body.Split('\n').FirstOrDefault(line => line.StartsWith("data:", StringComparison.Ordinal)) is { } data ? data[5..].Trim() : body.Trim();
                using var json = JsonDocument.Parse(jsonLine);
                if (!response.IsSuccessStatusCode) return InitializeState.Unresponsive;
                bool matches = json.RootElement.TryGetProperty("result", out var result) && result.ValueKind == JsonValueKind.Object && result.TryGetProperty("serverInfo", out var serverInfo) && serverInfo.ValueKind == JsonValueKind.Object && serverInfo.TryGetProperty("name", out var name) && name.ValueKind == JsonValueKind.String && name.GetString() == "md-slide-tool";
                return matches ? InitializeState.Matching : InitializeState.Mismatch;
            }
            catch (JsonException) { return InitializeState.Error; }
            catch (InvalidOperationException) { return InitializeState.Error; }
            finally
            {
                if (!string.IsNullOrWhiteSpace(sessionId))
                {
                    try { using var close = new HttpRequestMessage(HttpMethod.Delete, Endpoint); close.Headers.TryAddWithoutValidation("MCP-Session-Id", sessionId); client.Send(close).Dispose(); } catch { }
                }
            }
        }
        catch { return InitializeState.Unresponsive; }
    }

    private void OpenSelected(string kind)
    {
        if (decks.SelectedItems.Count == 0) return;
        string folder = (string)decks.SelectedItems[0].Tag!;
        string path = kind switch { "qmd" => Path.Combine(folder, "deck.qmd"), "pptx" => Path.Combine(folder, "deck.pptx"), _ => folder };
        if (!File.Exists(path) && !Directory.Exists(path)) return;
        try
        {
            if (kind == "qmd" && !string.IsNullOrWhiteSpace(settings.EditorPath))
            {
                if (!File.Exists(settings.EditorPath)) throw new FileNotFoundException("設定したエディタが見つかりません。", settings.EditorPath);
                var psi = new ProcessStartInfo(settings.EditorPath) { UseShellExecute = false }; psi.ArgumentList.Add(path); _ = Process.Start(psi) ?? throw new InvalidOperationException("エディタを起動できませんでした.");
            }
            else if (kind == "qmd" && !settings.EditorPromptShown)
            {
                settings.EditorPromptShown = true; SaveSettings();
                var result = MessageBox.Show(this, "Markdown（.qmd）を開くアプリが未設定です。Windowsの関連付けで開きますか？\n［いいえ］を選ぶと設定画面を開きます。", "Markdown編集", MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                if (result == DialogResult.No) { ShowSettings(); return; }
                OpenPath(path);
            }
            else OpenPath(path);
        }
        catch (Exception ex) { ShowOpenFailure(path, ex); }
    }

    private bool OpenPath(string path)
    {
        if (!File.Exists(path) && !Directory.Exists(path)) { ShowOpenFailure(path, new FileNotFoundException("指定した場所が見つかりません。", path)); return false; }
        try { var process = Process.Start(new ProcessStartInfo(path) { UseShellExecute = true }); if (process is null) throw new InvalidOperationException("関連付けられたアプリを起動できませんでした。"); return true; }
        catch (Exception ex) { ShowOpenFailure(path, ex); return false; }
    }

    private void ShowOpenFailure(string path, Exception ex) => MessageBox.Show(this, $"開けなかった対象：{path}\n\n次にすること：PowerPointまたはファイルの関連付けを確認してください。QMDの場合は［設定］で実行ファイルを選び直してください。\n\n詳細：{ex.Message}", "ファイルを開けませんでした", MessageBoxButtons.OK, MessageBoxIcon.Error);

    private async Task CreateTemplateAsync()
    {
        if (busy) return;
        using var dialog = new TemplateDialog();
        if (dialog.ShowDialog(this) != DialogResult.OK) return;
        string id = dialog.TemplateId;
        if (!Regex.IsMatch(id, "^[a-z][a-z0-9_-]{0,62}$") || Regex.IsMatch(id, "^(con|prn|aux|nul|com[1-9]|lpt[1-9])$", RegexOptions.IgnoreCase)) { MessageBox.Show("名前（内部ID）は英小文字で始め、英小文字・数字・_・- を使ってください。", "テンプレート"); return; }
        string node = FindCommand("node.exe") ?? FindCommand("node") ?? "";
        string cli = Path.Combine(settings.RepositoryPath, "cli", "slidegen.js");
        if (node.Length == 0) { MessageBox.Show("できなかったこと：Node.jsを確認できませんでした。\n次にすること：Node.jsをインストールしてから、テンプレート作成をもう一度お試しください。", "テンプレート"); return; }
        if (!File.Exists(cli) || !File.Exists(Path.Combine(settings.RepositoryPath, "node_modules", "commander", "package.json"))) { MessageBox.Show("できなかったこと：CLI依存ソフトが見つかりませんでした。\n次にすること：リポジトリのフォルダで npm install を実行してから、テンプレート作成をもう一度お試しください。", "テンプレート"); return; }
        string destination = Path.Combine(settings.RepositoryPath, "mcp", "templates", id);
        if (Directory.Exists(destination)) { MessageBox.Show("この内部IDはすでに使われています。別のIDを入力してください。", "テンプレート"); return; }
        try
        {
            var psi = new ProcessStartInfo(node) { UseShellExecute = false, CreateNoWindow = true, WorkingDirectory = settings.RepositoryPath, RedirectStandardOutput = true, RedirectStandardError = true };
            psi.ArgumentList.Add(cli); psi.ArgumentList.Add("template"); psi.ArgumentList.Add("new"); psi.ArgumentList.Add(id);
            busy = true; ++operationGeneration; ApplyBusyControls();
            using var proc = Process.Start(psi) ?? throw new InvalidOperationException();
            Task<string> outputTask = proc.StandardOutput.ReadToEndAsync(); Task<string> errorTask = proc.StandardError.ReadToEndAsync();
            await proc.WaitForExitAsync(); string output = await outputTask; string error = await errorTask;
            if (proc.ExitCode != 0 || !File.Exists(Path.Combine(destination, "template.pptx"))) { MessageBox.Show("テンプレートを作成できませんでした。\n" + (string.IsNullOrWhiteSpace(error) ? output : error), "テンプレート", MessageBoxButtons.OK, MessageBoxIcon.Error); AppendDiagnostic("template-failed", $"exit_code={proc.ExitCode}"); return; }
            bool openRequested = OpenPath(Path.Combine(destination, "template.pptx"));
            if (openRequested) MessageBox.Show("テンプレートを作成しました。Windowsの既定アプリで開くよう要求しました。", "テンプレート");
            else MessageBox.Show($"テンプレートは作成済みですが、開けませんでした。\n保存先: {destination}\n次にすること：PPTXの関連付けを確認し、保存先から開いてください。", "テンプレート");
            AppendDiagnostic("template-created", "success");
        }
        catch (Exception ex) { MessageBox.Show("テンプレート作成を実行できませんでした。\n" + ex.Message, "テンプレート"); AppendDiagnostic("template-failed", SafeExceptionType(ex)); }
        finally { InvalidateObservation(); busy = false; observationTask = null; if (!IsDisposed && !formClosing) { ApplyBusyControls(); await RefreshStateAsync(); } }
    }

    private void ShowSettings()
    {
        if (busy)
        {
            ShowBusySettingsMessage();
            return;
        }
        using var form = new Form { Text = "設定", StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog, MinimizeBox = false, MaximizeBox = false, AutoSize = true, AutoSizeMode = AutoSizeMode.GrowAndShrink, Padding = new Padding(16), Width = 680 };
        var panel = new TableLayoutPanel { AutoSize = true, ColumnCount = 3, Dock = DockStyle.Fill };
        panel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize)); panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100)); panel.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
        var repo = new TextBox { Text = settings.RepositoryPath, Width = 440, Dock = DockStyle.Fill }; var editor = new TextBox { Text = settings.EditorPath ?? "", Width = 440, Dock = DockStyle.Fill };
        panel.Controls.Add(new Label { Text = "利用中のリポジトリ場所", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 0); panel.Controls.Add(repo, 1, 0);
        var browseRepo = new Button { Text = "選択…", AutoSize = true }; browseRepo.Click += (_, _) => { using var dlg = new FolderBrowserDialog(); if (Directory.Exists(repo.Text)) dlg.SelectedPath = repo.Text; if (dlg.ShowDialog(form) == DialogResult.OK) repo.Text = dlg.SelectedPath; }; panel.Controls.Add(browseRepo, 2, 0);
        panel.Controls.Add(new Label { Text = "QMDエディタ（実行ファイル）", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 1); panel.Controls.Add(editor, 1, 1);
        var browseEditor = new Button { Text = "選択…", AutoSize = true }; browseEditor.Click += (_, _) => { using var dlg = new OpenFileDialog { Filter = "実行ファイル (*.exe)|*.exe|すべてのファイル (*.*)|*.*" }; if (dlg.ShowDialog(form) == DialogResult.OK) editor.Text = dlg.FileName; }; panel.Controls.Add(browseEditor, 2, 1);
        var save = new Button { Text = "保存", AutoSize = true }; save.Click += (_, _) => { if (busy) { ShowBusySettingsMessage(form); return; } if (!File.Exists(Path.Combine(repo.Text, "launch-md-slide-tool.ps1"))) { MessageBox.Show(form, "起動スクリプトが見つかりません。リポジトリ場所を確認してください。"); return; } InvalidateObservation(); ++operationGeneration; observationCancellation?.Cancel(); observationTask = null; settings.RepositoryPath = repo.Text; settings.EditorPath = string.IsNullOrWhiteSpace(editor.Text) ? null : editor.Text; SaveSettings(); form.DialogResult = DialogResult.OK; };
        panel.Controls.Add(save, 2, 2); form.Controls.Add(panel); form.ShowDialog(this); _ = RefreshStateAsync();
    }

    private void ShowBusySettingsMessage(IWin32Window? owner = null) => MessageBox.Show(owner ?? this, "できなかったこと：起動中のため設定を開いたり保存したりできませんでした。\n次にすること：起動処理が終わってから、もう一度設定してください。", "起動中の設定変更", MessageBoxButtons.OK, MessageBoxIcon.Information);

    private async Task ShowDetailsAsync()
    {
        Directory.CreateDirectory(StateDir);
        string root = settings.RepositoryPath; long generation = operationGeneration;
        LauncherObservation? detailState = cachedObservation;
        if (!busy) detailState = await RefreshStateAsync();
        else if (observationTask is { IsCompleted: false } inProgress) detailState = await inProgress;
        if (IsDisposed || formClosing || root != settings.RepositoryPath || generation != operationGeneration) return;
        if (detailState is null) return;
        string serviceState = detailState.Initialize == InitializeState.Matching && detailState.Identity == IdentityState.Matching ? "選択した保存先のMCP initializeと管理identityが一致" : detailState.Note;
        var form = new Form { Text = "接続・エラーの詳細", StartPosition = FormStartPosition.CenterParent, Size = new Size(720, 500), MinimizeBox = false };
        var text = new TextBox { Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical, Dock = DockStyle.Fill, Text = $"ローカルURL: {Endpoint}\r\n状態: {serviceState}\r\nAIクライアントへの接続: 未確認（クライアント側の初回設定・再接続が必要）\r\n停止対象: {(detailState.Identity == IdentityState.Matching ? "管理PIDと実行ファイルを照合して確認" : "本ツール管理のPIDを確認できません。停止操作は無効です。")}\r\nDocker Desktop: 起動した場合も終了しません\r\n\r\n接続設定の手順:\r\n1. ［接続先をコピー］でURLをコピーします。\r\n2. 利用するAIクライアントのMCP設定にStreamable HTTPのURLとして登録します。\r\n3. AIクライアントのMCPを再接続し、ツール一覧を更新します。\r\n4. 429などの応答はAIクライアント側を含む接続経路の診断が必要です。この画面は原因を特定していません。\r\n\r\n診断ログ: {StateDir}\r\nログには操作名、所要時間、許可リスト済みのエラーコードを保存します。認証情報やデッキ内容は保存しません。" };
        string jsonConfig = "{\"mcpServers\":{\"md-slide-tool\":{\"url\":\"" + Endpoint + "\"}}}";
        string errorGuidance = lastErrorId == "none" ? "直近の起動エラーはありません。" : FriendlyError(lastErrorId);
        text.Text += $"\r\n直近の起動エラーコード: {lastErrorId}\r\n{errorGuidance}\r\nCodex CLI: codex mcp add md-slide-tool --url {Endpoint}\r\nCodex TOML:\r\n[mcp_servers.md_slide_tool]\r\nurl = \"{Endpoint}\"\r\nJSON形式:\r\n{jsonConfig}\r\n接続後はAIクライアントでMCPを再接続し、ツール一覧を更新してください。\r\n\r\nランチャー診断ログ（直近20件）:\r\n{ReadSafeDiagnosticTail()}";
        var open = new Button { Text = "診断ログの保存先を開く", AutoSize = true, Dock = DockStyle.Bottom }; open.Click += (_, _) => OpenPath(StateDir); form.Controls.Add(text); form.Controls.Add(open); form.ShowDialog(this);
    }

    private void SaveSettings()
    {
        Directory.CreateDirectory(StateDir); File.WriteAllText(settingsPath, JsonSerializer.Serialize(settings, new JsonSerializerOptions { WriteIndented = true }));
    }

    private static string? FindCommand(string name) => Environment.GetEnvironmentVariable("PATH")?.Split(Path.PathSeparator).Select(p => Path.Combine(p.Trim('"'), name)).FirstOrDefault(File.Exists);

    private static List<string> MissingLaunchDependencies()
    {
        var missing = new List<string>();
        if (FindCommand("docker.exe") is null && !File.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Docker", "Docker", "resources", "bin", "docker.exe"))) missing.Add("Docker Desktop");
        if (FindCommand("py.exe") is null && FindCommand("python.exe") is null) missing.Add("Python 3");
        return missing;
    }

    private static void AppendDiagnostic(string action, string detail)
    {
        try { Directory.CreateDirectory(StateDir); File.AppendAllText(Path.Combine(StateDir, "launcher.log"), $"{DateTimeOffset.Now:O}\taction={action}\t{detail}\r\n"); } catch { }
    }

    private static string SafeExceptionType(Exception exception) => Regex.Replace(exception.GetType().Name, "[^A-Za-z0-9_]", "");

    private void PostUi(Action action)
    {
        if (IsDisposed || Disposing || formClosing || !IsHandleCreated) return;
        try { BeginInvoke(() => { if (!IsDisposed && !Disposing && !formClosing) action(); }); } catch (InvalidOperationException) { }
    }

    private static string ReadSafeDiagnosticTail()
    {
        try
        {
            string path = Path.Combine(StateDir, "launcher.log");
            if (!File.Exists(path)) return "診断ログはまだありません。";
            var safeLines = File.ReadLines(path)
                .Where(line => Regex.IsMatch(line, "^\\d{4}-\\d{2}-\\d{2}T[^\\t]+\\taction=[a-z-]+\\t(?:stage=[a-z-]+; elapsed_seconds=\\d+|error_id=[a-z_]+(?:; exit_code=\\d+; elapsed_seconds=\\d+|; exit_code=\\d+)?|elapsed_seconds=\\d+(?:\\.\\d)?|exit_code=\\d+|exception_type=[A-Za-z0-9_]+|success|event=(?:T0|T1|T2|T3|stdout-eof|stderr-eof); (?:source=[a-z_]+; )?elapsed_seconds=\\d+(?:\\.\\d)?|event=stream-eof-timeout; timeout_seconds=2|event=T2; exit_code=\\d+; elapsed_seconds=\\d+(?:\\.\\d)?|event=initialize; result=(?:matching|mismatch|unresponsive|error); elapsed_seconds=\\d+(?:\\.\\d)?|event=identity; result=(?:matching|mismatch|mutexbusy|timeout|error); exit_code=-?\\d+; elapsed_seconds=\\d+(?:\\.\\d)?)$"))
                .TakeLast(20)
                .ToArray();
            return safeLines.Length == 0 ? "利用可能な診断項目はありません。" : string.Join(Environment.NewLine, safeLines);
        }
        catch { return "診断ログを読み取れませんでした。保存先を開いて確認してください。"; }
    }
}

internal sealed class TemplateDialog : Form
{
    private readonly TextBox id = new() { Width = 300 };
    public string TemplateId => id.Text.Trim();
    public TemplateDialog()
    {
        Text = "新しいテンプレート"; StartPosition = FormStartPosition.CenterParent; FormBorderStyle = FormBorderStyle.FixedDialog; MaximizeBox = false; MinimizeBox = false; AutoSize = true; AutoSizeMode = AutoSizeMode.GrowAndShrink; Padding = new Padding(16);
        var panel = new TableLayoutPanel { AutoSize = true, ColumnCount = 2 };
        panel.Controls.Add(new Label { Text = "名前（内部ID）", AutoSize = true, Anchor = AnchorStyles.Left }, 0, 0); panel.Controls.Add(id, 1, 0);
        panel.Controls.Add(new Label { Text = "英小文字で始め、英小文字・数字・_・- を使用（例: product_blue）。同じIDは上書きしません。", AutoSize = true, MaximumSize = new Size(480, 0) }, 0, 1); panel.SetColumnSpan(panel.GetControlFromPosition(0, 1)!, 2);
        var create = new Button { Text = "作成", AutoSize = true }; create.Click += (_, _) => { if (string.IsNullOrWhiteSpace(id.Text)) { MessageBox.Show(this, "内部IDを入力してください。"); return; } DialogResult = DialogResult.OK; };
        var cancel = new Button { Text = "キャンセル", AutoSize = true, DialogResult = DialogResult.Cancel }; panel.Controls.Add(create, 0, 2); panel.Controls.Add(cancel, 1, 2); Controls.Add(panel); AcceptButton = create; CancelButton = cancel;
    }
}

internal sealed class LauncherSettings
{
    public string RepositoryPath { get; set; } = "";
    public string? EditorPath { get; set; }
    public bool EditorPromptShown { get; set; }
}
