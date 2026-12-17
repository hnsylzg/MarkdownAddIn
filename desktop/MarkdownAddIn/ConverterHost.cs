using System.Collections.Concurrent;
using System.Text.Json;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace MarkdownAddIn;

internal sealed class ConversionResponse
{
    public ConversionResponse(bool ok, string? xml, bool changed, string message, string error, string? markdown = null)
    {
        Ok = ok;
        Xml = xml;
        Changed = changed;
        Message = message;
        Error = error;
        Markdown = markdown;
    }

    public bool Ok { get; }
    public string? Xml { get; }
    public bool Changed { get; }
    public string Message { get; }
    public string Error { get; }
    public string? Markdown { get; }
}

/// <summary>
/// 隐藏的转换宿主：在一个屏幕外的 WinForms 窗体中承载 WebView2，
/// 加载 dist/converter.html 并通过 WebView2 消息通道执行 Markdown ↔ OneNote XML 转换。
/// 全程不显示任何窗口，也不激活或抢占 OneNote 的焦点。
/// </summary>
internal sealed class ConverterHost : Form
{
    private const string VirtualHost = "markdownaddin.local";

    private readonly WebView2 _webView = new();
    private readonly TaskCompletionSource<bool> _ready = new(TaskCreationOptions.RunContinuationsAsynchronously);
    private readonly ConcurrentDictionary<int, TaskCompletionSource<ConversionResponse>> _pending = new();
    private int _nextRequestId;

    public ConverterHost()
    {
        Text = "Markdown Converter";
        FormBorderStyle = FormBorderStyle.None;
        ShowInTaskbar = false;
        StartPosition = FormStartPosition.Manual;
        Location = new Point(-32000, -32000);
        Size = new Size(800, 600);
        MinimizeBox = false;
        MaximizeBox = false;
        ControlBox = false;

        _webView.Dock = DockStyle.Fill;
        Controls.Add(_webView);
        Load += (_, _) => { _ = InitializeAsync(); };
    }

    protected override bool ShowWithoutActivation => true;

    public async Task<ConversionResponse> ConvertAsync(
        string action,
        string pageXml,
        string? selectionXml,
        string? markdown = null,
        string? pageName = null,
        string? baseDir = null)
    {
        if (!_ready.Task.IsCompleted)
        {
            var completed = await Task.WhenAny(_ready.Task, Task.Delay(TimeSpan.FromSeconds(30)));
            if (completed != _ready.Task) throw new TimeoutException("转换页加载超时，请稍后重试");
        }
        await _ready.Task;

        var core = _webView.CoreWebView2
            ?? throw new InvalidOperationException("转换组件尚未就绪，请稍后重试");

        var id = Interlocked.Increment(ref _nextRequestId);
        var pending = new TaskCompletionSource<ConversionResponse>(TaskCreationOptions.RunContinuationsAsynchronously);
        _pending[id] = pending;
        var payload = JsonSerializer.Serialize(new { id, action, pageXml, selectionXml, markdown, pageName, baseDir });
        try
        {
            core.PostWebMessageAsJson(payload);
        }
        catch (Exception ex)
        {
            _pending.TryRemove(id, out _);
            throw new InvalidOperationException($"无法把转换请求发送到转换组件：{ex.Message}", ex);
        }

        using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(120));
        using var registration = timeout.Token.Register(() =>
        {
            if (_pending.TryRemove(id, out var timedOut))
                timedOut.TrySetException(new TimeoutException("转换超时，请重试"));
        });
        return await pending.Task;
    }

    private async Task InitializeAsync()
    {
        try
        {
            var configured = Environment.GetEnvironmentVariable("MARKDOWN_ADDIN_URL");
            string? distDir = null;
            if (string.IsNullOrWhiteSpace(configured)) distDir = ResolveDistDirectory();

            var userData = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "MarkdownAddIn",
                "WebView2");
            Directory.CreateDirectory(userData);
            Connect.Log("ConverterHost creating WebView2 environment");

            await _webView.EnsureCoreWebView2Async(await CoreWebView2Environment.CreateAsync(null, userData));
            var core = _webView.CoreWebView2;
            core.Settings.AreDefaultContextMenusEnabled = false;
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.IsStatusBarEnabled = false;
            core.Settings.IsZoomControlEnabled = false;
            core.WebMessageReceived += OnWebMessageReceived;
            core.NavigationCompleted += OnNavigationCompleted;

            if (!string.IsNullOrWhiteSpace(configured))
            {
                Connect.Log($"ConverterHost navigating MARKDOWN_ADDIN_URL={configured}");
                core.Navigate(configured);
            }
            else
            {
                // file:// 下 ES module 会被 CORS 拦截，用虚拟主机映射本地 dist 目录
                core.SetVirtualHostNameToFolderMapping(
                    VirtualHost,
                    distDir!,
                    CoreWebView2HostResourceAccessKind.Allow);
                var url = $"https://{VirtualHost}/converter.html";
                Connect.Log($"ConverterHost navigating {url} (dist={distDir})");
                core.Navigate(url);
            }
        }
        catch (Exception ex)
        {
            Connect.Log($"ConverterHost init error: {ex}");
            FailPending(ex);
            _ready.TrySetException(ex);
        }
    }

    private void OnNavigationCompleted(object? sender, CoreWebView2NavigationCompletedEventArgs e)
    {
        Connect.Log($"ConverterHost navigation success={e.IsSuccess} status={e.WebErrorStatus}");
        if (e.IsSuccess) return;
        var error = new InvalidOperationException($"转换页加载失败：{e.WebErrorStatus}");
        FailPending(error);
        _ready.TrySetException(error);
    }

    private void OnWebMessageReceived(object? sender, CoreWebView2WebMessageReceivedEventArgs e)
    {
        try
        {
            using var doc = JsonDocument.Parse(e.WebMessageAsJson);
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return;

            if (root.TryGetProperty("type", out var typeElement) && typeElement.GetString() == "ready")
            {
                Connect.Log("ConverterHost page ready");
                _ready.TrySetResult(true);
                return;
            }

            if (!root.TryGetProperty("id", out var idElement) || !idElement.TryGetInt32(out var id)) return;
            if (!_pending.TryRemove(id, out var pending)) return;

            var ok = root.TryGetProperty("ok", out var okElement) && okElement.ValueKind == JsonValueKind.True;
            var changed = root.TryGetProperty("changed", out var changedElement) && changedElement.ValueKind == JsonValueKind.True;
            pending.TrySetResult(new ConversionResponse(
                ok,
                GetString(root, "xml"),
                changed,
                GetString(root, "message") ?? string.Empty,
                GetString(root, "error") ?? string.Empty,
                GetString(root, "markdown")));
        }
        catch (Exception ex)
        {
            Connect.Log($"ConverterHost message error: {ex}");
        }
    }

    private void FailPending(Exception ex)
    {
        foreach (var key in _pending.Keys.ToArray())
        {
            if (_pending.TryRemove(key, out var pending)) pending.TrySetException(ex);
        }
    }

    private static string? GetString(JsonElement root, string name) =>
        root.TryGetProperty(name, out var element) && element.ValueKind == JsonValueKind.String
            ? element.GetString()
            : null;

    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            try
            {
                var core = _webView.CoreWebView2;
                if (core != null)
                {
                    core.WebMessageReceived -= OnWebMessageReceived;
                    core.NavigationCompleted -= OnNavigationCompleted;
                }
            }
            catch
            {
                // WebView2 尚未初始化完成或已释放
            }
            try { _webView.Dispose(); } catch { /* 已释放 */ }
        }
        base.Dispose(disposing);
    }

    private static string ResolveDistDirectory()
    {
        // DllHost 代理进程里 AppContext.BaseDirectory 是宿主目录，必须从加载项程序集位置定位资源
        var location = typeof(ConverterHost).Assembly.Location;
        var baseDir = string.IsNullOrEmpty(location)
            ? AppContext.BaseDirectory
            : Path.GetDirectoryName(location) ?? AppContext.BaseDirectory;

        var dir = new DirectoryInfo(baseDir);
        while (dir != null)
        {
            var candidate = Path.Combine(dir.FullName, "dist");
            if (File.Exists(Path.Combine(candidate, "converter.html"))) return candidate;
            dir = dir.Parent;
        }
        throw new InvalidOperationException("未找到转换页 dist/converter.html，请先运行 npm run build:addin。");
    }
}
