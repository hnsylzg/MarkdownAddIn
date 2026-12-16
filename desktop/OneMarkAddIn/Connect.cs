using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json;

namespace OneMarkAddIn;

/// <summary>
/// OneNote COM add-in entry point. ProgID/CLSID must stay stable so the
/// registration scripts can address it without administrator rights.
/// </summary>
[ComVisible(true)]
[Guid("6B5D8C2E-9A44-4B7F-8C31-3D2E3F4A5B60")]
[ProgId("OneMark.AddIn")]
[ClassInterface(ClassInterfaceType.AutoDispatch)]
public sealed class Connect : IDTExtensibility2, IRibbonExtensibility
{
    private const int TopMostMessageBox = 0x00040000;

    private static readonly object UiLock = new();
    private static int _actionBusy;
    private static Thread? _uiThread;
    private static SynchronizationContext? _uiContext;
    private static OneMarkBridge? _bridge;
    private static ConverterHost? _converter;
    private static int _shutdownStarted;

    private static readonly string LogPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "OneMark",
        "addin.log");

    private static readonly string SettingsPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "OneMark",
        "settings.json");

    private sealed class AddInSettings
    {
        public string? LastImportDirectory { get; set; }
        public string? LastExportDirectory { get; set; }
    }

    static Connect()
    {
        // DllHost 代理进程不会读取 OneMarkAddIn.dll.config 的绑定重定向，
        // 这里按简单名从加载项目录兜底解析 System.Text.Json 等依赖的较新版本。
        AppDomain.CurrentDomain.AssemblyResolve += ResolveDependency;
        Log("Connect loaded");
    }

    private static Assembly? ResolveDependency(object? sender, ResolveEventArgs args)
    {
        try
        {
            var name = new AssemblyName(args.Name).Name;
            if (string.IsNullOrEmpty(name)) return null;
            var location = typeof(Connect).Assembly.Location;
            var baseDir = string.IsNullOrEmpty(location) ? null : Path.GetDirectoryName(location);
            if (string.IsNullOrEmpty(baseDir)) return null;
            var candidate = Path.Combine(baseDir!, name + ".dll");
            if (!File.Exists(candidate)) return null;
            Log($"AssemblyResolve fallback: {args.Name} -> {candidate}");
            return Assembly.LoadFrom(candidate);
        }
        catch (Exception ex)
        {
            Log($"AssemblyResolve error: {ex.Message}");
            return null;
        }
    }

    public Connect()
    {
        Log("Connect ctor");
    }

    internal static void Log(string message)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(LogPath)!);
            File.AppendAllText(LogPath, $"{DateTime.Now:HH:mm:ss.fff} {message}{Environment.NewLine}");
        }
        catch
        {
            // Logging must never break add-in loading.
        }
    }

    public string GetCustomUI(string RibbonID)
    {
        Log($"GetCustomUI({RibbonID})");
        // OneNote passes "Microsoft.OneNote"; the same XML works for all hosts.
        using var stream = typeof(Connect).Assembly.GetManifestResourceStream("OneMarkAddIn.ribbon.xml")
            ?? throw new InvalidOperationException("加载项程序集里没有嵌入 ribbon.xml");
        using var reader = new StreamReader(stream, Encoding.UTF8);
        return reader.ReadToEnd();
    }

    public void OnConnection(
        [MarshalAs(UnmanagedType.IDispatch)] object application,
        int connectMode,
        [MarshalAs(UnmanagedType.IDispatch)] object addInInst,
        ref Array custom)
    {
        Log($"OnConnection mode={connectMode} appType={application?.GetType().FullName ?? "null"} pid={System.Diagnostics.Process.GetCurrentProcess().Id} proc={System.Diagnostics.Process.GetCurrentProcess().ProcessName}");
        Interlocked.Exchange(ref _shutdownStarted, 0);
        // Bridge and hidden converter host are created lazily on first ribbon click.
        // 不持有宿主传入的 Application 引用；同时立即释放 RCW，避免 DllHost 里的代理引用
        // 拖住 OneNote 进程退出（等 GC 才释放可能延迟数十秒）。
        ReleaseComArgument(application);
        ReleaseComArgument(addInInst);
    }

    private static void ReleaseComArgument(object? value)
    {
        if (value == null) return;
        try
        {
            if (Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
        }
        catch (Exception ex)
        {
            Log($"OnConnection release warning: {ex.Message}");
        }
    }

    public void OnDisconnection(int removeMode, ref Array custom)
    {
        Log($"OnDisconnection mode={removeMode}");
        Shutdown();
    }

    public void OnAddInsUpdate(ref Array custom) { }

    public void OnStartupComplete(ref Array custom) => Log("OnStartupComplete");

    public void OnBeginShutdown(ref Array custom)
    {
        Log("OnBeginShutdown");
        Shutdown();
    }

    public string ProbeOneNote()
    {
        var sb = new StringBuilder();
        sb.AppendLine($"thread={Thread.CurrentThread.ManagedThreadId} apt={Thread.CurrentThread.GetApartmentState()} sync={SynchronizationContext.Current?.GetType().Name ?? "null"}");
        try
        {
            var bridge = new OneMarkBridge();
            sb.AppendLine("bridge ok");
            sb.AppendLine(bridge.GetActivePageForConversion(false));
        }
        catch (Exception ex)
        {
            sb.AppendLine($"error={ex}");
            sb.AppendLine(OneMarkBridge.LastErrorDetail);
        }
        return sb.ToString();
    }

    // Ribbon onAction callbacks. Names must match ribbon.xml.
    // OneNote 传入的 control 是 IRibbonControl 的 COM RCW；不显式释放会随老年代 GC 才回收，
    // 期间 DllHost 继续持有 OneNote 对象引用，拖住 ONENOTE.EXE 退出。
    public void RenderAll(object control)
    {
        ReleaseComArgument(control);
        Log("RenderAll called");
        StartAction("renderAll");
    }

    public void RestoreAll(object control)
    {
        ReleaseComArgument(control);
        Log("RestoreAll called");
        StartAction("restoreAll");
    }

    public void RenderSelection(object control)
    {
        ReleaseComArgument(control);
        Log("RenderSelection called");
        StartAction("renderSelection");
    }

    public void RestoreSelection(object control)
    {
        ReleaseComArgument(control);
        Log("RestoreSelection called");
        StartAction("restoreSelection");
    }

    public void ImportMarkdown(object control)
    {
        ReleaseComArgument(control);
        Log("ImportMarkdown called");
        StartAction("importMarkdown");
    }

    public void ExportMarkdown(object control)
    {
        ReleaseComArgument(control);
        Log("ExportMarkdown called");
        StartAction("exportMarkdown");
    }

    /// <summary>
    /// OneNote invokes the add-in inside a DllHost surrogate whose COM callback
    /// thread has no WinForms/STA setup. Run WinForms + WebView2 on a dedicated STA
    /// UI thread with its own message loop; the host window stays off-screen.
    /// </summary>
    private static void EnsureUiThread()
    {
        if (_uiThread != null && _uiThread.IsAlive && _uiContext != null) return;

        lock (UiLock)
        {
            if (_uiThread != null && _uiThread.IsAlive && _uiContext != null) return;

            using var ready = new ManualResetEventSlim(false);
            var thread = new Thread(() =>
            {
                try
                {
                    Application.OleRequired();
                    var context = new WindowsFormsSynchronizationContext();
                    SynchronizationContext.SetSynchronizationContext(context);
                    _uiContext = context;
                    ready.Set();
                    Application.Run();
                }
                catch (Exception ex)
                {
                    Log($"UI thread error: {ex}");
                    ready.Set();
                }
            })
            {
                IsBackground = true,
                Name = "OneMark UI",
            };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            ready.Wait(10000);
            if (_uiContext == null)
                throw new InvalidOperationException("无法启动 Markdown 界面消息循环");
            _uiThread = thread;
        }
    }

    private static void StartAction(string action)
    {
        if (Interlocked.CompareExchange(ref _actionBusy, 1, 0) != 0)
        {
            Log($"Action {action} skipped: busy");
            ShowMessage("Markdown 正在执行上一个操作，请稍候。", MessageBoxIcon.Information);
            return;
        }
        try
        {
            EnsureUiThread();
            _uiContext!.Post(async _ =>
            {
                try
                {
                    await RunActionAsync(action);
                }
                catch (Exception ex)
                {
                    Log($"Action {action} error: {ex}");
                    if (!string.IsNullOrEmpty(OneMarkBridge.LastErrorDetail))
                        Log($"Action {action} detail: {OneMarkBridge.LastErrorDetail}");
                    ShowMessage(ex.Message, MessageBoxIcon.Error);
                }
                finally
                {
                    Interlocked.Exchange(ref _actionBusy, 0);
                    ReleasePendingComObjects();
                }
            }, null);
        }
        catch (Exception ex)
        {
            Interlocked.Exchange(ref _actionBusy, 0);
            Log($"StartAction {action} error: {ex}");
            ShowMessage(ex.Message, MessageBoxIcon.Error);
        }
    }

    private static async Task RunActionAsync(string action)
    {
        EnsureUiThread();
        Log($"RunAction {action} thread={Thread.CurrentThread.ManagedThreadId} apt={Thread.CurrentThread.GetApartmentState()} sync={SynchronizationContext.Current?.GetType().Name ?? "null"}");

        string? importedMarkdown = null;
        string? importTitle = null;
        if (action == "importMarkdown")
        {
            var importPath = PickImportFile();
            if (string.IsNullOrWhiteSpace(importPath))
            {
                Log("Action importMarkdown canceled");
                return;
            }
            using var reader = new StreamReader(importPath, Encoding.UTF8, true);
            importedMarkdown = reader.ReadToEnd();
            importTitle = ImportPageTitle(importPath!);
            Log($"Action importMarkdown file={importPath} title={importTitle} chars={importedMarkdown.Length}");
        }

        var bridge = _bridge ??= new OneMarkBridge();
        var includeSelection = action == "renderSelection" || action == "restoreSelection";
        var snapshot = ParseSnapshot(bridge.GetActivePageForConversion(includeSelection));
        if (includeSelection && string.IsNullOrWhiteSpace(snapshot.SelectionXml))
            throw new InvalidOperationException(snapshot.SelectionError ?? "请先在 OneNote 中选中要转换的内容");

        var converter = EnsureConverterHost();
        var response = await converter.ConvertAsync(
            action,
            snapshot.PageXml,
            snapshot.SelectionXml,
            importedMarkdown,
            action == "importMarkdown" ? importTitle : null);
        if (!response.Ok) throw new InvalidOperationException(string.IsNullOrWhiteSpace(response.Error) ? "转换失败" : response.Error);

        if (action == "exportMarkdown")
        {
            if (response.Markdown == null) throw new InvalidOperationException("当前页面没有可导出的 Markdown 内容");
            var exportPath = PickExportFile(SafeFileName(snapshot.Name));
            if (string.IsNullOrWhiteSpace(exportPath))
            {
                Log("Action exportMarkdown canceled");
                return;
            }
            File.WriteAllText(exportPath, response.Markdown, new UTF8Encoding(false));
            Log($"Action exportMarkdown done: {exportPath} chars={response.Markdown.Length}");
            return;
        }

        if (!response.Changed || string.IsNullOrWhiteSpace(response.Xml))
        {
            Log($"Action {action} no changes: {response.Message}");
            return;
        }

        if (action == "importMarkdown")
        {
            if (string.IsNullOrWhiteSpace(importTitle))
                throw new InvalidOperationException("无法从导入文件名生成页面标题");
            // 导入不会改写当前页：先在当前分节新建页面，再把仅含新内容的 XML 写入新页
            var created = ParseSnapshot(bridge.CreatePage(importTitle!, snapshot.SectionId), requireXml: false);
            if (string.IsNullOrWhiteSpace(created.PageId))
                throw new InvalidOperationException("OneNote 没有返回新页面 ID");
            ParseSnapshot(bridge.WritePage(created.PageId, response.Xml!));
            Log($"Action importMarkdown created page id={created.PageId} title={importTitle} chars={response.Xml!.Length}");
            Log($"Action importMarkdown done: {response.Message}");
            return;
        }

        // 写回失败时 Bridge 返回 { "error": "..." }，ParseSnapshot 会抛出其中文说明
        ParseSnapshot(bridge.UpdateActivePage(response.Xml!));
        Log($"Action {action} done: {response.Message}");
    }

    [DllImport("user32.dll")]
    private static extern IntPtr GetForegroundWindow();

    private sealed class ForegroundWindowOwner : IWin32Window
    {
        public ForegroundWindowOwner(IntPtr handle) { Handle = handle; }
        public IntPtr Handle { get; }
    }

    private static DialogResult ShowFileDialog(FileDialog dialog)
    {
        var owner = GetForegroundWindow();
        return owner != IntPtr.Zero ? dialog.ShowDialog(new ForegroundWindowOwner(owner)) : dialog.ShowDialog();
    }

    private sealed class AddInSettingsStore
    {
        public static AddInSettings Load()
        {
            try
            {
                if (File.Exists(SettingsPath))
                {
                    var settings = JsonSerializer.Deserialize<AddInSettings>(File.ReadAllText(SettingsPath, Encoding.UTF8));
                    if (settings != null) return settings;
                }
            }
            catch (Exception ex)
            {
                Log($"Load settings warning: {ex.Message}");
            }
            return new AddInSettings();
        }

        public static void Save(AddInSettings settings)
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(SettingsPath)!);
                var json = JsonSerializer.Serialize(settings, new JsonSerializerOptions { WriteIndented = true });
                File.WriteAllText(SettingsPath, json, new UTF8Encoding(false));
            }
            catch (Exception ex)
            {
                Log($"Save settings warning: {ex.Message}");
            }
        }
    }

    private static string ResolveInitialDirectory(string? preferred, string? fallback = null)
    {
        if (!string.IsNullOrWhiteSpace(preferred) && Directory.Exists(preferred)) return preferred!;
        if (!string.IsNullOrWhiteSpace(fallback) && Directory.Exists(fallback)) return fallback!;
        return Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
    }

    private static string? PickImportFile()
    {
        var settings = AddInSettingsStore.Load();
        using var dialog = new OpenFileDialog
        {
            Title = "导入 Markdown",
            Filter = "Markdown 文件 (*.md;*.markdown)|*.md;*.markdown|所有文件 (*.*)|*.*",
            CheckFileExists = true,
            Multiselect = false,
            RestoreDirectory = true,
        };
        var initialDir = ResolveInitialDirectory(settings.LastImportDirectory, settings.LastExportDirectory);
        if (!string.IsNullOrWhiteSpace(initialDir)) dialog.InitialDirectory = initialDir;
        if (ShowFileDialog(dialog) != DialogResult.OK) return null;
        var directory = Path.GetDirectoryName(dialog.FileName);
        if (!string.IsNullOrWhiteSpace(directory) && Directory.Exists(directory)
            && !string.Equals(directory, settings.LastImportDirectory, StringComparison.OrdinalIgnoreCase))
        {
            settings.LastImportDirectory = directory;
            AddInSettingsStore.Save(settings);
        }
        return dialog.FileName;
    }

    private static string? PickExportFile(string suggestedName)
    {
        var settings = AddInSettingsStore.Load();
        using var dialog = new SaveFileDialog
        {
            Title = "导出 Markdown",
            Filter = "Markdown 文件 (*.md)|*.md|所有文件 (*.*)|*.*",
            DefaultExt = "md",
            AddExtension = true,
            OverwritePrompt = true,
            RestoreDirectory = true,
            FileName = suggestedName + ".md",
        };
        var initialDir = ResolveInitialDirectory(settings.LastExportDirectory, settings.LastImportDirectory);
        if (!string.IsNullOrWhiteSpace(initialDir)) dialog.InitialDirectory = initialDir;
        if (ShowFileDialog(dialog) != DialogResult.OK) return null;
        var directory = Path.GetDirectoryName(dialog.FileName);
        if (!string.IsNullOrWhiteSpace(directory) && Directory.Exists(directory)
            && !string.Equals(directory, settings.LastExportDirectory, StringComparison.OrdinalIgnoreCase))
        {
            settings.LastExportDirectory = directory;
            AddInSettingsStore.Save(settings);
        }
        return dialog.FileName;
    }

    private static string SafeFileName(string? name)
    {
        var result = string.IsNullOrWhiteSpace(name) ? "Markdown" : name!.Trim();
        foreach (var invalid in Path.GetInvalidFileNameChars()) result = result.Replace(invalid, '_');
        result = result.Trim().TrimEnd('.');
        return string.IsNullOrWhiteSpace(result) ? "Markdown" : result;
    }

    private static string ImportPageTitle(string path)
    {
        var title = Path.GetFileNameWithoutExtension(path);
        return string.IsNullOrWhiteSpace(title) ? "Markdown" : title!.Trim();
    }

    private static ConverterHost EnsureConverterHost()
    {
        if (_converter != null && !_converter.IsDisposed) return _converter;
        var converter = new ConverterHost();
        converter.FormClosed += (_, _) =>
        {
            if (ReferenceEquals(_converter, converter)) _converter = null;
        };
        _converter = converter;
        // 屏幕外显示是 WebView2 初始化所必需的，但窗口不可见、不进入任务栏、不激活焦点
        converter.Show();
        return converter;
    }

    private static void ShowMessage(string message, MessageBoxIcon icon)
    {
        try
        {
            MessageBox.Show(
                message,
                "Markdown",
                MessageBoxButtons.OK,
                icon,
                MessageBoxDefaultButton.Button1,
                (MessageBoxOptions)TopMostMessageBox);
        }
        catch (Exception ex)
        {
            Log($"ShowMessage failed: {ex.Message}");
        }
    }

    private sealed class PageSnapshot
    {
        public string PageId { get; set; } = string.Empty;
        public string SectionId { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string PageXml { get; set; } = string.Empty;
        public string? SelectionXml { get; set; }
        public string? SelectionError { get; set; }
    }

    private static PageSnapshot ParseSnapshot(string json, bool requireXml = true)
    {
        using var doc = JsonDocument.Parse(json);
        var root = doc.RootElement;
        if (root.ValueKind == JsonValueKind.Object && root.TryGetProperty("error", out var error))
            throw new InvalidOperationException(error.GetString() ?? "OneNote 操作失败");

        var xml = root.TryGetProperty("xml", out var xmlElement) && xmlElement.ValueKind == JsonValueKind.String
            ? xmlElement.GetString()
            : null;
        if (requireXml && string.IsNullOrWhiteSpace(xml)) throw new InvalidOperationException("OneNote 没有返回页面内容");

        var snapshot = new PageSnapshot { PageXml = xml ?? string.Empty };
        if (root.TryGetProperty("pageId", out var pageIdElement) && pageIdElement.ValueKind == JsonValueKind.String)
            snapshot.PageId = pageIdElement.GetString() ?? string.Empty;
        if (root.TryGetProperty("sectionId", out var sectionIdElement) && sectionIdElement.ValueKind == JsonValueKind.String)
            snapshot.SectionId = sectionIdElement.GetString() ?? string.Empty;
        if (root.TryGetProperty("name", out var nameElement) && nameElement.ValueKind == JsonValueKind.String)
            snapshot.Name = nameElement.GetString() ?? string.Empty;
        if (root.TryGetProperty("selectionXml", out var selection) && selection.ValueKind == JsonValueKind.String)
            snapshot.SelectionXml = selection.GetString();
        if (root.TryGetProperty("selectionError", out var selectionError) && selectionError.ValueKind == JsonValueKind.String)
            snapshot.SelectionError = selectionError.GetString();
        return snapshot;
    }

    private static void Shutdown()
    {
        if (Interlocked.Exchange(ref _shutdownStarted, 1) != 0)
        {
            Log("Shutdown already started");
            return;
        }
        var context = Interlocked.Exchange(ref _uiContext, null);
        var uiThread = Interlocked.Exchange(ref _uiThread, null);
        if (context == null || uiThread == null || !uiThread.IsAlive)
        {
            ShutdownCore();
            return;
        }
        if (Thread.CurrentThread == uiThread)
        {
            ShutdownCore();
            Application.ExitThread();
            return;
        }

        // 不能在这里等待 UI 线程：OnBeginShutdown/OnDisconnection 运行在 OneNote 的退出回调线程上，
        // WebView2 释放偶尔会阻塞；改成投递到后台 UI 线程后立即返回，避免卡住 OneNote 退出。
        Log("Shutdown scheduled");
        try
        {
            context.Post(_ =>
            {
                try
                {
                    ShutdownCore();
                }
                catch (Exception ex)
                {
                    Log($"Shutdown core error: {ex}");
                }
                finally
                {
                    ReleasePendingComObjects();
                    Application.ExitThread();
                }
            }, null);
        }
        catch (Exception ex)
        {
            Log($"Shutdown error: {ex}");
            ShutdownCore();
            return;
        }
        // 当前回调线程（DllHost 主公寓）里残留的 RCW 在这里同步释放，不依赖 UI 线程
        ReleasePendingComObjects();
        Log("Shutdown returned");
    }

    private static void ShutdownCore()
    {
        var converter = _converter;
        _converter = null;
        if (converter != null)
        {
            Log("ConverterHost shutdown begin");
            try { if (!converter.IsDisposed) converter.Close(); } catch (Exception ex) { Log($"ConverterHost close warning: {ex.Message}"); }
            try { if (!converter.IsDisposed) converter.Dispose(); } catch (Exception ex) { Log($"ConverterHost dispose warning: {ex.Message}"); }
            Log("ConverterHost shutdown end");
        }
        var bridge = _bridge;
        _bridge = null;
        try { bridge?.Release(); } catch { /* 已释放 */ }
        ReleasePendingComObjects();
    }

    /// <summary>
    /// 强制回收当前公寓中可能残留的 COM RCW（功能区参数、桥接调用的代理等），
    /// 避免 DllHost 继续持有 OneNote 对象引用导致关闭窗口后 ONENOTE.EXE 滞留后台。
    /// </summary>
    private static void ReleasePendingComObjects()
    {
        try
        {
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            Marshal.CleanupUnusedObjectsInCurrentContext();
        }
        catch (Exception ex)
        {
            Log($"COM cleanup warning: {ex.Message}");
        }
    }
}
