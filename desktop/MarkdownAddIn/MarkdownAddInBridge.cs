using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Xml;
using System.Xml.Linq;
using OneNote = Microsoft.Office.Interop.OneNote;

namespace MarkdownAddIn;

/// <summary>
/// WebView2 注入对象：前端通过 window.chrome.webview.hostObjects.markdownAddInBridge 调用。
/// 每个方法都返回 JSON 字符串：成功返回页面/列表，失败返回 { "error": "中文说明" }，
/// 与 src/host/onenoteHost.ts 的 decode() 约定一致。
///
/// OneNote 采用强类型 PIA（Microsoft.Office.Interop.OneNote 15）调用：
/// - C# dynamic 与无类型反射 InvokeMember 都无法可靠回填 OneNote 方法的 out 参数；
/// - 每次操作新建 Application 并在 finally 中释放，不缓存跨调用的 COM 代理，
///   避免 OneNote 退出时被加载项持有引用，并按 RPC_E_SERVERCALL_RETRYLATER 重试。
/// </summary>
[ComVisible(true)]
[Guid("9D3A2C41-6F7B-4E58-9A10-2B3C4D5E6F70")]
[ClassInterface(ClassInterfaceType.AutoDual)]
public sealed class MarkdownAddInBridge
{
    private const string DefaultPageName = "Markdown 回写测试";
    private const int RpcCallRejected = unchecked((int)0x80010001);
    private const int RpcServerCallRetryLater = unchecked((int)0x8001010A);
    private const int MaxAttempts = 3;

    private readonly object _sync = new();

    /// <summary>当前活动页面 XML；selectionOnly 时优先返回包含选区标记的内容。</summary>
    public string GetActivePageXml(bool selectionOnly = false) => Invoke("读取当前活动页", () =>
    {
        lock (_sync)
        {
            return WithApplication(app =>
            {
                var (pageId, _) = GetActiveContext(app);
                Require(pageId, "当前没有活动页面，请先在 OneNote 中打开并选中一页");
                var full = GetPageXml(app, pageId, OneNote.PageInfo.piBasic);
                var name = PageName(full) ?? "当前页面";
                if (!selectionOnly) return PageJson(pageId, name, full, Modified(full));

                try
                {
                    var selection = GetPageXml(app, pageId, OneNote.PageInfo.piSelection);
                    if (HasRealSelection(selection))
                        return PageJson(pageId, name, selection, Modified(full));
                }
                catch (Exception ex) when (!ShouldRetry(ex))
                {
                    // 没有选区或选区不可导出时退回整页
                }
                return PageJson(pageId, name, full, Modified(full));
            });
        }
    });

    /// <summary>
    /// 读取转换所需的当前页快照；includeSelection 时同时读取当前选区 XML。
    /// 一次读取在同一锁内完成，避免页面与选区来自不同时刻。
    /// </summary>
    public string GetActivePageForConversion(bool includeSelection) => Invoke("读取当前页面与选区", () =>
    {
        lock (_sync)
        {
            return WithApplication(app =>
            {
                var (pageId, sectionId) = GetActiveContext(app);
                Require(pageId, "当前没有活动页面，请先在 OneNote 中打开并选中一页");
                var full = GetPageXml(app, pageId, OneNote.PageInfo.piBasic);
                string? selection = null;
                string? selectionError = null;
                if (includeSelection)
                {
                    try
                    {
                        // piSelection 返回整页 XML 并附带 selected="none|partial|all" 选区标记
                        var candidate = GetPageXml(app, pageId, OneNote.PageInfo.piSelection);
                        if (HasRealSelection(candidate)) selection = candidate;
                        else selectionError = "当前没有选中内容，请先在 OneNote 中选中要转换的内容";
                    }
                    catch (Exception ex) when (!ShouldRetry(ex))
                    {
                        selectionError = "当前没有可读取的选区，请先在 OneNote 中选中要转换的内容";
                    }
                }
                return JsonSerializer.Serialize(new
                {
                    pageId,
                    sectionId,
                    name = PageName(full) ?? "当前页面",
                    xml = full,
                    lastModifiedTime = Modified(full),
                    selectionXml = selection,
                    selectionError,
                });
            });
        }
    });

    /// <summary>导入 Markdown 用：读取当前活动分节；该分节可能还没有任何页面。</summary>
    public string GetImportTargetSection() => Invoke("读取当前分节", () =>
    {
        lock (_sync)
        {
            return WithApplication(app =>
            {
                var (_, sectionId) = GetActiveContext(app);
                if (string.IsNullOrWhiteSpace(sectionId)) sectionId = ResolveSectionId(app);
                Require(sectionId, "找不到可用的 OneNote 分节，请先打开一个笔记本");
                return JsonSerializer.Serialize(new { sectionId });
            });
        }
    });

    /// <summary>在 OneNote 中切换到指定页面。</summary>
    public string NavigateToPage(string pageId) => Invoke("切换到页面", () =>
    {
        lock (_sync)
        {
            return WithApplication(app =>
            {
                Require(pageId, "缺少要切换到的页面 ID");
                app.NavigateTo(pageId);
                return JsonSerializer.Serialize(new { pageId });
            });
        }
    });

    /// <summary>用完整页面 XML 原地更新当前活动页面（objectID 匹配由前端生成）。</summary>
    public string UpdateActivePage(string xml) => Invoke("原地更新当前活动页", () =>
    {
        lock (_sync)
        {
            return WithApplication(app =>
            {
                var (activeId, _) = GetActiveContext(app);
                Require(activeId, "当前没有活动页面，无法原地更新");
                var payload = WithPageId(xml, activeId);
                EnsureNotStale(app, payload, activeId);
                UpdatePageContent(app, payload);
                var readback = GetPageXml(app, activeId, OneNote.PageInfo.piBasic);
                return PageJson(activeId, PageName(readback) ?? "当前页面", readback, Modified(readback));
            });
        }
    });

    /// <summary>在活动页所在分节创建新页面，供一次性渲染测试。</summary>
    public string CreateTestPage(string name) => Invoke("创建新测试页", () =>
    {
        lock (_sync)
        {
            return WithApplication(app =>
            {
                var (_, sectionId) = GetActiveContext(app);
                return CreatePageCore(app, name, sectionId);
            });
        }
    });

    // 以下四个方法与 src/host/onenoteHost.ts 的 WebView2Host 契约保持一致

    public string ListPages(int limit = 20) => Invoke("列出页面", () =>
    {
        lock (_sync)
        {
            return WithApplication(app =>
            {
                var effective = limit <= 0 ? 20 : Math.Min(limit, 200);
                var hierarchyXml = GetHierarchyXml(app);
                var pages = XDocument.Parse(hierarchyXml)
                    .Descendants()
                    .Where(e => e.Name.LocalName == "Page")
                    .Select(e => new
                    {
                        pageId = (string?)e.Attribute("ID") ?? string.Empty,
                        name = (string?)e.Attribute("name") ?? string.Empty,
                        lastModifiedTime = (string?)e.Attribute("lastModifiedTime")
                    })
                    .Where(p => p.pageId.Length > 0)
                    .OrderByDescending(p => p.lastModifiedTime, StringComparer.Ordinal)
                    .Take(effective)
                    .ToArray();
                return JsonSerializer.Serialize(new { pages });
            });
        }
    });

    public string ReadPage(string pageId) => string.IsNullOrWhiteSpace(pageId)
        ? GetActivePageXml(false)
        : Invoke("读取页面", () =>
        {
            lock (_sync)
            {
                return WithApplication(app =>
                {
                    var xml = GetPageXml(app, pageId, OneNote.PageInfo.piBasic);
                    return PageJson(pageId, PageName(xml) ?? string.Empty, xml, Modified(xml));
                });
            }
        });

    public string CreatePage(string name, string sectionId = "") => Invoke("创建页面", () =>
    {
        lock (_sync)
        {
            return WithApplication(app =>
            {
                return CreatePageCore(app, name, string.IsNullOrWhiteSpace(sectionId) ? ResolveSectionId(app) : sectionId);
            });
        }
    });

    public string WritePage(string pageId, string xml) => Invoke("写入页面", () =>
    {
        lock (_sync)
        {
            return WithApplication(app =>
            {
                var target = Require(string.IsNullOrWhiteSpace(pageId) ? PageId(xml) : pageId, "缺少 pageId，且 XML 中没有 Page/@ID");
                var payload = WithPageId(xml, target);
                EnsureNotStale(app, payload, target);
                UpdatePageContent(app, payload);
                var readback = GetPageXml(app, target, OneNote.PageInfo.piBasic);
                return PageJson(target, PageName(readback) ?? string.Empty, readback, Modified(readback));
            });
        }
    });

    private const string TocPlaceholderPrefix = "https://markdownaddin.invalid/toc/";
    private const string ImageSrcMeta = "markdownaddin-image-src";
    private const double ImageMaxWidthPt = 520.0;
    private const double ImagePxToPt = 0.75;

    /// <summary>
    /// 把 Markdown 图片节点中的本地路径解析为内嵌在 OneNote 页面里的 PNG 数据。
    /// 相对路径按传入的 baseDir（导入文件目录）或页面 Meta `omk-cwd` 解析。
    /// </summary>
    public string ResolveImages(string pageId, string baseDir = "") => Invoke("解析图片", () =>
    {
        lock (_sync)
        {
            return WithApplication(app => ResolveImagesCore(app, pageId, baseDir));
        }
    });

    private static string ResolveImagesCore(OneNote.IApplication app, string pageId, string baseDir)
    {
        var target = Require(pageId, "缺少页面 ID");
        var xml = GetPageXml(app, target, OneNote.PageInfo.piBasic);
        var doc = ParseXml(xml, "页面 XML");
        var root = doc.Root ?? throw new InvalidOperationException("页面 XML 缺少根节点");
        var ns = root.Name.Namespace;
        var entries = doc.Descendants(ns + "OE")
            .Select(oe => new { Element = oe, Src = MetaContent(oe, ns, ImageSrcMeta) })
            .Where(item => !string.IsNullOrWhiteSpace(item.Src))
            .ToList();
        if (entries.Count == 0)
            return PageJson(target, PageName(xml) ?? string.Empty, xml, Modified(xml));

        var effectiveBase = string.IsNullOrWhiteSpace(baseDir)
            ? MetaContent(root, ns, "omk-cwd") ?? string.Empty
            : baseDir;
        var changed = false;
        foreach (var item in entries)
        {
            var entry = item.Element;
            var src = item.Src!.Trim();
            if (src.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                src.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
                src.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
                continue;
            var path = ResolveImagePath(src, effectiveBase);
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) continue;
            try
            {
                using var image = Image.FromFile(path!);
                var naturalWidth = Math.Max(1, image.Width) * ImagePxToPt;
                var naturalHeight = Math.Max(1, image.Height) * ImagePxToPt;
                var scale = Math.Min(1.0, ImageMaxWidthPt / naturalWidth);
                var width = Math.Max(1.0, Math.Round(naturalWidth * scale * 10.0) / 10.0);
                var height = Math.Max(1.0, Math.Round(naturalHeight * scale * 10.0) / 10.0);
                string base64;
                using (var stream = new MemoryStream())
                {
                    image.Save(stream, ImageFormat.Png);
                    base64 = Convert.ToBase64String(stream.ToArray());
                }

                var imageNode = entry.Element(ns + "Image");
                if (imageNode == null)
                {
                    imageNode = new XElement(ns + "Image");
                    entry.Add(imageNode);
                }
                imageNode.SetAttributeValue("format", "png");
                imageNode.RemoveNodes();
                imageNode.Add(new XElement(ns + "Size",
                    new XAttribute("width", width.ToString("0.###", CultureInfo.InvariantCulture)),
                    new XAttribute("height", height.ToString("0.###", CultureInfo.InvariantCulture)),
                    new XAttribute("isSetByUser", "true")));
                imageNode.Add(new XElement(ns + "Data", base64));
                entry.Elements(ns + "Meta")
                    .FirstOrDefault(m => (string?)m.Attribute("name") == ImageSrcMeta)
                    ?.Remove();
                changed = true;
            }
            catch
            {
                // 单张图片损坏或无法读取时跳过，不影响其他内容和整页导入
            }
        }

        if (!changed)
            return PageJson(target, PageName(xml) ?? string.Empty, xml, Modified(xml));
        UpdatePageContent(app, doc.ToString(SaveOptions.DisableFormatting));
        var readback = GetPageXml(app, target, OneNote.PageInfo.piBasic);
        return PageJson(target, PageName(readback) ?? string.Empty, readback, Modified(readback));
    }

    private static string? ResolveImagePath(string src, string baseDir)
    {
        var value = src.Trim();
        if (value.StartsWith("file://", StringComparison.OrdinalIgnoreCase))
        {
            try { value = new Uri(value).LocalPath; }
            catch { return null; }
        }
        value = Uri.UnescapeDataString(value);
        if (Path.IsPathRooted(value)) return Path.GetFullPath(value);
        if (string.IsNullOrWhiteSpace(baseDir)) return null;
        return Path.GetFullPath(Path.Combine(baseDir, value.Replace('/', Path.DirectorySeparatorChar)));
    }

    /// <summary>
    /// 写回后把 [toc] 目录条目中的占位链接替换为 OneNote 页内链接。
    /// 标题对象 ID 由 OneNote 在首次写入后分配，再通过 GetHyperlinkToObject 取真实链接。
    /// </summary>
    public string ResolveTocLinks(string pageId) => Invoke("解析目录链接", () =>
    {
        lock (_sync)
        {
            return WithApplication(app => ResolveTocLinksCore(app, pageId));
        }
    });

    private static string ResolveTocLinksCore(OneNote.IApplication app, string pageId)
    {
        var target = Require(pageId, "缺少页面 ID");
        var xml = GetPageXml(app, target, OneNote.PageInfo.piBasic);
        var doc = ParseXml(xml, "页面 XML");
        var ns = doc.Root?.Name.Namespace ?? XNamespace.None;
        var entries = doc.Descendants(ns + "OE")
            .Select(oe => new { Element = oe, Source = MetaContent(oe, ns, "omk-source") })
            .Where(entry =>
                entry.Source != null &&
                entry.Source.StartsWith("[", StringComparison.Ordinal) &&
                entry.Source.IndexOf(TocPlaceholderPrefix, StringComparison.Ordinal) >= 0)
            .ToList();
        if (entries.Count == 0)
            return PageJson(target, PageName(xml) ?? string.Empty, xml, Modified(xml));

        var headings = doc.Descendants(ns + "OE")
            .Where(oe =>
            {
                var type = MetaContent(oe, ns, "omk-type");
                return type != null && type.StartsWith("heading-", StringComparison.Ordinal);
            })
            .ToList();

        var changed = false;
        foreach (var entryInfo in entries)
        {
            var entry = entryInfo.Element;
            var source = entryInfo.Source ?? string.Empty;
            var open = source.IndexOf("](", StringComparison.Ordinal);
            if (open < 1 || !source.EndsWith(")", StringComparison.Ordinal)) continue;
            var text = source.Substring(1, open - 1);
            var placeholder = source.Substring(open + 2, source.Length - open - 3);
            if (!placeholder.StartsWith(TocPlaceholderPrefix, StringComparison.Ordinal)) continue;
            if (!int.TryParse(placeholder.Substring(TocPlaceholderPrefix.Length), out var index) ||
                index < 0 || index >= headings.Count)
                continue;
            var objectId = headings[index].Attribute("objectID")?.Value;
            if (string.IsNullOrWhiteSpace(objectId)) continue;
            var hyperlink = string.Empty;
            app.GetHyperlinkToObject(target, objectId!, out hyperlink);
            if (string.IsNullOrWhiteSpace(hyperlink)) continue;

            var sourceMeta = entry.Elements(ns + "Meta")
                .FirstOrDefault(m => (string?)m.Attribute("name") == "omk-source");
            sourceMeta?.SetAttributeValue("content", $"[{text}]({hyperlink})");
            var textNode = entry.Element(ns + "T");
            if (textNode != null)
            {
                var escapedLink = EscapeTocHtml(hyperlink);
                var escapedText = EscapeTocHtml(text);
                textNode.RemoveNodes();
                textNode.Add(new XCData($"<a href=\"{escapedLink}\"><span style='font-family:\"Microsoft YaHei\"' lang=x-none>{escapedText}</span></a>"));
            }
            changed = true;
        }

        if (!changed)
            return PageJson(target, PageName(xml) ?? string.Empty, xml, Modified(xml));

        UpdatePageContent(app, doc.ToString(SaveOptions.DisableFormatting));
        var readback = GetPageXml(app, target, OneNote.PageInfo.piBasic);
        return PageJson(target, PageName(readback) ?? string.Empty, readback, Modified(readback));
    }

    private static string? MetaContent(XElement oe, XNamespace ns, string name) =>
        oe.Elements(ns + "Meta")
            .FirstOrDefault(m => (string?)m.Attribute("name") == name)
            ?.Attribute("content")?.Value;

    private static string EscapeTocHtml(string value) =>
        value.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");

    /// <summary>保留该接口以兼容旧调用方；当前每次操作都会自行释放 COM 实例。</summary>
    public void Release()
    {
    }

    private static T WithApplication<T>(Func<OneNote.IApplication, T> body)
    {
        Exception? lastError = null;
        for (var attempt = 1; attempt <= MaxAttempts; attempt++)
        {
            OneNote.IApplication? app = null;
            try
            {
                app = new OneNote.Application();
                return body(app);
            }
            catch (COMException ex) when (ShouldRetry(ex) && attempt < MaxAttempts)
            {
                lastError = ex;
            }
            catch (InvalidComObjectException ex) when (attempt < MaxAttempts)
            {
                lastError = ex;
            }
            finally
            {
                ReleaseCom(app);
            }
            Thread.Sleep(250 * attempt);
        }
        throw lastError ?? new InvalidOperationException("无法连接 OneNote 桌面客户端");
    }

    private static bool ShouldRetry(Exception ex) =>
        ex is InvalidComObjectException ||
        (ex is COMException com &&
         (com.ErrorCode == RpcServerCallRetryLater || com.ErrorCode == RpcCallRejected));

    private static void ReleaseCom(object? value)
    {
        if (value == null) return;
        try
        {
            if (Marshal.IsComObject(value)) Marshal.FinalReleaseComObject(value);
        }
        catch
        {
            // 已释放或进程退出时无需处理
        }
    }

    private string CreatePageCore(OneNote.IApplication app, string name, string sectionId)
    {
        var pageName = string.IsNullOrWhiteSpace(name) ? DefaultPageName : name.Trim();
        var section = Require(sectionId, "找不到可用的 OneNote 分节，请先打开一个笔记本");
        app.CreateNewPage(section, out var newId, OneNote.NewPageStyle.npsDefault);
        Require(newId, "OneNote 没有返回新页面 ID");
        return PageJson(newId, pageName, string.Empty, null);
    }

    private string _contextDiagnostic = string.Empty;

    private (string pageId, string sectionId) GetActiveContext(OneNote.IApplication app)
    {
        _contextDiagnostic = "CurrentWindow returned null";
        try
        {
            var windows = app.Windows;
            try
            {
                var window = windows?.CurrentWindow;
                try
                {
                    if (window != null)
                    {
                        var pageId = window.CurrentPageId ?? string.Empty;
                        var sectionId = window.CurrentSectionId ?? string.Empty;
                        _contextDiagnostic = $"CurrentWindow ok page={pageId} section={sectionId}";
                        return (pageId, sectionId);
                    }
                }
                finally
                {
                    ReleaseCom(window);
                }
            }
            finally
            {
                ReleaseCom(windows);
            }
        }
        catch (Exception ex) when (!ShouldRetry(ex))
        {
            _contextDiagnostic = $"CurrentWindow threw {ex.GetType().Name} hr=0x{ex.HResult:X8}: {ex.Message}";
        }
        try
        {
            // 没有活动窗口时退回层级中的第一个分节
            return (string.Empty, ResolveSectionId(app));
        }
        catch (Exception ex)
        {
            throw new InvalidOperationException(
                $"无法定位 OneNote 当前页面（{_contextDiagnostic}）；回退读取层级失败：{ex.GetType().Name} hr=0x{ex.HResult:X8}: {ex.Message}", ex);
        }
    }

    private static string GetHierarchyXml(OneNote.IApplication app)
    {
        app.GetHierarchy(string.Empty, OneNote.HierarchyScope.hsPages, out var xml, OneNote.XMLSchema.xs2013);
        return xml ?? string.Empty;
    }

    private static string ResolveSectionId(OneNote.IApplication app)
    {
        var sections = XDocument.Parse(GetHierarchyXml(app))
            .Descendants()
            .Where(e => e.Name.LocalName == "Section" && e.Attribute("ID") != null)
            .ToList();
        var section =
            sections.FirstOrDefault(e => string.Equals((string?)e.Attribute("isCurrentlyViewed"), "true", StringComparison.OrdinalIgnoreCase))
            ?? sections.FirstOrDefault();
        return Require(section?.Attribute("ID")?.Value, "OneNote 层级中没有可用分节");
    }

    private static string GetPageXml(OneNote.IApplication app, string pageId, OneNote.PageInfo info)
    {
        var id = Require(pageId, "OneNote 没有活动页面");
        app.GetPageContent(id, out var xml, info, OneNote.XMLSchema.xs2013);
        return xml ?? string.Empty;
    }

    private static void UpdatePageContent(OneNote.IApplication app, string xml)
    {
        app.UpdatePageContent(xml, DateTime.MinValue, OneNote.XMLSchema.xs2013, false);
    }

    /// <summary>
    /// piSelection 返回带 selected 标记的整页 XML。标记值为 none / partial / all；
    /// 光标停靠时会出现空 T 的 selected="all"，这种情况不算真正选中内容。
    /// </summary>
    private static bool HasRealSelection(string? xml)
    {
        if (string.IsNullOrWhiteSpace(xml)) return false;
        try
        {
            var doc = XDocument.Parse(xml);
            foreach (var element in doc.Descendants())
            {
                var selected = ((string?)element.Attribute("selected"))?.Trim() ?? string.Empty;
                if (selected.Length == 0) continue;
                if (selected.Equals("none", StringComparison.OrdinalIgnoreCase) ||
                    selected.Equals("false", StringComparison.OrdinalIgnoreCase))
                    continue;
                var name = element.Name.LocalName;
                if (name == "T")
                {
                    if (!string.IsNullOrWhiteSpace(element.Value)) return true;
                    continue;
                }
                if (name is "Page" or "Outline" or "OEChildren" or "OE" or "Title" or "List" or "Tag" or "Meta" or "Position" or "Size" or "PageSettings")
                    continue;
                return true;
            }
            return false;
        }
        catch (XmlException)
        {
            return false;
        }
    }

    private static string Require(string? value, string message) =>
        string.IsNullOrWhiteSpace(value) ? throw new InvalidOperationException(message) : value!;

    private static XDocument ParseXml(string xml, string label)
    {
        Require(xml, $"{label} 不能为空");
        try { return XDocument.Parse(xml); }
        catch (XmlException ex) { throw new InvalidOperationException($"{label} 不是有效的 XML：{ex.Message}", ex); }
    }

    private static string? PageId(string xml) => ParseXml(xml, "页面 XML").Root?.Attribute("ID")?.Value;
    private static string? PageName(string xml) => ParseXml(xml, "页面 XML").Root?.Attribute("name")?.Value;
    private static string? Modified(string xml) => ParseXml(xml, "页面 XML").Root?.Attribute("lastModifiedTime")?.Value;

    /// <summary>确保 XML 指向目标页：缺 ID 时补上，ID 不一致时拒绝写入，避免误更新别的页面。</summary>
    private static string WithPageId(string xml, string pageId)
    {
        var doc = ParseXml(xml, "页面 XML");
        var root = doc.Root ?? throw new InvalidOperationException("页面 XML 缺少根节点");
        if (root.Name.LocalName != "Page") throw new InvalidOperationException("页面 XML 的根节点必须是 one:Page");
        var existing = (string?)root.Attribute("ID");
        if (string.IsNullOrWhiteSpace(existing))
        {
            root.SetAttributeValue("ID", Require(pageId, "目标页面 ID 不能为空"));
            // XmlWriter 会把属性中的换行/制表符重新转义为字符引用，源 Markdown 不会丢失
            return doc.ToString(SaveOptions.DisableFormatting);
        }
        if (!string.Equals(existing, pageId, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException($"XML 的 Page ID（{existing}）与目标页面（{pageId}）不一致，请重新载入页面后再回写");
        return xml;
    }

    /// <summary>写入前比对 lastModifiedTime，避免覆盖 OneNote 中已被其他程序改过的页面。</summary>
    private static void EnsureNotStale(OneNote.IApplication app, string xml, string pageId)
    {
        var expected = Modified(xml);
        if (string.IsNullOrWhiteSpace(expected)) return;
        var current = Modified(GetPageXml(app, pageId, OneNote.PageInfo.piBasic));
        if (!string.IsNullOrWhiteSpace(current) &&
            !string.Equals(expected, current, StringComparison.OrdinalIgnoreCase))
            throw new InvalidOperationException("页面已被其他程序修改，请重新打开页面后再试");
    }

    private static string PageJson(string pageId, string name, string xml, string? lastModifiedTime) =>
        JsonSerializer.Serialize(new { pageId, name, xml, lastModifiedTime });

    /// <summary>最近一次失败调用的完整异常文本，供加载项诊断日志使用。</summary>
    public static string LastErrorDetail { get; private set; } = string.Empty;

    private string Invoke(string action, Func<string> body)
    {
        try { return body(); }
        catch (Exception ex)
        {
            LastErrorDetail = $"{action}:{Environment.NewLine}{ex}";
            return ErrorJson(action, ex);
        }
    }

    private static string ErrorJson(string action, Exception ex) =>
        JsonSerializer.Serialize(new { error = $"{action}失败：{Describe(ex)}" });

    private static string Describe(Exception ex)
    {
        if (ex is COMException com)
        {
            var code = $"0x{com.ErrorCode:X8}";
            var hint = code switch
            {
                "0x8004200E" => "XML 被 OneNote 判为无效；常见原因是自带 objectID 或 XML 结构不完整",
                "0x80042001" => "页面或对象不存在，请重新打开页面后再试",
                "0x80042003" => "页面正被其他程序占用或已变更，请重新打开页面后再试",
                _ => "请确认 OneNote 桌面版已打开、目标页面未被占用，且 XML 中的 objectID 来自读回结果",
            };
            return $"OneNote COM 错误（{code}）：{com.Message}。{hint}";
        }
        return ex.Message;
    }
}
