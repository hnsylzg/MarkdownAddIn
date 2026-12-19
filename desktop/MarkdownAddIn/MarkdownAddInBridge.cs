using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.Net;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Windows.Media.Imaging;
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

    // Enter 钩子与功能区操作可能同时更新页面，所有 Bridge 实例共用一把锁。
    private static readonly object _sync = new();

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
    private const string ImageWidthMeta = "markdownaddin-image-width";
    private const string ImageHeightMeta = "markdownaddin-image-height";
    private const double ImageMaxWidthPt = 520.0;
    private const double ImagePxToPt = 0.75;
    private const int ImageMaxBytes = 20 * 1024 * 1024;
    private const int ImageDownloadTimeoutMs = 15000;

    private sealed class DecodedImage
    {
        public DecodedImage(int width, int height, byte[] png)
        {
            Width = width;
            Height = height;
            Png = png;
        }

        public int Width { get; }
        public int Height { get; }
        public byte[] Png { get; }
    }

    /// <summary>
    /// 把 Markdown 图片节点解析为内嵌在 OneNote 页面里的 PNG 数据。
    /// 支持 http/https 远程图片、data: base64 URI 以及本地路径；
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
        var imageCache = new Dictionary<string, DecodedImage?>(StringComparer.Ordinal);
        foreach (var item in entries)
        {
            var entry = item.Element;
            var src = item.Src!.Trim();
            try
            {
                if (!imageCache.TryGetValue(src, out var decoded))
                {
                    decoded = LoadAndDecodeImage(src, effectiveBase);
                    imageCache[src] = decoded;
                }
                if (decoded == null || decoded.Png.Length == 0) continue;
                var targetWidthPx = ParsePositiveDouble(MetaContent(entry, ns, ImageWidthMeta));
                var targetHeightPx = ParsePositiveDouble(MetaContent(entry, ns, ImageHeightMeta));
                var (width, height) = ComputeResolvedSize(
                    Math.Max(1, decoded.Width),
                    Math.Max(1, decoded.Height),
                    targetWidthPx,
                    targetHeightPx);
                var base64 = Convert.ToBase64String(decoded.Png);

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
                foreach (var meta in entry.Elements(ns + "Meta").ToList())
                {
                    var name = (string?)meta.Attribute("name");
                    if (name == ImageSrcMeta || name == ImageWidthMeta || name == ImageHeightMeta)
                        meta.Remove();
                }
                changed = true;
            }
            catch
            {
                // 单张图片损坏、下载失败或无法读取时跳过，不影响其他内容和整页导入
            }
        }

        if (!changed)
            return PageJson(target, PageName(xml) ?? string.Empty, xml, Modified(xml));
        UpdatePageContent(app, doc.ToString(SaveOptions.DisableFormatting));
        var readback = GetPageXml(app, target, OneNote.PageInfo.piBasic);
        return PageJson(target, PageName(readback) ?? string.Empty, readback, Modified(readback));
    }

    private static double? ParsePositiveDouble(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return null;
        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out var parsed) && parsed > 0)
            return parsed;
        return null;
    }

    /// <summary>
    /// 计算写入 OneNote 的图片尺寸（pt）：HTML width/height 以 px 指定，只给一边时按原图比例补齐；
    /// 超过版心宽度时等比缩小。未指定尺寸时保持原始像素 → pt 换算。
    /// </summary>
    private static (double width, double height) ComputeResolvedSize(
        int naturalWidthPx,
        int naturalHeightPx,
        double? requestedWidthPx,
        double? requestedHeightPx)
    {
        double targetWidthPx;
        double targetHeightPx;
        if (requestedWidthPx.HasValue && requestedHeightPx.HasValue)
        {
            targetWidthPx = requestedWidthPx.Value;
            targetHeightPx = requestedHeightPx.Value;
        }
        else if (requestedWidthPx.HasValue)
        {
            targetWidthPx = requestedWidthPx.Value;
            targetHeightPx = naturalHeightPx * (requestedWidthPx.Value / naturalWidthPx);
        }
        else if (requestedHeightPx.HasValue)
        {
            targetHeightPx = requestedHeightPx.Value;
            targetWidthPx = naturalWidthPx * (requestedHeightPx.Value / naturalHeightPx);
        }
        else
        {
            targetWidthPx = naturalWidthPx;
            targetHeightPx = naturalHeightPx;
        }
        var width = targetWidthPx * ImagePxToPt;
        var height = targetHeightPx * ImagePxToPt;
        var scale = Math.Min(1.0, ImageMaxWidthPt / width);
        return (
            Math.Max(1.0, Math.Round(width * scale * 10.0) / 10.0),
            Math.Max(1.0, Math.Round(height * scale * 10.0) / 10.0));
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

    private static DecodedImage? LoadAndDecodeImage(string src, string baseDir)
    {
        try
        {
            if (src.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                src.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                foreach (var candidate in RemoteImageCandidates(src))
                {
                    var bytes = DownloadRemoteImage(candidate);
                    if (bytes == null || bytes.Length == 0) continue;
                    if (TryDecodeImage(bytes, out var remoteDecoded)) return remoteDecoded;
                }
                return null;
            }

            var data = src.StartsWith("data:", StringComparison.OrdinalIgnoreCase)
                ? DecodeDataUri(src)
                : ReadLocalImageBytes(src, baseDir);
            if (data == null || data.Length == 0) return null;
            return TryDecodeImage(data, out var decoded) ? decoded : null;
        }
        catch
        {
            return null;
        }
    }

    private static byte[]? ReadLocalImageBytes(string src, string baseDir)
    {
        var path = ResolveImagePath(src, baseDir);
        if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) return null;
        return File.ReadAllBytes(path);
    }

    /// <summary>
    /// 远程图片候选地址。B 站图片 CDN（hdslb.com）的图片处理后缀可能把格式指定为
    /// .avif / .webp，若系统缺少对应解码器，则回退到同尺寸的 .png/.jpg 版本或原图。
    /// </summary>
    private static IEnumerable<string> RemoteImageCandidates(string url)
    {
        yield return url;
        if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) ||
            !uri.Host.EndsWith("hdslb.com", StringComparison.OrdinalIgnoreCase))
            yield break;

        var path = uri.AbsolutePath;
        var at = path.LastIndexOf('@');
        if (at <= 0 || at >= path.Length - 1) yield break;
        var suffix = path.Substring(at + 1);
        var dot = suffix.LastIndexOf('.');
        if (dot < 0) yield break;
        var format = suffix.Substring(dot).ToLowerInvariant();
        if (format != ".avif" && format != ".webp") yield break;

        var originalPath = path.Substring(0, at);
        var originalExt = Path.GetExtension(originalPath).ToLowerInvariant();
        var targetExt = originalExt == ".png" ? ".png" : ".jpg";
        var rewrittenPath = path.Substring(0, at + 1) + suffix.Substring(0, dot) + targetExt;
        var rewritten = new UriBuilder(uri) { Path = rewrittenPath }.Uri.AbsoluteUri;
        if (!string.Equals(rewritten, url, StringComparison.Ordinal))
            yield return rewritten;

        var original = new UriBuilder(uri) { Path = originalPath }.Uri.AbsoluteUri;
        if (!string.Equals(original, url, StringComparison.Ordinal) &&
            !string.Equals(original, rewritten, StringComparison.Ordinal))
            yield return original;
    }

    /// <summary>
    /// 先用 GDI+ 解码常见位图（PNG/JPEG/GIF/BMP 等）；失败时回退到系统 WIC 解码器，
    /// 以支持 AVIF / WebP（取决于 Windows 已安装的图像解码扩展）。
    /// </summary>
    private static bool TryDecodeImage(byte[] bytes, out DecodedImage? decoded)
    {
        decoded = null;
        try
        {
            using var imageStream = new MemoryStream(bytes);
            using var image = Image.FromStream(imageStream);
            using var pngStream = new MemoryStream();
            image.Save(pngStream, ImageFormat.Png);
            decoded = new DecodedImage(image.Width, image.Height, pngStream.ToArray());
            return true;
        }
        catch
        {
            // GDI+ 不支持 AVIF/WebP 等格式，继续尝试 WIC
        }

        try
        {
            using var wicStream = new MemoryStream(bytes);
            var decoder = BitmapDecoder.Create(
                wicStream,
                BitmapCreateOptions.None,
                BitmapCacheOption.OnLoad);
            if (decoder.Frames.Count == 0) return false;
            var frame = decoder.Frames[0];
            if (frame.PixelWidth <= 0 || frame.PixelHeight <= 0) return false;
            var encoder = new PngBitmapEncoder();
            encoder.Frames.Add(BitmapFrame.Create(frame));
            using var pngStream = new MemoryStream();
            encoder.Save(pngStream);
            var png = pngStream.ToArray();
            if (png.Length == 0) return false;
            decoded = new DecodedImage(frame.PixelWidth, frame.PixelHeight, png);
            return true;
        }
        catch
        {
            return false;
        }
    }

    private static byte[]? DownloadRemoteImage(string url)
    {
        try
        {
            if (!Uri.TryCreate(url, UriKind.Absolute, out var uri) ||
                (uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps))
                return null;
            // .NET Framework 4.6.2 默认可能不启用 TLS 1.2，访问现代图片站点需要显式打开
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
            var request = (HttpWebRequest)WebRequest.Create(uri);
            request.Method = "GET";
            request.Timeout = ImageDownloadTimeoutMs;
            request.ReadWriteTimeout = ImageDownloadTimeoutMs;
            request.AllowAutoRedirect = true;
            request.UserAgent = "MarkdownAddIn/1.0";
            request.Accept = "image/*,*/*;q=0.8";
            using var response = (HttpWebResponse)request.GetResponse();
            if (response.StatusCode < HttpStatusCode.OK || response.StatusCode >= HttpStatusCode.Ambiguous)
                return null;
            if (response.ResponseUri != null &&
                response.ResponseUri.Scheme != Uri.UriSchemeHttp &&
                response.ResponseUri.Scheme != Uri.UriSchemeHttps)
                return null;
            if (response.ContentLength > ImageMaxBytes) return null;
            using var remote = response.GetResponseStream();
            if (remote == null) return null;
            using var memory = new MemoryStream();
            var buffer = new byte[81920];
            var total = 0;
            int read;
            while ((read = remote.Read(buffer, 0, buffer.Length)) > 0)
            {
                total += read;
                if (total > ImageMaxBytes) return null;
                memory.Write(buffer, 0, read);
            }
            return memory.ToArray();
        }
        catch
        {
            return null;
        }
    }

    private static byte[]? DecodeDataUri(string src)
    {
        try
        {
            var comma = src.IndexOf(',');
            if (comma < 0) return null;
            var metadata = src.Substring(5, comma - 5);
            if (!metadata.Split(';').Any(part => part.Trim().Equals("base64", StringComparison.OrdinalIgnoreCase)))
                return null;
            var base64 = src.Substring(comma + 1).Trim();
            var bytes = Convert.FromBase64String(base64);
            return bytes.Length > ImageMaxBytes ? null : bytes;
        }
        catch
        {
            return null;
        }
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

    /// <summary>
    /// Enter 钩子使用：光标在渲染块末尾时，不继承渲染样式，直接在该块后插入 OneNote 默认正文空行。
    /// 返回 true 表示已处理（Enter 被钩子拦截）；返回 false 时由钩子把 Enter 原样转发给 OneNote。
    /// </summary>
    internal static bool HandleEnterKey()
    {
        return new MarkdownAddInBridge().HandleEnterKeyCore();
    }

    private bool HandleEnterKeyCore()
    {
        lock (_sync)
        {
            return WithApplication(app =>
            {
                var (pageId, _) = GetActiveContext(app);
                if (string.IsNullOrWhiteSpace(pageId)) return false;

                string selectionXml;
                try { selectionXml = GetPageXml(app, pageId, OneNote.PageInfo.piSelection); }
                catch (Exception ex) when (!ShouldRetry(ex)) { return false; }
                if (selectionXml.IndexOf("selected=\"all\"", StringComparison.Ordinal) < 0) return false;
                var pageXml = GetPageXml(app, pageId, OneNote.PageInfo.piBasic);
                if (pageXml.IndexOf("omk-source", StringComparison.Ordinal) < 0 &&
                    pageXml.IndexOf("omk-type", StringComparison.Ordinal) < 0)
                    return false;
                if (!TryInsertDefaultLineAtCaret(pageXml, selectionXml, out var updatedXml)) return false;
                UpdatePageContent(app, updatedXml);
                return true;
            });
        }
    }

    /// <summary>
    /// 纯 XML 转换：如果选区 XML 中的光标位于渲染块行末（空 T + selected="all"），
    /// 就在该块后插入一个使用页面默认正文格式（p 快速样式、无内联样式）的空段落并放置光标。
    /// 与 OneNote 原生 Enter 的拆分行为一致：目标块带 OEChildren（例如紧跟标题的列表）时，
    /// 子块转交给新插入的空段落，使新行紧跟当前行而不是落到整棵子树之后。
    /// </summary>
    internal static bool TryInsertDefaultLineAtCaret(string pageXml, string selectionXml, out string updatedXml)
    {
        updatedXml = pageXml;
        XDocument selectionDoc, pageDoc;
        try
        {
            selectionDoc = XDocument.Parse(selectionXml);
            pageDoc = XDocument.Parse(pageXml);
        }
        catch (XmlException) { return false; }
        if (selectionDoc.Root == null || pageDoc.Root == null) return false;

        XNamespace ns = "http://schemas.microsoft.com/office/onenote/2013/onenote";
        var selectedRuns = selectionDoc.Descendants(ns + "T")
            .Where(t => string.Equals((string?)t.Attribute("selected"), "all", StringComparison.OrdinalIgnoreCase))
            .ToList();
        if (selectedRuns.Count != 1) return false;
        var caretRun = selectedRuns[0];
        if (HasVisibleHtmlText(caretRun.Value)) return false;
        var caretOe = caretRun.Parent;
        if (caretOe == null || caretOe.Name != ns + "OE") return false;
        if (HasAncestor(caretOe, "Title") || HasAncestor(caretOe, "Table")) return false;
        // 要求光标在行尾：后面不能再有可见文字 run。
        if (caretRun.ElementsAfterSelf(ns + "T").Any(run => HasVisibleHtmlText(run.Value))) return false;

        var objectId = (string?)caretOe.Attribute("objectID");
        if (string.IsNullOrWhiteSpace(objectId)) return false;
        var target = pageDoc.Descendants(ns + "OE").FirstOrDefault(oe =>
            string.Equals((string?)oe.Attribute("objectID"), objectId, StringComparison.OrdinalIgnoreCase));
        if (target == null || target.Parent == null) return false;
        if (HasAncestor(target, "Title") || HasAncestor(target, "Table")) return false;
        if (!IsRenderedOe(target, ns)) return false;

        var quickDefs = pageDoc.Descendants(ns + "QuickStyleDef").ToList();
        var pDef = quickDefs.FirstOrDefault(def => (string?)def.Attribute("name") == "p");
        string pIndex;
        if (pDef != null)
        {
            pIndex = (string?)pDef.Attribute("index") ?? "0";
        }
        else
        {
            var maxIndex = -1;
            foreach (var def in quickDefs)
            {
                if (int.TryParse((string?)def.Attribute("index"), out var index)) maxIndex = Math.Max(maxIndex, index);
            }
            pIndex = (maxIndex + 1).ToString(CultureInfo.InvariantCulture);
            var newDef = new XElement(ns + "QuickStyleDef",
                new XAttribute("index", pIndex),
                new XAttribute("name", "p"),
                new XAttribute("fontColor", "automatic"),
                new XAttribute("highlightColor", "automatic"),
                new XAttribute("font", "Calibri"),
                new XAttribute("fontSize", "11.0"),
                new XAttribute("spaceBefore", "0.200000002980232"),
                new XAttribute("spaceAfter", "0.200000002980232"));
            if (quickDefs.Count > 0) quickDefs[quickDefs.Count - 1].AddAfterSelf(newDef);
            else pageDoc.Root.AddFirst(newDef);
        }

        foreach (var element in pageDoc.Root.DescendantsAndSelf())
            element.Attribute("selected")?.Remove();

        var newOe = new XElement(ns + "OE",
            new XAttribute("alignment", "left"),
            new XAttribute("quickStyleIndex", pIndex),
            new XElement(ns + "T",
                new XAttribute("selected", "all"),
                new XCData(string.Empty)));
        // 与 OneNote 原生 Enter 一致：带子块的渲染块被拆分时，原 OEChildren 归入新行，
        // 新行紧跟 target 同级插入，原来的子块视觉上仍顺延在新行下方。
        var children = target.Element(ns + "OEChildren");
        if (children != null && children.Elements(ns + "OE").Any())
        {
            children.Remove();
            newOe.Add(children);
        }
        target.AddAfterSelf(newOe);
        updatedXml = pageDoc.ToString(SaveOptions.DisableFormatting);
        return true;
    }

    private static bool IsRenderedOe(XElement oe, XNamespace ns) =>
        oe.Elements(ns + "Meta").Any(meta =>
        {
            var name = (string?)meta.Attribute("name");
            return name == "omk-source" || (name?.StartsWith("omk-type", StringComparison.Ordinal) ?? false);
        });

    private static bool HasAncestor(XElement element, string localName)
    {
        for (var parent = element.Parent; parent != null; parent = parent.Parent)
        {
            if (parent.Name.LocalName == localName) return true;
        }
        return false;
    }

    private static bool HasVisibleHtmlText(string html)
    {
        if (string.IsNullOrWhiteSpace(html)) return false;
        var text = Regex.Replace(html, "<[^>]*>", string.Empty);
        text = WebUtility.HtmlDecode(text).Replace("​", string.Empty).Replace(" ", " ");
        return !string.IsNullOrWhiteSpace(text);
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
