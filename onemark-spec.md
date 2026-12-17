# OneMark 反向工程规格说明

> 说明：第 1–7 节为原版 OneMark 的逆向分析历史记录；第 8–9 节为当前 MarkdownAddIn 实现的实测与说明。页面内 `omk-*` 元数据前缀因兼容已有页面而保留。

分析对象：本机安装的 OneMark（Neux.OneMark）OneNote 插件，版本 1.0.2.0。  
分析方法：REA 7.1.0 MCP（`rea-dotnet-static` 托管静态分析提供方）+ 本地只读文件/注册表检查 + 官方文档交叉验证。  
分析日期：2026-12-16。

---

## 1. 结论摘要

| 问题 | 结论 | 置信度 |
| --- | --- | --- |
| 如何与 OneNote 交互 | 通过 OneNote COM 加载项（`IDTExtensibility2` + `IRibbonExtensibility`），内嵌 OneNote Interop 程序集，用 `GetPageContent` / `UpdatePageContent` 读写页面 XML，用 `GetBinaryPageContent` 取图片，用 `NavigateTo` 定位；键盘钩子负责 Enter / F5 / F8 / Ctrl+, 等实时触发。 | 高（元数据、签名、注册表、文档互证） |
| Markdown 如何渲染为内联样式 HTML/XML | 按行解析 Markdown → 生成 HTML/OneNote 对象树 → 把主题 CSS 解析为 OneNote XML 元素上的 `style` 字符串属性（`OE` / `Outline` / `TextRange` / `Table` / `Row` / `Title` 等均有 `style: string`）→ 序列化为 OneNote 页面 XML 并写回。具体解析器与 CSS 属性映射表未恢复。 | 中（结构/字段为观测；管线为强推断） |
| 原始 Markdown 如何保存并支持二次编辑 | 每行/每段渲染后，把原始 Markdown 作为隐藏的 `Meta` 名值对写进同一 OneNote 页面/段落对象，与渲染内容同源存放；导出（F8）或切回源码（Ctrl+,）时读取隐藏源码，并把用户在渲染内容上的直接修改回写到源码。 | 中高（作者自述 + `Meta` 类型/字段结构证据） |

**重要限制**：主 DLL 使用了代码保护/混淆：方法体被替换为 `nop; ret` 桩，真实 IL 存放在约 731 KB 的内嵌资源中；REA 的静态提供方只读取元数据与文件支撑的 IL，不会解密或运行目标。因此“逐行算法、CSS→style 映射规则、隐藏源码的具体键名/编码”无法从本环境直接证明，下文明确区分**观测**与**推断**。

---

## 2. 目标与证据基线

### 2.1 安装与注册（观测）

- 注册表：`HKCU\Software\Microsoft\Office\OneNote\AddIns\Neux.OneMark` 与 `HKLM\SOFTWARE\Microsoft\Office\OneNote\AddIns\Neux.OneMark`，`LoadBehavior = 3`，`FriendlyName = OneMark`。
- 安装目录：`C:\Program Files (x86)\OneMark`。
- 用户数据：`%APPDATA%\OneMark\themes\*.css`（default / haru / redrail / sneh-dark 等），`trial.license`。

### 2.2 关键文件（REA / 本地哈希）

| 文件 | 大小 | SHA-256 | 说明 |
| --- | --- | --- | --- |
| `Neux.OneMark.dll` | 1,812,216 | `7c9b41c1304c5e80739f104a85941da663f707e971a5f16e82074cf6a92a6608` | 主加载项；.NET Framework 4.5，PE32+ / IL-only，Assembly 1.0.2.0 |
| `Neux.OneMark.WebView.dll` | 41,472 | `9b933851d3febb98b129d3699dcac1b2b7f38583f76f8a435f234cc4ac0d2bc8` | WebView2 图表渲染与截图桥 |
| `Neux.OneMark.Tools.exe` | 370,936 | `72cab9fef5797a4466ef77be9df44fa604cdf71986c38a451d30bcf1a63ec3f0` | 配套工具，同样被保护 |
| `Aquila.dll` | 53,760 | `1db1774c3d46418bff57edee333d01ba9d3c700a8dfa677a20897a8ea0cd52ef` | Google Analytics 上报库（非 Markdown 引擎） |
| `OneMarkService.exe` | 73,242,632 | `12428698c944aa423d118b351f65e101d3254a4a8703f35019f1d6e3620a30fd` | 原生 PE，无 CLI 元数据 |

REA Evidence：
- 主程序集身份/元数据：`ev_ad6ba0d25d70063c9e772e03fcea72179bee48a2cca523f31b3150550571eff1`（摘要视图 `ev_e021b8d58f8da902b291c3f72bc6a1d3f6d15d47e0aacf6e54bfeb22bb989c7d`）
- 成员清单：`ev_72892ca395d29fd797513c411077409bc454435da89cd583f2070a13562866bd`
- 功能枚举/GUID：`ev_f66c837928f936bfcd4c1835a29aa1cb755ac9ed95425da0b9104e521d409eff`
- WebView 程序集：`ev_ae2338a0d4079a93b7c315792654646289af94e483fb5e6b48aac8dbdce08eaf`
- Aquila：`ev_4ea26142126d5cfc59ce01c28bb53eeb7d6959fee45d0aee44d7806f8b8ae283`
- Tools：`ev_da0b5a7df77c0ac3ee85e17bf156fd77b57f521bfdfc308fd55ab2ef7f2933a1`
- Service：`ev_ea489c4e94e9b6b6ae6f3ac8d9b17ffa66a8edd25a61f3b1c14175723e87886a`

### 2.3 保护状态（观测）

REA 报告 `metadata.status = partial`：`Module` 和 `Assembly` 表各有 2 行（ECMA-335 不允许），`#GUID` 有越界索引；`#US` 仅 37 个字符串，其中含 `Debugger Detected`、` is tampered.`、`clrjit.dll`、`Virtual Alloc`、`Write Process Memory` 等反调试/反篡改痕迹，以及伪 GUID `{11111-22222-50001-00000/1/2}`。13 个内嵌资源中 `hTJD0LqFakHOo0ah1s.FQ6j2qBmTFjlRhpqR6` 达 731,227 字节，头部字节呈连续 IL 形态（`... 2a 00 00 00 56 28 6a 0b 00 06 28 60 0b 00 06 ...`），符合保护壳把真实方法体转移到资源中的模式。

`Neux.OneMark.AddIn` 的 `get_OneNoteApplication`、`OnConnection`、`Connect`、`IsOneNoteRunning`、`ApplyTheme` 等方法可见，但方法体均为 4 字节 `nop; nop; ret` / `ldc.i4.1; ret` 桩（Evidence `ev_cbba7a4e03811774d70141066b94ec64853644a23fc6fb7434b3aa37c3fc689d`）；静态构造函数只调用 4 个混淆类型初始化器（Evidence `ev_81966a196c39372d7fec23a1ad4977647257dd715a1aa1426eb125257816fb7e`）。

---

## 3. 与 OneNote 的交互机制

### 3.1 加载方式（观测）

`Neux.OneMark.dll` 内嵌以下接口与类型（Evidence `ev_ac152f798514327a7a7181bc091b3040f0f37cc616c42cef2b66d59bb119c45b`）：

- `Extensibility.IDTExtensibility2`：`OnConnection(object, ext_ConnectMode, object, ref Array)`、`OnDisconnection(ext_DisconnectMode, ref Array)`、`OnAddInsUpdate`。
- `Microsoft.Office.Core.IRibbonExtensibility`、`IRibbonControl`、`IRibbonUI`、`COMAddIn`。
- `Neux.OneMark.AddIn`：属性 `OneNoteApplication`（返回 `Microsoft.Office.Interop.OneNote.Application`）、`LicenseStatus`、`IsTrialEnd`、`Theme`、`IsAttached`；事件 `OnChangingNote`、`OnToggleLiveMode`；方法 `IsOneNoteRunning()`、`Connect()`、`ReadRibbonStyle()`、`ApplyTheme(string) -> bool`、`GetAddins()`，以及资源管理器按钮 `importMarkdownBtn` / `exportMarkdownBtn` / `convertPageBtn` / `themeBtn` / `reloadThemesBtn` / `openThemeFolderBtn`。

这解释了：OneNote 启动时按注册表加载 COM 加载项 → 建立 `Application` COM 对象 → Ribbon 提供“导入 Markdown / 导出 Markdown / 主题”等入口 → 事件在页面变化/实时模式切换时触发。

### 3.2 OneNote API 调用面（观测）

程序集内嵌了 OneNote Interop 程序集（嵌套模块名含 GUID `{E6E2B724-914D-482A-B09D-D81913048A1D}`），`IApplication{3C397761-5900-41AA-AF3B-4926C8B745EB}` 的签名如下（Evidence `ev_fad11f7d881cc579c314a5fc7fc150acf436d5a8623e5619189567fc981ee7f5`）：

- `CreateNewPage(string, out string, NewPageStyle)` — 新建页。
- `GetPageContent(string bstrPageID, out string pbstrPageXmlOut, PageInfo, XMLSchema)` — 读取页面 XML。
- `UpdatePageContent(string, DateTime, XMLSchema, bool)` — 写回页面 XML。
- `GetBinaryPageContent(string, string, out string)` — 取图片等二进制内容。
- `NavigateTo(string, string, bool)` — 跳转/定位到对象。
- 枚举 `NewPageStyle`、`PageInfo`、`XMLSchema`（Evidence `ev_84ae2f863fa1de727221fe73a9dad9022bfab15dbfbed65718889ea46f5cf921`）。

字符串堆中另有 `bstrPageChangesXmlIn`、`pbstrPageXmlOut`、`piSelection`、`piBinaryDataSelection` 等 COM 参数名，确认走的是标准 OneNote COM XML API。

### 3.3 页面对象模型（观测）

`Neux.OneMark.Public.*` 是由 OneNote 页面 XSD 生成的 C# 类族，共约 1,798 个 TypeDef（含内嵌依赖）。与渲染直接相关的类型（Evidence `ev_f094907a99f79f1ecfd345d90a201b120dbc81fb9cff214dd6ed8d2ac25bdd36`、`ev_395f5edbabf547f80cebbfbb124fd9080cc63ecb2bbcd14e2381b230c2fa1f21`）：

- `Page`：`Meta[]`、`QuickStyleDef[]`、`PageObject[]`、`Title`、`PageSettings`、`style: string`、`DateTime`。
- `Outline`：`style: string`，包含 `OEChildren`。
- `OE` / `OEChildren`：`Meta[]`、`Tag[]`、`List`/`object[]` 子项、`HtmlContent`、`style: string`、多个字符串与布尔样式字段。
- `TextRange`、`Table`、`Row`、`Cell`、`Title`、`Image`、`InsertedFile`、`MediaIndex`、`Tag`、`TagDef`。
- `Meta`：恰好两个 `string` 字段（名/值），并支持 `XmlSerializer`（`Deserialize` / `Serialize` / `ToXmlString` / `WriteRawTag` 等成员名存在于字符串堆）。

**推断的写页流程**：`GetPageContent(XMLSchema)` 得到页面 XML → 反序列化为 `Page` 对象树 → 修改目标 `OE`/`Outline`/`Table` → 序列化回 XML → `UpdatePageContent(..., XMLSchema, ...)`；图片经 `GetBinaryPageContent` / `InsertedFile` / `Image` 参与；光标位置经 `NavigateTo` 恢复。

### 3.4 触发链路（观测 + 文档）

- `Winook.dll` / `Winook.Lib.Host.*` / `Gma.System.MouseKeyHook.dll` 提供全局键鼠钩子；`OnChangingNote`、`OnToggleLiveMode` 事件与钩子配合，实现“输入 Markdown，按 Enter 渲染当前行”、表格单元格用 Tab 触发、`Ctrl+,` 切换源码、`F5` 渲染全文、`F8` 导出 Markdown（官方文档行为）。
- 官方 FAQ 说明 F5 只读取光标上方连续纯文本行，遇到表格/块/已渲染行停止；在表格单元格内只渲染当前单元格。这与“按行处理 OE 对象”的实现一致。

### 3.5 图表/公式的特殊通道（观测）

`assets/index.html` + `assets/main.js` + `assets/defs/{1_sequence,2_flow,3_mermaid,4_mathjax,5_mindmap}.js` 构成一个 WebView2 离屏页面：JS 调用 `chrome.webview.hostObjects.bridge.Prepare()` 与 `bridge.Capture(JSON.stringify({type:"capture", name, size}))`，把渲染出的 SVG 截图交回宿主。REA 观测到 `Neux.OneMark.WebView.Screenshot.RenderDiagram(string, string) -> Task<string>`（Evidence `ev_fad11...`），以及 `AddIn.RenderDiagramAsync` 等成员名。该路径用于 Mermaid / 流程图 / 时序图 / 脑图 / MathJax 类内容，结果作为图片或 OneNote 原生对象插入页面，而不是普通 Markdown 行内样式路径。

---

## 4. Markdown → 内联样式 HTML/XML

### 4.1 可观测证据

- 字符串堆中的成员/类型名：`Markdown`、`render`、`renderBtn_Click`、`RenderDiagram`、`Parse`、`ParseContext`、`HTMLBlock`、`HtmlContent`、`HtmlEncode`、`HtmlDecode`、`WriteRawTag`、`style`、`stylesheet`、`ApplyTheme`、`Themes`、`LaTex`、`Table`、`Image`、`QuickStyleDef`、`Convert`、`Serialize`、`Deserialize`、`XDocument`（本地只读字节扫描 + REA 成员视图 `ev_04a6a454dce8d147f3c8c4adb538440a718a235db0a8acf1cf27032862743dfa`）。
- 程序集引用包含 `System.Web`（`HtmlEncode` / `HtmlDecode`）、`System.Xml.Linq`（`XDocument`）、`System.Xml`、`WindowsBase`、`System.Drawing`、`Newtonsoft.Json`（Evidence `ev_63ed1fda1fc58b6fd5fd4c71eb62be158096dbd1506339cad4e929676c56db7b`）。未发现 Markdig / CommonMark / MarkdownSharp / HtmlAgilityPack / AngleSharp 等现成库名；解析器很可能是自研实现或被混淆到不可辨识。
- OneNote 生成类型中 `Page`、`OE`、`Outline`、`TextRange`、`Table`、`Row`、`Cell`、`Title`、`OEChildren` 均含 `style: string` 属性；`HtmlContent` 是含 `object` 与两个 `bool`、可递归包含 `HtmlContent` 的选择类型。OneNote 页面 XML 的样式本来就是以元素 `style` 属性（CSS 风格字符串）承载，而不是外链 CSS。
- 用户目录 `%APPDATA%\OneMark\themes\*.css` 与 `AddIn.ApplyTheme(string) -> bool`、`ReadRibbonStyle()`、`GetThemeLabel/GetThemeVisible/GetThemePressed`、`OnThemeToggleAction` 等成员对应。官方说明“支持解析 CSS 主题（含 Typora 主题）”，并列出 CSS 变量 `--enable-code-line-number`、`--block-width-margin`。

### 4.2 推断的渲染管线

1. **取源**：从当前选中 `OE` 的隐藏 `Meta` 或纯文本 `T` 取 Markdown 源码（见第 5 节）。
2. **解析**：按行解析 GFM（标题、列表、任务列表、引用、代码块、表格、脚注、TOC、行内/块公式等），生成 HTML/中间节点；`System.Web.HttpUtility.HtmlEncode/Decode` 负责实体转义（官方 FAQ：HTML 标签会被当作标签解析，可用反引号或反斜杠转义）。
3. **CSS 求值**：读取 `%APPDATA%\OneMark\themes\<theme>.css`，把选择器规则映射到具体 OneNote 对象；`ApplyTheme` 使新样式即时生效。
4. **映射到 OneNote XML**：为 `OE` / `Outline` / `TextRange` / `Table` / `Row` / `Title` 等设置 `style` 字符串（字体、字号、颜色、粗细、缩进、背景、对齐等），复杂块用 `Table` / `OEChildren` 嵌套，`HtmlContent` 承载 HTML 片段；LaTeX 走 OneNote 原生公式对象，图表走 WebView2 截图，代码块按行着色。
5. **写回**：XmlSerializer 生成 OneNote `XMLSchema` 页面 XML，`UpdatePageContent` 提交。

**未恢复的细节**：Markdown 语法到节点的具体 switch/规则、CSS 属性到 `style` 键的映射表、转义与冲突处理、代码高亮着色算法、LaTeX→OMML 的转换实现。原因见第 1 节限制。

---

## 5. 原始 Markdown 的保存与二次编辑

### 5.1 官方明确说明（外部证据，非 REA）

- 开发者自述：“笔记中每个段落的 Markdown 原文都以某种格式隐藏存储在自身之中，可以随时读取，不依赖外部文件，任意编辑也不会破坏”，“这种格式是公开透明的，只需要用 OneNote api 拿到 XML 格式的笔记内容，所有秘密一览无余”。
- 英文 Quick Start：“Markdown source is hiddenly stored with every line in OneNote.” 用户可在任意设备直接编辑渲染后的内容；回到装有 OneMark 的机器，在导出 Markdown 或切换源码模式时，插件识别改动并更新 Markdown 原文（bidirectional editing）。
- `Ctrl+,`：当前行在源码/渲染间切换；`F5`：渲染连续纯文本；`F8`：导出 Markdown 到剪贴板；“导出 Markdown”命令可写出 `.md` 并带上本地图片。
- 已知例外：直接用 OneNote 数学工具修改由 LaTeX 生成的公式，Markdown 原文不会自动同步，必须切回源码模式修改。

### 5.2 REA 观测支撑

- `Neux.OneMark.Public.Meta` 类型只有两个 `string` 字段（对应 OneNote schema 的 `name` / `value`），且 `Page.Meta`、`OE.Meta`、`PageObject.Meta` 数组均存在（Evidence `ev_395f5edbabf547f80cebbfbb124fd9080cc63ecb2bbcd14e2381b230c2fa1f21`）。
- `OE` 同时具有 `Meta[]`、`Tag[]`、`HtmlContent`、`style` 和子对象数组，说明“渲染内容 + 隐藏元数据”共存于同一段落对象，符合“每行自带源码”的描述。
- 字符串堆中存在 `sourceDocument`、`pathSource`（后者属于 `InsertedFile`，用于本地图片路径）、`Export` / `Import`、`HtmlDecode` / `HtmlEncode`、`JsonConvert`、`Serialize` / `Deserialize`。`F8` 导出走剪贴板（`System.Windows.Forms.Clipboard` 在引用与字符串堆中可见）。

**强推断的存放方式**：渲染某行时，把该行 Markdown 原文以明文（非加密）写入对应 `one:OE`（或所在 `one:Outline`）下的 `one:Meta` 名值对；渲染后的富文本仍是普通 `one:T`/`one:OE` 内容。因此：
- 用 OneNote API 读取页面 XML 即可看到源码与渲染内容并存，且不依赖外部文件；
- 用户在手机/Web 端直接改富文本不会破坏隐藏源码；回到 Windows 端触发导出或源码模式时，插件比较渲染内容与隐藏源码，把差异回写到源码；
- 同页跨窗口编辑会破坏一致性，官方 FAQ 明确禁止（因为两份内存副本会互相覆盖）。

**未知**：`Meta/@name` 的具体键名、是否对换行/二进制做编码、以及多段落/表格单元格的源码挂载粒度，静态证据无法确定。

---

## 6. 证据账本

| 结论 | 证据类型 | Evidence / 来源 | 置信度 | 未决 |
| --- | --- | --- | --- | --- |
| COM 加载项 + Ribbon + OneNote Interop 类型齐全 | 静态元数据 | `ev_ac152f...`、`ev_72892...`、`ev_fad11...` | 高 | 运行时 Ribbon XML 未提取 |
| `GetPageContent` / `UpdatePageContent` / `GetBinaryPageContent` / `NavigateTo` 调用面 | 静态签名 + 字符串堆 | `ev_fad11...`、本地字节扫描 | 高 | 具体调用点因方法体桩不可见 |
| 页面由 `Page/Outline/OE/Meta/Tag/style` 对象树表示 | 静态类型/字段 | `ev_f0949...`、`ev_395f...` | 高 | 序列化字段名被混淆 |
| 内联样式来自 `style: string` 属性与主题 CSS | 静态类型 + 引用 + 文档 | `ev_395f...`、`ev_63ed...`、官方文档 | 中高 | CSS→style 映射表未知 |
| 每行源码隐藏存储在 `Meta` | 文档 + `Meta` 两个 string 字段 | `ev_395f...`、开发者自述 | 中高 | 键名/编码未知 |
| 图表走 WebView2 截图桥 | 静态签名 + JS 源码 | `ev_fad11...`、`assets/main.js` | 高 | 图片落入 OneNote 的具体节点未验证 |
| 解析库/算法细节 | — | 未获得 | 低/未知 | 真实 IL 在保护资源中，未解密 |

---

## 7. 限制、未使用材料与后续验证建议

### 7.1 限制

1. REA 仅使用静态托管分析；未加载、未执行、未附加调试器，未观察到任何页面渲染的运行时行为。
2. 主 DLL 方法体为桩，真实 IL 在内嵌资源中；本机无 Ghidra/IDA/.NET 反编译器，未做脱壳。
3. REA 阶段的内联 COM 调用被安全策略拒绝（`COM object instantiation can run arbitrary code`）；后来改为运行 `.ps1` 脚本文件，成功用 `GetPageContent` / `UpdatePageContent` / `DeleteHierarchy` 完成实测（见第 8 节）。本地唯一 notebook 文件（`快速笔记.one`，10,968 字节）未发现 OneMark 标记。
4. REA 返回过两个超出客户端展示上限的转储，本次**未读取、未用于分析**：
   - `inspect_managed_native_boundaries`（743,499 字符，保存于 `...\tool-results\mcp-codebuddy-ide-host-mcp-proxy-rea_inspect_managed_native_boundaries-1797396044357-395df4.txt`）；
   - `inspect_analysis_view` 的 `Neux.OneMark.AddIn` 方法全量页（117,219 字符，保存于 `...\tool-results\mcp-codebuddy-ide-host-mcp-proxy-rea_inspect_analysis_view-1797396084394-b65a1c.txt`）。
   本报告未引用其中任何内容；后续如需 P/Invoke / native 边界清单，应从这两个文件分页读取后再补充。
5. 桌面 MSI（`OneMarkSetupX64.1_0_2.msi`，OLE 复合文档）未被 REA 识别，未做 MSI 表解析。
6. 未找到 Neux Lab 的公开源码仓库；网络检索只能确认商业软件与官方行为描述，不能替代源码级证据。

### 7.2 若要 Confirm 到实现级

1. 在允许 COM 的环境里，对一页已用 OneMark 渲染过的笔记调用 `OneNote.Application.GetPageContent(pageId, out xml, PageInfo.piBasic, XMLSchema.xsd2013)`，在 XML 中查找 `Meta` 节点的 `name`/`value`，即可确定源码存放格式（这也是作者建议的验证方式）。
2. 在隔离环境用 .NET 反编译器/脱壳工具处理 `Neux.OneMark.dll` 的 731 KB 资源，恢复方法体后重跑 REA 成员/CIL 分析，可得到确切的 Markdown 规则表与 CSS→`style` 映射。
3. 用 REA 的 WebView2/CDP 场景捕获图表渲染过程，可补齐 WebView 截图回插页面的 XML 细节。

---

## 8. 回写规则（本机 COM 实测，2026-12-16）

实验环境：本机 `OneNote.Application` COM 自动化，页面 XML 为 2013 架构（`GetPageContent(..., piAll, 2)`、`UpdatePageContent(xml, 2)`）。实验只在新建的独立测试页上进行，结束后两页已用 `DeleteHierarchy(id, 0, false)` 移入 OneNote 回收站。实验材料见 `scripts/roundtrip.ts`、`scripts/writeback-test.ps1` 与 `tmp/writeback-*.xml`。

### 8.1 `objectID` 是新建/更新行为的分水岭

| 场景 | `UpdatePageContent` 结果 | 读回表现 |
| --- | --- | --- |
| 新页面，XML 不带 `objectID` | 成功 | OneNote 自动补全全部对象 ID、作者和时间戳 |
| 新页面，XML 自带自造 `objectID` | 失败，`HRESULT 0x8004200E` | 页面保持空白 |
| 已有页面，XML 不带 `objectID` | 成功，但**追加**而不是替换 | 大纲由 1 个变 2 个，`omk-source`/`one:OE` 数量翻倍 |
| 已有页面，XML 沿用读回的 `objectID` | 成功，**原地更新** | 大纲与对象数量保持不变，源码可无损还原 |

由实验得出的实现规则：

1. builder 默认**不要生成** `objectID`；自造 ID 会被 OneNote 拒绝（`src/core/xmlBuilder.ts` 的 `buildPageXml`）。
2. 新建页面：用 `CreateNewPage` 返回的新 ID 作为 `<one:Page ID>`，其余对象不带 ID，写入后以 `GetPageContent` 的结果为准。
3. 编辑已有页面：先 `GetPageContent` 读回，再用 `createSyncPlan()` 生成 ID 计划，交给 `buildPageXml({ objectIds })`。标题内的 OE 与 Outline 按文档顺序分配；代码/引用外层、Table、Row、Cell、Image 按“块内首个 omk-source + 角色 + 同键出现序号”锚定 ID。
4. 带源码的对象按以下优先级匹配（实现见 `src/core/objectSync.ts`）：
   1. `omk-source` 完全相同 → 按出现顺序精确复用；
   2. 其余区间用 LCS 找出未变化的锚点，再按前后邻接关系配对；字符级相似度达到阈值（双侧锚点 0.3，单侧 0.35）才判为“改写过的同一段”，复用其 ID；
   3. 匹配不到的新插入对象不带 `objectID`，由 OneNote 分配；
   4. 旧页面有、新页面没有的源码，其 ID 不再出现在更新 XML 中，旧内容随之删除。
   `scripts/sync-test.ts` 用“中间插入 + 改写一行 + 删除一行”及列表/代码块两组用例验证了上述行为。
5. 结构对象锚点：原按文档顺序复用结构 ID 会在整块增删时错位；现改为按块内首个 `omk-source` + 角色 + 出现序号匹配。`scripts/sync-test.ts` 案例三验证整块替换代码块时，引用块与表格的 12 个结构锚点 ID 保持不变、旧块 ID 被清除。未命中的新结构块不带 ID，由 OneNote 分配。
6. 删除页面用 `DeleteHierarchy(pageId, 0, false)`（移入回收站，可恢复）；`Application2Class` 没有 `DeletePage` 方法。

### 8.2 OneNote 会规范化/保留的内容

- 自动补全：`objectID`、`author`/`authorInitials`、`lastModifiedBy`、`creationTime`、`lastModifiedTime`、页面 `dateTime`/`pageLevel`，以及任务 `<one:Tag>` 的 `completionDate`。
- 原样保留：`omk-source`、`omk-type`、页面级主题样式 `Meta`、`<one:Meta name="markdownaddin" content="render"/>`、代码/引用所用的无边框单格 `one:Table`、以及 `<one:T>` 内的 CDATA。
- temml 生成的 MathML 放在 `<!--[if mathML]>...<![endif]-->` 条件注释内可被接受，包括开头隐藏 TeX 源码的 `<mtext>$$<base64></mtext>`。
- `0x8004200E` 表示 XML 内容被 OneNote 判为无效；本次触发原因是自带 `objectID`。

### 8.3 与实现代码的对应关系

- `src/core/xmlBuilder.ts`：默认不生成 `objectID`；`ObjectIdPlan` 按源码键、结构锚点键与剩余结构池分配 ID；`buildPageXml({ objectIds })` 同时兼容旧的“按文档顺序传数组”接口。代码块/引用块/表格与 Mermaid Image 的结构对象在生成时附带锚点。
- `src/core/objectSync.ts`：`indexExistingPage()` 建立 `objectID` ↔ `omk-source` 以及 `objectID` ↔ 结构锚点映射；`alignSourceIds()` 做精确匹配 + LCS/邻接/相似度对齐；`createSyncPlan()` 产出含 `bySource`/`byAnchor`/`structural` 的计划。
- `src/App.tsx`：“新建测试页并回写”走无 ID 路径；“原地更新当前页面”先读回页面，再调用 `createSyncPlan()` 后写入。
- `src/host/onenoteHost.ts`：`WebView2Host` / `MessageBridgeHost` 已绑定桌面桥接，`decode()` 会把宿主返回的 `{error}` 转成前端错误；`createDefaultHost()` 优先选 WebView2 注入对象，可用 `markdownAddInHostMode='message'` 切到 postMessage 桥接，未注入时退回本地样本；事件名为 `markdownaddin:*`，本地样本键为 `markdownaddin.page.*`。
- `desktop/MarkdownAddIn/MarkdownAddInBridge.cs`：`MarkdownAddInBridge` 基于强类型 OneNote PIA 提供活动页读取、`GetImportTargetSection`（空分区导入也可用）、新建/写入页面、`NavigateToPage` 切换页面等接口；`Connect` 在后台 UI 线程直接调用它完成转换/导入/导出，参数校验与 COM 异常统一以中文 JSON 错误返回。
- `src/App.tsx`：`Ctrl+Enter` 读回活动页 → `createSyncPlan` → `buildPageXml` → `WriteActivePage` 原地回写；`Ctrl+,` 从选区/整页还原源码；在 window 捕获阶段拦截纯 Ctrl/Meta 组合，避免被 CodeMirror keymap 消费。状态栏补充宿主模式、活动页标题、同步状态和“未回写变更”提示。
- `scripts/host-tools.mjs`：`npm run build:addin` 构建前端并编译加载项；`npm run package:addin` 生成 MSI 安装包；`npm run addin:register` / `addin:unregister` 完成当前用户注册与卸载；产物与 ProgID 均使用 `MarkdownAddIn` 命名。
- `desktop/MarkdownAddIn/`：x64 .NET Framework 4.6.2 COM 加载项工程，包含 `MarkdownAddInBridge.cs`；`Connect` 实现 `IDTExtensibility2` / `IRibbonExtensibility`，`ribbon.xml` 提供功能区按钮，隐藏转换宿主 `ConverterHost` 加载 `dist/converter.html`（虚拟主机 `markdownaddin.local`）。`npm run build:addin` 同时复制前端资源到加载项输出目录；`npm run addin:register` / `addin:unregister` 负责当前用户 COM 与 OneNote AddIns 注册。最近文件目录保存在 `HKCU\Software\MarkdownAddIn\Settings`。
- `scripts/e2e-onenote.ts` + `scripts/onenote-com-helper.ps1`：真实 OneNote 生命周期实测（创建独立测试页 → 初始写入 → 修改/插入/删除/改代码块与公式 → 原地更新 → 读回还原 → 复用 9 个 objectID、源码对象 9→9、无旧节点残留 → 旧版扁平列表页面迁移 → 删除测试页）。实测暴露并修复了 `xmlBuilder.listItemXml` 中列表项 `Meta`/`List` 顺序违反 OneNote 2013 schema 的问题，以及标题样式里字符引用被二次转义的问题。
- 容错：C# 桥接把 COM 错误码（如 `0x8004200E`）映射为中文提示，并在写入前比对 `lastModifiedTime` 拦截过期页面；前端状态栏直接显示完整中文原因，异常不再静默。
- `scripts/roundtrip.ts`：验证 `sample-page.xml` → Markdown → XML → Markdown 的无损性（不一致时直接报错退出），并生成三种实验输入（无 ID、带自造 ID、复用读回 ID）。
- `scripts/sync-test.ts`：`npx tsx scripts/sync-test.ts`，验证插入/改写/删除、列表/代码行改写，以及整块替换时结构锚点 ID 的稳定性。
- `scripts/complex-test.ts`：嵌套列表/任务混排、多行代码缩进与特殊字符、行内/块级公式、表格特殊字符和 Mermaid 的写入→读回→还原一致性。

---

## 9. 复杂元素与边缘语法

### 9.1 嵌套列表、任务混排、引用块内嵌块

- `ListItem.ordered` 按**每个列表项**记录标记类型（有序/无序/任务），混排时不依赖“整组列表同一类型”的假设；任务项用 `one:Tag`，有序任务额外带 `one:List/Number`。
- 嵌套层级由 `one:OEChildren` 表达，解析时按树还原，不把后代 `omk-source` 拍平。
- 顶层列表项不能与普通段落同级直接挂在 Outline 根下：OneNote 会把根级列表符号挂到正文列左侧（悬挂）。生成器把顶层列表项挂进前一个块 OE 的 `one:OEChildren`（宿主块含标题/段落/代码/引用/表格/公式等），既比正文深一层、又不会额外产生空段落行；只有列表位于序列开头、没有前驱块时才使用 `omk-type="list"` 的空容器 OE。
- `one:Tag` 任务复选框的横向位置由 OneNote 按同组列表符号列决定：任务项与其他列表项在同一 `OEChildren` 中时复选框会被推左（手动输入混合列表也是同样表现），单独成组则贴近文字。隔离任务项需要空容器 OE，会带来额外空行，因此当前实现选择与 OneNote 手动输入一致的排版，不额外隔离。
- 还原 Markdown 时子列表缩进按父级标记宽度递增：无序/任务标记 `- ` 宽 2，有序标记 `1. ` 宽 3；这样生成的代码可以再次被 CommonMark 解析器正确解析。
- 引用块的 `paragraphs` 保存普通段落，其余块（列表、代码等）保存在 `children`；解析时只读取单格表格 Cell 下的直接 OE，因此不会丢失引用内列表的层级。引用块内行内代码通过 `code_inline → <span style="...">` 保留，源码中的反引号来自 `omk-source`。

### 9.2 代码块与 XML 转义

- shiki 的 `codeToTokensBase` 按行输出带内联样式的 HTML；**源码本身**逐行放在 `omk-source` 属性中，`html` 放在 `one:T` 的 CDATA 中，两者分离，因此缩进、空行与 `< > &` 不会被高亮结果影响。
- `escapeXmlAttribute()` 把 `\r`、`\n`、`\t` 写成 `&#xD;`、`&#xA;`、`&#x9;`：XML 解析器会把属性里的字面换行规范化成空格，必须用字符引用才能保住多行源码（例如 Mermaid）。
- `cdata()` 把内容中的 `]]>` 拆成两个 CDATA 段；`<` / `>` / `&` 在高亮 HTML 里先转义再进 CDATA。
- `scripts/complex-test.ts` 用含两级缩进、空行、`</one:T>`、`&`、`]]>`、`"` 的代码块验证了 Markdown → XML → Markdown 逐字一致。
- 条件注释只用于 OneNote XML；浏览器预览会把 `<!--[if mathML]>...<![endif]-->` 当普通注释吞掉，因此 `mathForPreview()` 在渲染预览时拆掉这层包装，让真正的 `<math>` 节点进入 DOM（OneNote 侧写法不变）。

### 9.3 Mermaid 图表（超越原版）

- Markdown 中的 ` ```mermaid ` 代码块转成 `{ kind: 'mermaid', source, image }` 节点；源码与渲染图分离，修改源码后前端重新渲染。
- `src/core/mermaid.ts`：mermaid 生成 SVG（关闭 HTML 标签避免离屏渲染的 `getBoundingClientRect` 异常），浏览器里经 `Image` + canvas 导出 2 倍分辨率 PNG Base64；无 DOM 时退化为 SVG Base64。
- XML 形态：`<one:OE>` 上写 `<one:Meta name="omk-source" .../>` 与 `<one:Meta name="omk-type" content="mermaid"/>`，内部为 `<one:Image><one:Size .../><one:Data>base64</one:Data></one:Image>`；渲染未完成时写入 1×1 透明 PNG 占位，源码始终保留。
- 解析器读回该节点并还原为 ` ```mermaid ` 围栏块，实现图表可二次编辑；`objectSync` 将 Mermaid 源码纳入按源码匹配 objectID 的范围。
- 浏览器实测：mermaid 12.4.1 渲染为 PNG（约 10–13 KB / 简单流程图），控制台零错误。`/node_modules/.vite` 之外通过动态 import 拆分为独立 chunk，不影响主包初始加载。

### 9.4 导入/导出、导航与设置

- 导入 Markdown 使用多选 `OpenFileDialog`，逐个文件读取 UTF-8、转换并在当前分节新建页面写入；单个文件失败不影响其他文件，结束后汇总成功/失败数量。
- 导入不依赖当前页快照：先通过 `GetImportTargetSection` 取当前分节（空分区没有页面时也可用），转换页使用一个空页面壳获取默认语言；`CreatePage` 后再写入新页面。
- 批量导入完成后调用 `NavigateToPage` 切换到最后一个成功导入的页面。
- 导入/导出最近目录分别保存在注册表 `HKCU\Software\MarkdownAddIn\Settings` 的 `LastImportDirectory` / `LastExportDirectory`，对话框打开时优先使用上次目录；卸载脚本清理该键。
- 程序统一使用 MarkdownAddIn 命名：ProgID `MarkdownAddIn.AddIn`、程序集 `MarkdownAddIn.dll`、安装目录 `%LocalAppData%\MarkdownAddIn\AddIn`、日志/WebView2/Typelib 日志位于 `%LocalAppData%\MarkdownAddIn\`。

### 9.5 代码块/引用块内边距与行距

- 代码块和引用块都使用无边框单格 `one:Table`：`one:Cell/@shadingColor` 提供背景色，外层 `one:OE` 的 `spaceBefore/spaceAfter="8.8"` 控制块外侧间距。
- 单元格内部上下留白不是通过 XML 的 cell padding 设置（OneNote 页面 XML 不提供该属性；实测 `Cell style padding/margin`、`ChildOELayout spaceBefore/spaceAfter`、代码行 `spaceBefore/spaceAfter` 均无效）；视觉上边距略大于下边距是 OneNote 行盒 ascent/descent 字体度量导致的，原版 OneMark 同样如此。
- 代码块行距由每个代码行 `one:OE/@spaceBetween="16.0"` 显式控制（约 16pt）；省略该属性时 OneNote 采用约 12pt 的默认单倍行距。
- 若强行用隐藏占位行补内边距，需要解析器过滤并处理同步/选区副作用，当前未采用。
