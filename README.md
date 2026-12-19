# MarkdownAddIn

在 OneNote 页面中直接编辑和转换 Markdown 的 COM 加载项：将 Markdown 源码**原地渲染**为 OneNote 排版，或将已渲染内容**原地还原**为 Markdown 源码，并支持 Markdown 文件的导入与导出。

![MarkdownAddIn 在 OneNote 中渲染 Markdown 的效果](docs/images/readme-sample.png)

加载项通过隐藏的 WebView2 完成 Markdown 与 OneNote 页面 XML 之间的转换，再由 COM 写回当前页面。渲染时会在页面中写入 `omk-source` 等元数据并按锚点复用 `objectID`，因此重复转换、修改、插入或删除内容时都能增量同步，不会重复追加整页内容。

## 功能特性

- 在 OneNote 功能区添加 **Markdown** 选项卡，提供全部转换、全部还原、转换选区、还原选区、导入 Markdown、导出 Markdown 六个操作。
- 支持标题、段落、行内样式、链接、列表与任务列表、引用块、表格、代码块（语法高亮）、行内/块级数学公式和 Mermaid 图表。
- 导入 Markdown 支持一次选择多个文件批量导入、在没有任何页面的空分区导入，导入完成后自动切换到最后一个导入的页面。
- 导入/导出文件对话框会记住上次使用的目录（保存在当前用户注册表，不额外写配置文件）。
- 整页转换时复用现有 `objectID`，保持 OneNote 页面结构稳定。
- 选区转换支持同一层级的连续内容块，也支持首尾段落的局部文字选区。
- 全程不弹出独立编辑器窗口，转换宿主窗口位于屏幕外，不抢占 OneNote 焦点。
- 不依赖 .NET 8 运行时；加载项目标框架为 .NET Framework 4.6.2。

## 环境要求

- Windows 10/11 x64。
- 64 位 OneNote 桌面版（COM 读写依赖桌面客户端，网页版不可用）。
- Node.js `^20.19.0 || >=22.12.0`（Vite 8 的要求）。
- .NET SDK（.NET 8 或更新版本），**构建时需要**。
- .NET Framework 4.6.2，运行加载项的目标机器需要（Windows 10/11 已自带）。
- Microsoft Edge WebView2 Runtime，用于承载隐藏的转换页面；Win11 / 新版 Win10 通常已内置。

请确保 `dotnet` 在 `PATH` 中。

## 安装依赖

```powershell
npm install
```

## 构建加载项

```powershell
npm run build:addin
```

该命令依次执行：

1. 前端构建：`tsc --noEmit && vite build`，输出到 `dist/`；
2. 编译 64 位 .NET Framework 4.6.2 COM 加载项（Release 配置）；
3. 校验生成的加载项程序集为 x64，并确认 OneNote PIA 已随程序集输出；
4. 将 `dist/` 复制到加载项输出目录（`index.html`、`converter.html` 与静态资源）。

加载项编译产物位于 `desktop/` 下加载项工程的 `bin/Release/net462/` 目录，包含加载项程序集、OneNote PIA、WebView2 等依赖以及 `dist/`。

`ribbon.xml` 会作为嵌入资源编译进加载项程序集，为功能区提供 Markdown 选项卡。

## 功能区操作

安装或注册加载项后，OneNote 顶部功能区会出现 **Markdown** 选项卡，包含两组按钮。

### Markdown 原地转换

| 按钮 | 说明 |
| --- | --- |
| **全部转换** | 读取当前页的 Markdown 源码，整页渲染为 OneNote 排版；若页面已有可匹配的 `objectID`，会按锚点增量复用。 |
| **全部还原** | 将当前页已渲染的内容还原为 Markdown 源码原文。 |
| **转换选区** | 只把选中的 Markdown 源码转换为 OneNote 排版，其余页面内容保持不变。 |
| **还原选区** | 只把选中的已渲染内容块还原为 Markdown 源码，其余页面内容保持不变。 |

### Markdown 文件

| 按钮 | 说明 |
| --- | --- |
| **导入 Markdown** | 选择一个或多个本地 `.md` / `.markdown` 文件，为每个文件在当前分节新建页面，以文件主文件名作为页面标题并立即渲染；导入完成后自动切换到最后一个导入的页面。支持空分区批量导入。 |
| **导出 Markdown** | 将当前页内容还原出的 Markdown 源文保存为本地 `.md` 文件。页面没有可提取源码时会提示无法导出。 |

### 选区规则

- 选区操作要求先在 OneNote 中选中内容。
- 整块转换/还原要求选区位于同一层级且连续。
- 转换选区时，如果选中的是段落内的局部文字，仅首尾段落允许局部选中，中间内容块需要完整选中。
- 还原选区要求选区中包含完整的已转换内容块。

## 生成 MSI 安装包

```powershell
npm run package:addin
```

该命令会先构建前端和加载项，再将载荷与安装脚本打包为 MSI。输出目录：`release/MarkdownAddIn/`

- `MarkdownAddIn.msi`：当前用户级别的标准 MSI 安装包，双击即可安装；无需管理员权限，可在“应用和功能”中卸载。
- `payload/`：打包时暂存的载荷，包含加载项程序集、依赖 DLL、`dist/` 与安装脚本。
- `SHA256SUMS.txt`：所有载荷文件的 SHA-256，用于核对安装包完整性。
- `MarkdownAddIn.wixpdb`：WiX 生成的调试符号文件，仅用于打包诊断，不需要分发。

MSI 使用 WiX 5 生成，工具版本固定在仓库的 `.config/dotnet-tools.json` 中。首次打包前若工具尚未还原，请先执行：

```powershell
dotnet tool restore
```

安装器会把文件安装到当前用户的本地应用数据目录 `%LocalAppData%\MarkdownAddIn\AddIn`，并直接写入 `HKCU` 注册表完成 COM 与 OneNote 加载项注册（ProgID `MarkdownAddIn.AddIn`、类 `MarkdownAddIn.Connect`），不调用 `regsvr32`，也不需要管理员权限。针对 Click-to-Run Office 虚拟化 TypeLib 的问题，安装/卸载时会通过隐藏脚本补齐或清理当前用户下缺失的 TypeLib 注册项，不会覆盖其他软件的注册信息。

未签名的 `.msi` 与加载项程序集可能被部分杀毒软件启发式误报。如遇报警，请先记录文件名与病毒名，再用 `SHA256SUMS.txt` 与源码核对，确认是本仓库产物后再决定是否加白名单或提交误报。

## 本地注册与卸载

开发时可以直接注册最新构建产物（需要 **64 位 PowerShell**，写入 `HKCU`，无需管理员权限）：

```powershell
npm run addin:register
npm run addin:unregister
```

也可以直接运行脚本：

```powershell
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\register-addin.ps1
powershell -NoProfile -ExecutionPolicy Bypass -File scripts\unregister-addin.ps1
```

注册脚本会：

- 检查当前进程为 64 位，并校验 OneNote 与 OneNote PIA 的位数配置为 x64；
- 检查加载项程序集的 PE 机器码为 x64，不是 x64 时直接拒绝注册；
- 以经典 .NET Framework COM 宿主（`mscoree.dll`）方式写入当前用户的 `HKCU` 注册表项；
- 写入 OneNote 加载项注册项（`LoadBehavior=3`、`FriendlyName=Markdown`、`Description`）；
- 调用 `scripts/register-office-typelibs.ps1` 补齐当前用户缺失的 Office TypeLib 注册项。

卸载脚本会删除上述当前用户的 COM、加载项注册项。完整卸载脚本 `scripts/uninstall-addin.ps1` 还会清理 TypeLib 注册项并删除安装目录中的文件。

WebView2 用户数据目录固定在 `%LocalAppData%\MarkdownAddIn\WebView2`，不会写入安装目录。加载项运行日志写入 `%LocalAppData%\MarkdownAddIn\addin.log`，TypeLib 注册日志写入 `%LocalAppData%\MarkdownAddIn\registered-typelibs.json`；“导入 Markdown / 导出 Markdown”最近使用的目录记录在当前用户注册表 `HKCU\Software\MarkdownAddIn\Settings`（`LastImportDirectory` / `LastExportDirectory`），下次打开文件对话框会回到该目录，不额外写配置文件。

## 在 OneNote 中启用与验证

1. 执行 `npm run build:addin` 编译后运行 `npm run addin:register`；或在目标机器上安装 `release/MarkdownAddIn/MarkdownAddIn.msi`。
2. 完全退出所有 OneNote 窗口，重新启动 64 位 OneNote 桌面版。
3. 打开 `文件 → 选项 → 加载项`，在“管理”下拉框选择 **COM 加载项**，点击“转到”。
4. 确认 **Markdown** 已勾选（`LoadBehavior=3` 时通常默认勾选），确定后按提示重启 OneNote。
5. 顶部功能区应出现 **Markdown** 选项卡，包含“全部转换 / 全部还原 / 转换选区 / 还原选区 / 导入 Markdown / 导出 Markdown”。
6. 新建页面并输入一段 Markdown 源码，点击 **全部转换**，确认页面变为 OneNote 排版内容且没有重复追加。
7. 点击 **全部还原**，确认页面恢复为 Markdown 源码；修改源码后再次点击 **全部转换**，确认页面结构稳定。
8. 测试选区操作：选中部分源码点击 **转换选区**，再选中渲染结果点击 **还原选区**。
9. 打开已有页面点击 **导出 Markdown**，确认可保存为 `.md` 文件；再用 **导入 Markdown** 选择一个或多个文件（也可在新建的空分区里测试），确认当前页面保持不变，在同一分节出现以文件主文件名命名的渲染页面，并自动切换到最后一个导入的页面。
10. 验证卸载：在“应用和功能”中卸载 **MarkdownAddIn**，或运行 `npm run addin:unregister`，重启 OneNote 后选项卡应消失；MSI 卸载后安装目录也应移除。

## 开发与调试

### 前端本地预览

```powershell
npm run dev
```

浏览器打开 Vite 输出的地址即可使用 `src/App.tsx` 的本地样本界面（读取 `sample-page.xml`），不连接真实 OneNote。

### 加载项联调 Vite 热更新

默认情况下，加载项从程序集同目录的 `dist/converter.html` 加载隐藏转换页。调试前端时可以让转换页直接加载 Vite 开发服务器：

1. 运行 `npm run dev`；
2. 设置环境变量 `MARKDOWN_ADDIN_URL=http://127.0.0.1:5173/converter.html`；
3. 启动 OneNote 触发功能区操作，转换页将使用 Vite 热更新版本。

正常安装发布版不需要设置该变量，会自动使用随包部署的 `dist/converter.html`。

## 测试

```powershell
npm test           # 桥接契约、转换页消息、同步计划、复杂排版、往返还原、原地转换、全局快捷键
npm run test:e2e   # 真实 OneNote COM 端到端：建页→增量更新→校验→旧版列表迁移→删页
```

- `npm run build` 只做类型检查和前端打包。
- 端到端测试需要本机已打开 64 位 OneNote 桌面版，并在结束后删除测试页。
- 另有 `scripts/inplace-test.ts` 用于验证整页/选区原地转换与导入导出的纯 XML 往返逻辑，包括列表挂在标题/代码/引用/表格/公式后的选区还原、空分区导入占位页等场景。
- `scripts/roundtrip.ts` 在 Markdown → XML → Markdown 不一致时会直接报错退出；`scripts/sync-test.ts` 额外验证开头列表容器锚定与复用。

## 已知 OneNote 排版限制

- 顶层列表项会挂在前一个内容块 OE 的 `one:OEChildren` 中（没有前驱块时退回 `omk-type="list"` 容器），比正文深一层以避免列表符号悬挂；任务列表的 `one:Tag` 复选框与其他列表项同组时按 OneNote 原生规则排布，和手动输入一致。
- 代码块/引用块的深色/浅色背景来自单格表格单元格，单元格内部上下留白和其中文字与背景边缘的视觉差异主要由 OneNote 行盒与字体度量决定；页面 XML 没有可用的单元格 padding 属性，不宜用隐藏占位行强行补丁。
- 代码块行距由代码行 `one:OE` 的 `spaceBetween="16.0"` 显式控制；省略时 OneNote 采用约 12pt 的字体默认行距，显式 16.0 约 16pt。

## 主要目录

- `src/core/`：Markdown 解析、OneNote XML 构建/解析、结构锚点同步计划、原地转换逻辑。
- `src/converter.ts` / `converter.html`：无界面转换页，由加载项在隐藏 WebView2 中加载。
- `src/App.tsx` / `index.html`：本地样本预览界面。
- `src/host/onenoteHost.ts`：宿主通信类型与实现。
- `desktop/MarkdownAddIn/`：OneNote COM 加载项源码，包含功能区定义、内嵌 WebView2 转换宿主、COM 桥接与 OneNote 读写逻辑。
- `scripts/host-tools.mjs`：加载项构建、MSI 打包与注册/卸载命令。
- `scripts/`：注册脚本、端到端测试、同步/复杂排版/往返/快捷键等测试脚本。

## 故障排查

- **功能区没有 Markdown 选项卡**：确认已注册加载项、OneNote 为 64 位桌面版，并完全退出 OneNote 后重启；可在“COM 加载项”对话框确认 **Markdown** 已勾选。
- **提示转换页加载失败或缺少 `dist/converter.html`**：确认已安装 WebView2 Runtime，并重新执行 `npm run build:addin`。
- **转换报错**：查看 `%LocalAppData%\MarkdownAddIn\addin.log` 获取详细日志；常见原因是当前没有打开活动页面、选区不连续、选区不含已渲染内容，或页面处于不可转换状态。
- **MSI 安装失败或被安全软件拦截**：确认系统为 64 位、OneNote 为 64 位，并参考上文 `SHA256SUMS.txt` 校验与误报说明。
