/**
 * OneNote 修改回写测试（P1 文本修改 + P2 结构变化）。
 *   npx tsx scripts/writeback-test.ts
 *
 * 用脚本模拟 OneNote 读回与编辑：在保留 omk-source 的情况下修改 one:T、增删改块结构，
 * 验证还原 Markdown 时会保留 OneNote 中的修改，而未修改/不支持的块保持原源码。
 */
import assert from 'node:assert/strict'
import { JSDOM } from 'jsdom'
import { markdownToNodes, nodesToPreviewHtml } from '../src/core/markdown'
import { buildPageXml } from '../src/core/xmlBuilder'
import { metaValue, parseOneNotePage, type ParseXml } from '../src/core/xmlParser'
import { runInPlaceConversion } from '../src/core/inPlace'

const dom = new JSDOM('')
;(globalThis as unknown as { XMLSerializer: unknown }).XMLSerializer = dom.window.XMLSerializer
const parse: ParseXml = (xml) => new dom.window.DOMParser().parseFromString(xml, 'application/xml') as unknown as Document
const ONE = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
const pageId = '{33333333-3333-4333-8333-333333333333}{1}{B0}'

async function renderXml(markdown: string): Promise<string> {
  return buildPageXml(await markdownToNodes(markdown), { pageId, name: 'writeback-test' })
}

/** 在生成页面中定位 omk-source 对应的 OE，替换其 one:T 显示 HTML（模拟 OneNote 中的编辑结果）。 */
function replaceRenderedHtml(xml: string, source: string, html: string, occurrence = 0): string {
  const doc = parse(xml)
  const matching = Array.from(doc.getElementsByTagNameNS(ONE, 'OE')).filter((oe) => metaValue(oe, 'omk-source') === source)
  const oe = matching[occurrence]
  assert.ok(oe, `测试前提失败：没有找到 omk-source=${JSON.stringify(source)} 的第 ${occurrence + 1} 个 OE`)
  const text = Array.from(oe!.children).find((child) => child.localName === 'T')
  assert.ok(text, `测试前提失败：OE 缺少 one:T（${source}）`)
  while (text!.firstChild) text!.removeChild(text!.firstChild)
  const cdata = doc.createCDATASection(html)
  text!.appendChild(cdata)
  const serializer = new dom.window.XMLSerializer()
  return serializer.serializeToString(doc)
}

function restore(xml: string) {
  return parseOneNotePage(xml, parse)
}

/** 解析页面 XML、执行 DOM 修改并重新序列化（模拟用户在 OneNote 中增删改结构）。 */
function mutatePage(xml: string, mutate: (doc: Document) => void): string {
  const doc = parse(xml)
  mutate(doc)
  return new dom.window.XMLSerializer().serializeToString(doc)
}

function importFragment(doc: Document, fragmentXml: string): Element {
  const fragmentDoc = parse(`<one:Root xmlns:one="${ONE}">${fragmentXml}</one:Root>`)
  const node = fragmentDoc.documentElement.firstElementChild
  assert.ok(node, '测试前提失败：片段 XML 为空')
  return doc.importNode(node!, true) as Element
}

function bodyOeChildren(doc: Document): Element {
  const outline = doc.getElementsByTagNameNS(ONE, 'Outline')[0]!
  const children = Array.from(outline.children).find((child) => child.localName === 'OEChildren')
  assert.ok(children, '测试前提失败：页面没有 Outline/OEChildren')
  return children!
}

function directOes(parent: Element): Element[] {
  return Array.from(parent.children).filter((child) => child.localName === 'OE')
}

function findListContainer(doc: Document): Element {
  const container = Array.from(doc.getElementsByTagNameNS(ONE, 'OE')).find(
    (oe) => metaValue(oe, 'omk-type') === 'list',
  )
  assert.ok(container, '测试前提失败：没有找到顶层列表容器')
  const children = Array.from(container!.children).find((child) => child.localName === 'OEChildren')
  assert.ok(children, '测试前提失败：列表容器没有 OEChildren')
  return children!
}

function insertBodyOe(xml: string, fragmentXml: string, index: number): string {
  return mutatePage(xml, (doc) => {
    const children = bodyOeChildren(doc)
    const oes = directOes(children)
    const anchor = oes[index] ?? null
    children.insertBefore(importFragment(doc, fragmentXml), anchor)
  })
}

function editListItemOes(xml: string, mutate: (doc: Document, oes: Element[], parent: Element) => void): string {
  return mutatePage(xml, (doc) => {
    const parent = findListContainer(doc)
    mutate(doc, directOes(parent), parent)
  })
}

function editCodeLineOes(xml: string, mutate: (doc: Document, oes: Element[], parent: Element) => void): string {
  return mutatePage(xml, (doc) => {
    const codeOe = Array.from(doc.getElementsByTagNameNS(ONE, 'OE')).find((oe) =>
      (metaValue(oe, 'omk-type') ?? '').startsWith('code-'),
    )
    assert.ok(codeOe, '测试前提失败：没有找到代码块 OE')
    const table = Array.from(codeOe!.children).find((child) => child.localName === 'Table')
    const row = table && Array.from(table.children).find((child) => child.localName === 'Row')
    const cell = row && Array.from(row.children).find((child) => child.localName === 'Cell')
    const parent = cell && Array.from(cell.children).find((child) => child.localName === 'OEChildren')
    assert.ok(parent, '测试前提失败：代码块表格单元格没有 OEChildren')
    mutate(doc, directOes(parent!), parent!)
  })
}

function editTableRows(xml: string, mutate: (doc: Document, table: Element) => void): string {
  return mutatePage(xml, (doc) => {
    const table = doc.getElementsByTagNameNS(ONE, 'Table')[0]
    assert.ok(table, '测试前提失败：没有找到表格')
    mutate(doc, table!)
  })
}

// 1. 未修改：OneNote 改写 HTML 分段（字体拆分、换行换行在 style 属性中）后仍保持原文，不产生 warning
{
  const markdown = ['普通段落 ABC', '富文本 **粗体** 和 *斜体* 和 `行内代码` 和 [链接](https://example.com)'].join('\n\n')
  let xml = await renderXml(markdown)
  xml = replaceRenderedHtml(
    xml,
    '普通段落 ABC',
    `<span\r\nstyle='font-family:"Microsoft YaHei"'>普通段落</span><span style='font-family:Calibri'> ABC</span>`,
  )
  const parsed = restore(xml)
  assert.equal(parsed.markdown, markdown, 'HTML 规范化后未修改段落应保持原 Markdown')
  assert.deepEqual(parsed.warnings, [], '未修改页面不应产生回写 warning')
}
{
  const source = '富文本 **粗体** 和 *斜体* 和 `行内代码` 和 [链接](https://example.com)'
  const xml = await renderXml(source)
  // 真实 OneNote 读回会按字体拆分 span，并把空格挪到相邻 span 内；文本内容不变时应判定为未修改
  const normalized = replaceRenderedHtml(
    xml,
    source,
    `<span style='font-family:"Microsoft YaHei"'>富文本 </span><span style='font-weight:bold'>粗体 </span><span>和 </span><span style='font-style:italic'>斜体 </span><span>和 </span><span style='color:#C7254E'>行内代码 </span><span>和 </span><a href="https://example.com"><span>链接</span></a>`,
  )
  const parsed = restore(normalized)
  assert.equal(parsed.markdown, source, 'OneNote span 拆分与空格重排后不应误判为修改')
  assert.deepEqual(parsed.warnings, [], '未修改的富文本块不应产生 warning')
}
{
  const source =
    '普通：**粗体**、*斜体*、~~删除线~~、==高亮==、^上标^、~下标~、`行内代码`、<u>下划线</u>、<kbd>Ctrl</kbd>、[链接文字](https://example.com/path?a=1&b=2)'
  const xml = await renderXml(source)
  const normalized = replaceRenderedHtml(
    xml,
    source,
    `<span style='font-family:"Microsoft YaHei";font-size:11.0pt'>普通：</span>` +
      `<span style='font-weight:bold;font-family:"Microsoft YaHei";font-size:11.0pt'>粗体</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:11.0pt'>、</span>` +
      `<span style='font-style:italic;font-family:"Microsoft YaHei";font-size:11.0pt'>斜体</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:11.0pt'>、</span>` +
      `<span style='text-decoration:line-through;font-family:"Microsoft YaHei";font-size:11.0pt'>删除线</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:11.0pt'>、</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:11.0pt;background:yellow;mso-highlight:yellow'>高亮</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:11.0pt'>、</span>` +
      `<span style='vertical-align:super;font-family:"Microsoft YaHei";font-size:11.0pt'>上标</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:11.0pt'>、</span>` +
      `<span style='vertical-align:sub;font-family:"Microsoft YaHei";font-size:11.0pt'>下标</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:11.0pt'>、</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:9.9pt;color:#C7254E;background:#F9F2F4'>行内代码</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:11.0pt'>、</span>` +
      `<span style='text-decoration:underline;font-family:"Microsoft YaHei";font-size:11.0pt'>下划线</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:11.0pt'>、</span>` +
      `<span style='font-family:Calibri;font-size:11.0pt'>Ctrl</span>` +
      `<span style='font-family:"Microsoft YaHei";font-size:11.0pt'>、</span>` +
      `<a href="https://example.com/path?a=1&amp;b=2"><span style='font-family:"Microsoft YaHei";font-size:11.0pt'>链接文字</span></a>`,
  )
  const parsed = restore(normalized)
  assert.equal(parsed.markdown, source, '完整富文本的 OneNote 读回规范化后应判定为未修改')
  assert.deepEqual(parsed.warnings, [], '未修改的完整富文本块不应产生 warning')
  const edited = replaceRenderedHtml(
    normalized,
    source,
    '<span>普通改：</span><span style="font-weight:bold">粗体改</span><span>、</span><span style="font-style:italic">斜体改</span>',
  )
  const parsedEdited = restore(edited)
  assert.equal(parsedEdited.markdown, '普通改：**粗体改**、*斜体改*', '完整富文本块被修改后应按实际内容尽力回写')
  assert.deepEqual(parsedEdited.warnings, [], '尽力回写不再产生 warning')
}

// 2. 普通段落文字修改：保留新文本；特殊字符需转义，避免还原后变成 Markdown 语法
{
  const xml = await renderXml('普通段落 ABC')
  const edited = replaceRenderedHtml(xml, '普通段落 ABC', `<span style='font-family:"Microsoft YaHei"'>普通段落 修改后</span>`)
  assert.equal(restore(edited).markdown, '普通段落 修改后', 'OneNote 中修改的普通段落文字应回写')
}
{
  const xml = await renderXml('普通段落 ABC')
  const edited = replaceRenderedHtml(
    xml,
    '普通段落 ABC',
    '星号 * 下划线 _ 反引号 ` 标签 &lt;b&gt; &amp;copy; 链接 [文字](https://example.com)',
  )
  const parsed = restore(edited)
  assert.equal(parsed.markdown, '星号 \\* 下划线 \\_ 反引号 \\` 标签 \\<b\\> \\&copy; 链接 \\[文字\\](https://example.com)')
  const reparsed = await markdownToNodes(parsed.markdown)
  assert.equal(reparsed[0]?.kind, 'paragraph', '转义后的编辑内容仍应是普通段落')
}
{
  const xml = await renderXml('普通段落 ABC')
  const edited = replaceRenderedHtml(
    xml,
    '普通段落 ABC',
    '第一行\n# 不是标题\n- 不是列表\n1. 不是有序\n==不是高亮==',
  )
  const parsed = restore(edited)
  const reparsed = await markdownToNodes(parsed.markdown)
  assert.equal(reparsed.length, 1, '行首 Markdown 块标记应被转义，不能产生新块')
  assert.equal(reparsed[0]?.kind, 'paragraph', '行首特殊字符转义后仍应是普通段落')
}

// 3. 标题文本修改（保留 ATX 标记）
{
  const xml = await renderXml('# 一级标题')
  const edited = replaceRenderedHtml(xml, '# 一级标题', `<span style='font-weight:bold'>一级标题改</span>`)
  assert.equal(restore(edited).markdown, '# 一级标题改', 'OneNote 中修改的标题文字应回写')
}

// 4. 列表项与任务项文字修改
{
  const markdown = '- 列表项一\n- [x] 完成项'
  let xml = await renderXml(markdown)
  xml = replaceRenderedHtml(xml, '列表项一', '列表项一改')
  xml = replaceRenderedHtml(xml, '完成项', '完成项改')
  assert.equal(restore(xml).markdown, '- 列表项一改\n- [x] 完成项改', '列表项文字修改应保留任务标记与原编号')
}

// 5. 引用块内段落文字修改
{
  const xml = await renderXml('> 引用段落')
  const edited = replaceRenderedHtml(xml, '引用段落', '引用段落改')
  assert.equal(restore(edited).markdown, '> 引用段落改', '引用块内文字修改应回写')
}

// 6. 代码块文本修改与缩进保留
{
  const markdown = ['```js', 'const answer = 42', '  return answer', '```'].join('\n')
  let xml = await renderXml(markdown)
  xml = replaceRenderedHtml(xml, 'const answer = 42', `<span style='color:#79B8FF'>const answer = 43</span>`)
  xml = replaceRenderedHtml(xml, '  return answer', '    return changed')
  assert.equal(
    restore(xml).markdown,
    ['```js', 'const answer = 43', '    return changed', '```'].join('\n'),
    '代码行修改应逐行回写并保留新的缩进',
  )
}

// 7. 表格单元格文字修改
{
  const markdown = ['| 表头A | 表头B |', '| --- | --- |', '| 单元1 | 单元2 |'].join('\n')
  let xml = await renderXml(markdown)
  xml = replaceRenderedHtml(xml, '单元1', '单元1改')
  assert.equal(
    restore(xml).markdown,
    ['| 表头A | 表头B |', '| --- | --- |', '| 单元1改 | 单元2 |'].join('\n'),
    '表格单元格修改应回写',
  )
}

// 8. 含不可逆语法（<kbd>）的富文本块被修改：仍尽力回写文本修改
{
  const source = '含 <kbd>Ctrl</kbd> 的 **粗体**'
  const xml = await renderXml(source)
  const edited = replaceRenderedHtml(xml, source, '含 CtrlX 的 <span style="font-weight:bold">粗体改</span>')
  const parsed = restore(edited)
  assert.equal(parsed.markdown, '含 CtrlX 的 **粗体改**', 'kbd 内部文字修改后仍应回写，避免丢失用户修改')
  assert.deepEqual(parsed.warnings, [], '尽力回写不再产生 warning')
}

// 9. 块内换行与实体：OneNote 读回 <br /> / &amp; 后与原文比较、回写的规范化
{
  const xml = await renderXml('第一行\n第二行')
  const same = replaceRenderedHtml(xml, '第一行\n第二行', '第一行<br />第二行')
  const parsedSame = restore(same)
  assert.equal(parsedSame.markdown, '第一行\n第二行', '换行被换成 <br /> 后应判定为未修改')
  assert.deepEqual(parsedSame.warnings, [])
  const edited = replaceRenderedHtml(xml, '第一行\n第二行', '<span>第一行改</span><br /><span>第二行改</span>')
  assert.equal(restore(edited).markdown, '第一行改\n第二行改', '含换行的纯文本修改应回写')
}

// 10. 公式等不可比较块保持原源码且不误报
{
  const markdown = '行内公式 $E = mc^2$ 段落'
  const xml = await renderXml(markdown)
  const parsed = restore(xml)
  assert.equal(parsed.markdown, markdown)
  assert.deepEqual(parsed.warnings, [], '含行内公式的段落不应误报回写 warning')
}

// 11. 导出 / 原地还原链路同样使用回写后的源码
{
  const xml = await renderXml('普通段落 ABC')
  const edited = replaceRenderedHtml(xml, '普通段落 ABC', '普通段落 导出后修改')
  const exported = await runInPlaceConversion({ action: 'exportMarkdown', pageXml: edited }, parse)
  assert.equal(exported.markdown, '普通段落 导出后修改', 'exportMarkdown 应导出 OneNote 修改后的文字')
  const restored = await runInPlaceConversion({ action: 'restoreAll', pageXml: edited }, parse)
  assert.ok(restored.xml.includes('普通段落 导出后修改'), 'restoreAll 应把修改后的源码写回页面')
}

// 12. 硬换行：预览保留 <br/>，写入 OneNote 时改为字面换行（OneNote 会忽略 <br> 标签），读回不误报
{
  const markdown = ['第一行  ', '第二行'].join('\n')
  const nodes = await markdownToNodes(markdown)
  assert.ok(nodesToPreviewHtml(nodes).includes('<br/>'), '预览 HTML 应保留硬换行标签')
  const xml = buildPageXml(nodes, { pageId, name: 'test' })
  const oe = Array.from(parse(xml).getElementsByTagNameNS(ONE, 'OE')).find(
    (candidate) => metaValue(candidate, 'omk-source') === markdown,
  )
  const t = Array.from(oe?.children ?? []).find((child) => child.localName === 'T')
  const html = t?.textContent ?? ''
  assert.equal(html, '第一行\n第二行', '写入 OneNote 的硬换行应转换为字面换行，不能保留会被忽略的 <br/>')
  const readback = replaceRenderedHtml(xml, markdown, html.replace(/\n/g, '<br />'))
  const parsed = restore(readback)
  assert.equal(parsed.markdown, markdown, '硬换行经 OneNote 读回后应保持原源码')
  assert.deepEqual(parsed.warnings, [], '未修改的硬换行段落不应产生 warning')
}
{
  const markdown = '甲<br>乙'
  const xml = await renderXml(markdown)
  const oe = Array.from(parse(xml).getElementsByTagNameNS(ONE, 'OE')).find(
    (candidate) => metaValue(candidate, 'omk-source') === markdown,
  )
  const html = Array.from(oe?.children ?? []).find((child) => child.localName === 'T')?.textContent ?? ''
  assert.equal(html, '甲\n乙', '行内 HTML <br> 同样应转换为字面换行')
}

// 13. 选区还原：选中已修改的渲染块时，写回选区的是修改后的源码
{
  function addObjectIds(xml: string): string {
    let counter = 0
    return xml.replace(/<one:(OE|Outline|Table|Row|Cell|Image)\b([^>]*?)(\/?)>/g, (match, tag: string, attrs: string, slash: string) => {
      if (/\bobjectID=/.test(attrs)) return match
      return `<one:${tag}${attrs} objectID="{44444444-4444-4444-8444-444444444444}{${counter++}}{B0}"${slash}>`
    })
  }
  const xml = addObjectIds(await renderXml('普通段落 ABC'))
  const edited = replaceRenderedHtml(xml, '普通段落 ABC', '普通段落 选区修改')
  const pageDoc = parse(edited)
  const editedOe = Array.from(pageDoc.getElementsByTagNameNS(ONE, 'OE')).find(
    (oe) => metaValue(oe, 'omk-source') === '普通段落 ABC',
  )
  assert.ok(editedOe, '测试前提：没有找到被修改的 OE')
  const selectionDoc = parse(
    `<?xml version="1.0"?><one:Page xmlns:one="${ONE}" ID="${pageId}"><one:Outline><one:OEChildren/></one:Outline></one:Page>`,
  )
  const selectionChildren = selectionDoc.getElementsByTagNameNS(ONE, 'OEChildren')[0]!
  selectionChildren.appendChild(selectionDoc.importNode(editedOe!, true))
  const selectionXml = new dom.window.XMLSerializer().serializeToString(selectionDoc)
  const restored = await runInPlaceConversion({ action: 'restoreSelection', pageXml: edited, selectionXml }, parse)
  assert.ok(restored.xml.includes('普通段落 选区修改'), '选区还原应写入 OneNote 中修改后的文字')
  assert.ok(!restored.xml.includes('omk-source" content="普通段落 ABC"'), '选区还原后旧渲染块应被替换')
  assert.ok(restored.xml.includes('name="omk-raw-line"'), '选区还原生成的源码行应带 omk-raw-line 标记')
}

// 14. 新增无元数据普通 OE 按未转换源码行处理（保留原始 Markdown 文本，不自动转义成渲染段落）
{
  const base = await renderXml('第一段\n\n第二段')
  const appended = insertBodyOe(base, '<one:OE><one:T><![CDATA[新增段落]]></one:T></one:OE>', 2)
  const parsedAppended = restore(appended)
  assert.equal(parsedAppended.markdown, '第一段\n\n第二段\n\n新增段落', '末尾新增源码行应保留在还原结果中')
  assert.deepEqual(parsedAppended.warnings, [])
  const inserted = insertBodyOe(base, '<one:OE><one:T><![CDATA[插入 *段落*]]></one:T></one:OE>', 1)
  const parsedInserted = restore(inserted)
  assert.equal(parsedInserted.markdown, '第一段\n\n插入 *段落*\n\n第二段', '中间新增源码行应保留位置和原始 Markdown 语法')
  const exported = await runInPlaceConversion({ action: 'exportMarkdown', pageXml: inserted }, parse)
  assert.equal(exported.markdown, '第一段\n\n插入 *段落*\n\n第二段', 'exportMarkdown 应按源码行导出新增 OE 的内容')
}

// 14.1 渲染页面中新增的无元数据源码行不自动转换；选中执行“转换选区”后才渲染
{
  const sourceOeId = '{55555555-5555-4555-8555-555555555555}{1}{B0}'
  let xml = await renderXml('第一段\n\n第二段')
  xml = mutatePage(xml, (doc) => {
    const children = bodyOeChildren(doc)
    const oes = directOes(children)
    const oe = importFragment(doc, `<one:OE objectID="${sourceOeId}" alignment="left"><one:T><![CDATA[**粗体** 源码]]></one:T></one:OE>`)
    children.insertBefore(oe, oes[1] ?? null)
  })
  const selectionDoc = parse(
    `<one:Page xmlns:one="${ONE}" ID="${pageId}"><one:Outline><one:OEChildren/></one:Outline></one:Page>`,
  )
  const target = Array.from(parse(xml).getElementsByTagNameNS(ONE, 'OE')).find(
    (oe) => oe.getAttribute('objectID') === sourceOeId,
  )
  assert.ok(target, '测试前提：没有找到新增源码行')
  selectionDoc.getElementsByTagNameNS(ONE, 'OEChildren')[0]!.appendChild(selectionDoc.importNode(target!, true))
  const selectionXml = new dom.window.XMLSerializer().serializeToString(selectionDoc)
  const converted = await runInPlaceConversion({ action: 'renderSelection', pageXml: xml, selectionXml }, parse)
  assert.equal(restore(converted.xml).markdown, '第一段\n\n**粗体** 源码\n\n第二段', '选中无元数据源码行转换后应原地变为渲染内容')
  assert.ok(converted.xml.includes('font-weight:bold'), '选中源码行转换后应生成加粗渲染')
}

// 15. 有序列表新增、删除、重排后重新编号；未改动的非标准编号保持不变
{
  const listFragment = `<one:OE><one:List><one:Number numberSequence="0" numberFormat="##." fontSize="11.0" font="Calibri" text="1."/></one:List><one:T><![CDATA[新增项]]></one:T></one:OE>`
  const twoItems = await renderXml('1. 第一项\n2. 第二项')
  const inserted = editListItemOes(twoItems, (doc, oes, parent) => {
    parent.insertBefore(importFragment(doc, listFragment), oes[1] ?? null)
  })
  assert.equal(restore(inserted).markdown, '1. 第一项\n2. 新增项\n3. 第二项', '有序列表插入新项后应重新编号')
  const afterNew = editListItemOes(twoItems, (doc, oes, parent) => {
    parent.appendChild(importFragment(doc, listFragment))
  })
  assert.equal(restore(afterNew).markdown, '1. 第一项\n2. 第二项\n3. 新增项', '有序列表末尾新增项应继续编号')

  const threeItems = await renderXml('1. 第一项\n2. 第二项\n3. 第三项')
  const deleted = editListItemOes(threeItems, (_doc, oes, parent) => {
    parent.removeChild(oes[1]!)
  })
  assert.equal(restore(deleted).markdown, '1. 第一项\n2. 第三项', '有序列表删除中间项后应重新编号')
  const reordered = editListItemOes(twoItems, (_doc, oes, parent) => {
    const first = oes[0]!
    const second = oes[1]!
    parent.insertBefore(second, first)
  })
  assert.equal(restore(reordered).markdown, '1. 第二项\n2. 第一项', '有序列表重排后应按新顺序编号')

  const unusual = await renderXml('1. 甲\n1. 乙')
  assert.equal(restore(unusual).markdown, '1. 甲\n1. 乙', '未改动的原始编号写法应保留')
  const startedAtThree = await renderXml('3. 丙\n4. 丁')
  assert.equal(restore(startedAtThree).markdown, '3. 丙\n4. 丁', '未改动的起始编号应保留')

  // 嵌套有序列表删除首项后也应重新编号
  const nestedXml = await renderXml('- 外层\n  1. 子一\n  2. 子二')
  const nestedDeleted = mutatePage(nestedXml, (doc) => {
    const firstSub = Array.from(doc.getElementsByTagNameNS(ONE, 'OE')).find(
      (oe) => metaValue(oe, 'omk-source') === '子一',
    )
    assert.ok(firstSub, '测试前提失败：没有找到嵌套子项')
    firstSub!.parentElement!.removeChild(firstSub!)
  })
  assert.equal(restore(nestedDeleted).markdown, '- 外层\n  1. 子二', '嵌套有序列表删除首项后应重新编号')
}

// 16. 无序列表/任务项新增
{
  const unordered = await renderXml('- 第一项\n- 第二项')
  const bulletFragment = `<one:OE><one:List><one:Bullet bullet="2" fontSize="11.0"/></one:List><one:T><![CDATA[新增无序]]></one:T></one:OE>`
  const withBullet = editListItemOes(unordered, (doc, _oes, parent) => {
    parent.appendChild(importFragment(doc, bulletFragment))
  })
  assert.equal(restore(withBullet).markdown, '- 第一项\n- 第二项\n- 新增无序', '无序列表新增项应保留顺序')
  const taskFragment = `<one:OE><one:Tag index="0" completed="false" disabled="false"/><one:T><![CDATA[新任务]]></one:T></one:OE>`
  const withTask = editListItemOes(unordered, (doc, _oes, parent) => {
    parent.appendChild(importFragment(doc, taskFragment))
  })
  assert.equal(restore(withTask).markdown, '- 第一项\n- 第二项\n- [ ] 新任务', '新增任务项应还原为任务列表语法')
}

// 17. 代码块新增/删除代码行
{
  const codeXml = await renderXml(['```js', 'const a = 1', 'const c = 3', '```'].join('\n'))
  const inserted = editCodeLineOes(codeXml, (doc, oes, parent) => {
    parent.insertBefore(importFragment(doc, '<one:OE><one:T><![CDATA[const b = 2]]></one:T></one:OE>'), oes[1] ?? null)
  })
  assert.equal(
    restore(inserted).markdown,
    ['```js', 'const a = 1', 'const b = 2', 'const c = 3', '```'].join('\n'),
    '代码块中间插入的代码行应回写为源码行',
  )
  const deleted = editCodeLineOes(codeXml, (_doc, oes, parent) => {
    parent.removeChild(oes[1]!)
  })
  assert.equal(
    restore(deleted).markdown,
    ['```js', 'const a = 1', '```'].join('\n'),
    '删除代码行后还原结果不应再包含该行',
  )
}

// 18. 表格新增行、删除行
{
  const tableXml = await renderXml(['| A | B |', '| --- | --- |', '| 1 | 2 |'].join('\n'))
  const newRow =
    '<one:Row>' +
    '<one:Cell><one:OEChildren><one:OE><one:T><![CDATA[3]]></one:T></one:OE></one:OEChildren></one:Cell>' +
    '<one:Cell><one:OEChildren><one:OE><one:T><![CDATA[4]]></one:T></one:OE></one:OEChildren></one:Cell>' +
    '</one:Row>'
  const withRow = editTableRows(tableXml, (doc, table) => {
    table.appendChild(importFragment(doc, newRow))
  })
  assert.equal(
    restore(withRow).markdown,
    ['| A | B |', '| --- | --- |', '| 1 | 2 |', '| 3 | 4 |'].join('\n'),
    '新增表格行应回写为 Markdown 表格行',
  )
  const deletedRow = editTableRows(tableXml, (doc, table) => {
    const rows = Array.from(table.children).filter((child) => child.localName === 'Row')
    table.removeChild(rows[1]!)
  })
  assert.equal(
    restore(deletedRow).markdown,
    ['| A | B |', '| --- | --- |'].join('\n'),
    '删除表格数据行后还原结果不应再包含该行',
  )
}

// 19. 混合页面中的已还原源码行带标记，导出时保持原始 Markdown 语法，不被当成新渲染块转义
{
  const base = await renderXml('第一段\n\n第二段')
  const mixed = insertBodyOe(
    base,
    `<one:OE quickStyleIndex="1" style="line-height:16pt;font-family:'Microsoft YaHei'; font-size:11.0pt"><one:Meta name="omk-raw-line" content="1"/><one:T><![CDATA[**源码行**]]></one:T></one:OE>`,
    1,
  )
  const exported = await runInPlaceConversion({ action: 'exportMarkdown', pageXml: mixed }, parse)
  assert.equal(exported.markdown, '第一段\n\n**源码行**\n\n第二段', '带标记的源码行应按原样导出，不被转义或当成新段落')
}

// 20. P3 富文本回写：常见行内格式修改后按 OneNote style span 反推 Markdown
{
  const baseStyle = 'font-family:"Microsoft YaHei";font-size:11.0pt'
  const span = (style: string, text: string) => `<span style='${style}'>${text}</span>`
  const source =
    '普通：**粗体**、*斜体*、~~删除线~~、==高亮==、^上标^、~下标~、`行内代码`、<u>下划线</u>、[链接文字](https://example.com/path?a=1&b=2)'
  const xml = await renderXml(source)
  const html =
    span(baseStyle, '普通改：') +
    span(`font-weight:bold;${baseStyle}`, '粗体改') +
    span(baseStyle, '、') +
    span(`font-style:italic;${baseStyle}`, '斜体改') +
    span(baseStyle, '、') +
    span(`text-decoration:line-through;${baseStyle}`, '删除线改') +
    span(baseStyle, '、') +
    span(`${baseStyle};background:yellow;mso-highlight:yellow`, '高亮改') +
    span(baseStyle, '、') +
    span(`vertical-align:super;${baseStyle}`, '上标改') +
    span(baseStyle, '、') +
    span(`vertical-align:sub;${baseStyle}`, '下标改') +
    span(baseStyle, '、') +
    span('font-family:"Microsoft YaHei";font-size:9.9pt;color:#C7254E;background:#F9F2F4', '行内代码改') +
    span(baseStyle, '、') +
    span(`text-decoration:underline;${baseStyle}`, '下划线改') +
    span(baseStyle, '、') +
    `<a href="https://example.com/path?a=1&amp;b=2&amp;c=3">${span(baseStyle, '链接改')}</a>`
  const parsed = restore(replaceRenderedHtml(xml, source, html))
  assert.equal(
    parsed.markdown,
    '普通改：**粗体改**、*斜体改*、~~删除线改~~、==高亮改==、^上标改^、~下标改~、`行内代码改`、<u>下划线改</u>、[链接改](https://example.com/path?a=1&b=2&c=3)',
    '富文本块修改后应按样式 span 还原 Markdown 格式',
  )
  assert.deepEqual(parsed.warnings, [], '支持的行内格式回写不应产生 warning')
}

// 21. 富文本边界空格：OneNote 会把空格挪到相邻 span 内，回写时应把空格移到格式标记外
{
  const baseStyle = 'font-family:"Microsoft YaHei";font-size:11.0pt'
  const span = (style: string, text: string) => `<span\r\nstyle='${style}'>${text}</span>`
  const source = '富文本 **粗体** 和 *斜体* 和 `行内代码` 和 [链接](https://example.com)'
  const xml = await renderXml(source)
  const html =
    span(baseStyle, '富文本改 ') +
    span(`font-weight:bold;${baseStyle}`, '粗体改 ') +
    span(baseStyle, '和 ') +
    span(`font-style:italic;${baseStyle}`, '斜体改 ') +
    span(baseStyle, '和 ') +
    span('font-size:9.9pt;color:#C7254E;background:#F9F2F4', '行内代码改 ') +
    span(baseStyle, '和 ') +
    `<a href="https://example.com">${span(baseStyle, '链接改')}</a>`
  const parsed = restore(replaceRenderedHtml(xml, source, html))
  assert.equal(
    parsed.markdown,
    '富文本改 **粗体改** 和 *斜体改* 和 `行内代码改` 和 [链接改](https://example.com)',
    'OneNote span 间空格迁移后应还原到格式标记外',
  )
  assert.deepEqual(parsed.warnings, [])
}

// 22. 富文本列表/引用/表格正文与标题：标题/表头的隐含粗体应忽略，显式粗体歧义则回退 warning
{
  const listSource = '列表 **粗体** 和 *斜体*'
  const listXml = await renderXml(`- ${listSource}`)
  const listEdited = replaceRenderedHtml(
    listXml,
    listSource,
    '列表改 <span style="font-weight:bold">粗体改</span> 和 <span style="font-style:italic">斜体改</span>',
  )
  assert.equal(restore(listEdited).markdown, '- 列表改 **粗体改** 和 *斜体改*', '列表项富文本修改应回写格式')

  const quoteSource = '引用 **粗体** 和 *斜体*'
  const quoteXml = await renderXml(`> ${quoteSource}`)
  const quoteEdited = replaceRenderedHtml(
    quoteXml,
    quoteSource,
    '引用改 <span style="font-weight:bold">粗体改</span> 和 <span style="font-style:italic">斜体改</span>',
  )
  assert.equal(restore(quoteEdited).markdown, '> 引用改 **粗体改** 和 *斜体改*', '引用段落富文本修改应回写格式')

  const tableMd = ['| 表头A | 表头B |', '| --- | --- |', '| **粗体** | *斜体* |'].join('\n')
  let tableXml = await renderXml(tableMd)
  tableXml = replaceRenderedHtml(tableXml, '**粗体**', '<span style="font-weight:bold">粗体改</span>')
  tableXml = replaceRenderedHtml(tableXml, '*斜体*', '<span style="font-style:italic">斜体改</span>')
  assert.equal(
    restore(tableXml).markdown,
    ['| 表头A | 表头B |', '| --- | --- |', '| **粗体改** | *斜体改* |'].join('\n'),
    '表格正文单元格富文本修改应回写格式',
  )

  const headerTableMd = ['| *表头斜* | 表头B |', '| --- | --- |', '| 1 | 2 |'].join('\n')
  const headerTableXml = await renderXml(headerTableMd)
  const headerTableEdited = replaceRenderedHtml(
    headerTableXml,
    '*表头斜*',
    '<span style="font-weight:bold;font-style:italic">表头斜改</span>',
  )
  assert.equal(
    restore(headerTableEdited).markdown,
    ['| *表头斜改* | 表头B |', '| --- | --- |', '| 1 | 2 |'].join('\n'),
    '表头隐含粗体不应被反推为 **，但应保留显式斜体',
  )

  const headingSource = '标题 *斜体*'
  const headingXml = await renderXml(`# ${headingSource}`)
  const headingEdited = replaceRenderedHtml(
    headingXml,
    `# ${headingSource}`,
    `<span style="font-weight:bold">标题改 </span><span style="font-weight:bold;font-style:italic">斜体改</span>`,
  )
  const headingParsed = restore(headingEdited)
  assert.equal(headingParsed.markdown, '# 标题改 *斜体改*', '标题隐含粗体不应被反推为 **')
  assert.deepEqual(headingParsed.warnings, [])

  const explicitHeadingSource = '标题 **粗体**'
  const explicitHeadingXml = await renderXml(`# ${explicitHeadingSource}`)
  const explicitHeadingEdited = replaceRenderedHtml(
    explicitHeadingXml,
    `# ${explicitHeadingSource}`,
    '标题改 <span style="font-weight:bold">粗体改</span>',
  )
  const explicitHeadingParsed = restore(explicitHeadingEdited)
  assert.equal(explicitHeadingParsed.markdown, '# 标题改 粗体改', '标题中的显式粗体无法区分时应优先保存修改后的文本')
  assert.deepEqual(explicitHeadingParsed.warnings, [], '尽力回写不再产生 warning')
}

// 23. 富文本移除格式、合并粗斜体
{
  const boldSource = '**粗体** 文本'
  const boldXml = await renderXml(boldSource)
  const plainEdited = replaceRenderedHtml(boldXml, boldSource, '普通文本改')
  assert.equal(restore(plainEdited).markdown, '普通文本改', '移除 OneNote 格式后应回写为纯文本')

  const comboSource = '***粗斜体***'
  const comboXml = await renderXml(comboSource)
  const comboEdited = replaceRenderedHtml(
    comboXml,
    comboSource,
    '<span style="font-weight:bold;font-style:italic">粗斜体改</span>',
  )
  assert.equal(restore(comboEdited).markdown, '***粗斜体改***', '同时粗体和斜体应还原为组合标记')
}

// 24. 含行内公式、<kbd>、锚点链接的富文本块修改：公式/kbd/链接目标应从源码与 MathML 隐藏信息保留
{
  const source = '**粗体**、*斜体*、`代码`、$\\LaTeX$、H$\\_2$O、<u>下划线</u>、<kbd>ctrl</kbd>、[链接](#)'
  const baseStyle = 'font-family:"Microsoft YaHei";font-size:11.0pt'
  const span = (style: string, text: string) => `<span style='${style}'>${text}</span>`
  const mathComment = (tex: string) =>
    `<!--[if mathML]><math xmlns="http://www.w3.org/1998/Math/MathML"><mphantom><mpadded height="0" width="0"><mtext>$$${Buffer.from(tex, 'utf8').toString('base64')}</mtext></mpadded></mphantom></math><![endif]-->`
  const xml = await renderXml(source)
  const html =
    span(`font-weight:bold;${baseStyle}`, '粗体改') +
    span(baseStyle, '、') +
    span(`font-style:italic;${baseStyle}`, '斜体改') +
    span(baseStyle, '、') +
    span('font-family:"Microsoft YaHei";font-size:9.9pt;color:#C7254E;background:#F9F2F4', '代码改') +
    span(baseStyle, '、​') +
    mathComment('\\LaTeX') +
    span(baseStyle, '​、H​') +
    mathComment('\\_2') +
    span(baseStyle, '​O、') +
    span(`text-decoration:underline;${baseStyle}`, '下划线改') +
    span(baseStyle, '、') +
    span(baseStyle, 'ctrl') +
    span(baseStyle, '、') +
    `<a href="http://">${span(baseStyle, '链接改')}</a>`
  const parsed = restore(replaceRenderedHtml(xml, source, html))
  assert.equal(
    parsed.markdown,
    '**粗体改**、*斜体改*、`代码改`、$\\LaTeX$、H$\\_2$O、<u>下划线改</u>、<kbd>ctrl</kbd>、[链接改](#)',
    '含公式/kbd/锚点链接的富文本修改应保留原公式、kbd 标签和链接目标',
  )
  assert.deepEqual(parsed.warnings, [], '含公式/kbd/锚点链接的富文本修改不应产生 warning')
}

// 25. 在行内公式前后紧邻输入文字/数字后，还原出的 Markdown 仍能重新生成公式
{
  const source = 'A$\\LaTeX$B，C$\\_2$D'
  const mathComment = (tex: string) =>
    `<!--[if mathML]><math xmlns="http://www.w3.org/1998/Math/MathML"><mphantom><mpadded height="0" width="0"><mtext>$$${Buffer.from(tex, 'utf8').toString('base64')}</mtext></mpadded></mphantom></math><![endif]-->`
  const xml = await renderXml(source)
  const html =
    `<span style='font-family:"Microsoft YaHei"'>A改1​</span>` +
    mathComment('\\LaTeX') +
    `<span style='font-family:"Microsoft YaHei"'>​11B，C改2​</span>` +
    mathComment('\\_2') +
    `<span style='font-family:"Microsoft YaHei"'>​33D</span>`
  const parsed = restore(replaceRenderedHtml(xml, source, html))
  assert.equal(parsed.markdown, 'A改1$\\LaTeX$11B，C改2$\\_2$33D', '公式前后紧邻文字/数字时应正确回写')
  const regenerated = await markdownToNodes(parsed.markdown)
  const regeneratedHtml = regenerated[0]?.kind === 'paragraph' ? regenerated[0].html : ''
  assert.equal(
    regeneratedHtml.match(/\[if mathML\]/g)?.length,
    2,
    '公式前后紧邻文字/数字的还原结果应能重新生成两个行内公式',
  )
}

console.log('OneNote 修改回写 P1/P2/P3 用例全部通过')
