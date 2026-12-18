/**
 * OneNote 内原地转换（无独立窗口）的纯 XML 往返测试（不进入打包产物）。
 *   npx tsx scripts/inplace-test.ts
 */
import assert from 'node:assert/strict'
import { JSDOM } from 'jsdom'
import { runInPlaceConversion } from '../src/core/inPlace'
import { parseOneNotePage } from '../src/core/xmlParser'
import { markdownToNodes } from '../src/core/markdown'
import { buildPageXml } from '../src/core/xmlBuilder'

const dom = new JSDOM('')
// 浏览器里 XMLSerializer 挂在 window 上；DOMParser 生成的文档没有 defaultView，Node 测试需要补全局构造器
;(globalThis as unknown as { XMLSerializer: unknown }).XMLSerializer = dom.window.XMLSerializer
const parse = (xml: string): Document => new dom.window.DOMParser().parseFromString(xml, 'application/xml') as unknown as Document
const ONE = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
const pageId = '{11111111-1111-4111-8111-111111111111}{1}{B0}'
const pageName = '转换测试页'
const STAMP = '2026-12-16T08:00:00.000Z'

const source = ['# 标题', '', '段落 **加粗** 与 `代码`', '', '- 列表一', '- 列表二'].join('\n')

function sourceOes(lines: string[]): string {
  return lines
    .map(
      (line, index) =>
        `<one:OE objectID="{11111111-1111-4111-8111-111111111111}{${10 + index}}{B0}" alignment="left" quickStyleIndex="1" style="line-height:16pt;font-family:'Microsoft YaHei'; font-size:11.0pt"><one:T><![CDATA[${line}]]></one:T></one:OE>`,
    )
    .join('')
}

function plainPageXml(lines: string[]): string {
  return (
    `<?xml version="1.0"?><one:Page xmlns:one="${ONE}" ID="${pageId}" name="${pageName}" lastModifiedTime="${STAMP}">` +
    `<one:Title><one:OE objectID="{11111111-1111-4111-8111-111111111111}{1}{B0}" alignment="left" quickStyleIndex="0"><one:T><![CDATA[${pageName}]]></one:T></one:OE></one:Title>` +
    `<one:Outline objectID="{11111111-1111-4111-8111-111111111111}{2}{B0}"><one:OEChildren><one:ChildOELayout listSpacing="5.0" listAlignment="left"/>` +
    sourceOes(lines) +
    '</one:OEChildren></one:Outline></one:Page>'
  )
}

/** 模拟 OneNote 读回：给没有 objectID 的对象补 ID，并把纯文本 T 改写成 span HTML。 */
function simulateReadback(xml: string): string {
  const existingIds = new Set(Array.from(xml.matchAll(/\bobjectID="([^"]*)"/g), (match) => match[1]))
  let counter = 100 + existingIds.size
  const nextId = () => {
    let id = ''
    do {
      id = `{11111111-1111-4111-8111-111111111111}{${counter++}}{B0}`
    } while (existingIds.has(id))
    existingIds.add(id)
    return id
  }
  const withIds = xml.replace(/<one:(OE|Outline|Table|Row|Cell|Image)\b([^>]*?)(\/?)>/g, (match, tag: string, attrs: string, slash: string) => {
    if (/\bobjectID=/.test(attrs)) return match
    return `<one:${tag}${attrs} objectID="${nextId()}"${slash}>`
  })
  return withIds.replace(/<!\[CDATA\[([^\]]*)\]\]>/g, (_match, text: string) => {
    if (!text || text.includes('<span')) return _match
    return `<![CDATA[<span style='font-family:Calibri'>${text}</span>]]>`
  })
}

function selectionFromPage(pageXml: string, objectIds: string[]): string {
  const doc = parse(pageXml)
  const page = doc.documentElement
  const outline = Array.from(page.getElementsByTagNameNS(ONE, 'Outline')).find((el) => !isInsideTitle(el))!
  const children = Array.from(outline.getElementsByTagNameNS(ONE, 'OEChildren'))[0]!
  const selected: Element[] = []
  for (const oe of Array.from(children.children)) {
    if (oe.localName !== 'OE') continue
    const matches = (el: Element) => objectIds.includes(el.getAttribute('objectID') ?? '')
    const containsMatch = Array.from(oe.getElementsByTagNameNS(ONE, 'OE')).some(matches)
    if (matches(oe) || containsMatch) selected.push(oe.cloneNode(true) as Element)
  }
  assert.ok(selected.length > 0, '测试前提失败：选区没有匹配到任何 OE')
  return (
    `<?xml version="1.0"?><one:Page xmlns:one="${ONE}" ID="${pageId}" name="${pageName}" lastModifiedTime="${STAMP}">` +
    `<one:Outline><one:OEChildren>${selected.map((oe) => new dom.window.XMLSerializer().serializeToString(oe)).join('')}</one:OEChildren></one:Outline></one:Page>`
  )
}

function isInsideTitle(element: Element): boolean {
  let parent = element.parentElement
  while (parent) {
    if (parent.localName === 'Title') return true
    parent = parent.parentElement
  }
  return false
}

function bodyTextLines(xml: string): string[] {
  const doc = parse(xml)
  const outline = Array.from(doc.documentElement.getElementsByTagNameNS(ONE, 'Outline')).find((el) => !isInsideTitle(el))!
  const children = Array.from(outline.getElementsByTagNameNS(ONE, 'OEChildren'))[0]!
  return Array.from(children.children)
    .filter((child) => child.localName === 'OE')
    .map((oe) => {
      const t = Array.from(oe.children).find((child) => child.localName === 'T')
      return (t?.textContent ?? '').replace(/<[^>]*>/g, '')
    })
}

function sourceOeIds(xml: string, predicate: (source: string) => boolean): string[] {
  return Array.from(parse(xml).documentElement.getElementsByTagNameNS(ONE, 'OE'))
    .filter((oe) => {
      const src = Array.from(oe.children)
        .find((child) => child.localName === 'Meta' && child.getAttribute('name') === 'omk-source')
        ?.getAttribute('content')
      return src !== undefined && src !== null && predicate(src)
    })
    .map((oe) => oe.getAttribute('objectID') ?? '')
}

const lines = source.split('\n')

// 1) 整页源码 → 渲染内容 → 模拟读回 → 还原源码
const renderAll = await runInPlaceConversion({ action: 'renderAll', pageXml: plainPageXml(lines) }, parse)
assert.equal(renderAll.changed, true)
assert.ok(renderAll.xml.includes('omk-source'), 'renderAll 没有写入 omk-source')
const restored1 = parseOneNotePage(renderAll.xml, parse).markdown
assert.equal(restored1, source, 'renderAll 的渲染内容无法还原为原始 Markdown')
const readback = simulateReadback(renderAll.xml)
assert.equal(parseOneNotePage(readback, parse).markdown, source, '模拟 OneNote 读回后无法还原源码')

const restoreAll = await runInPlaceConversion({ action: 'restoreAll', pageXml: readback }, parse)
assert.equal(restoreAll.changed, true)
assert.ok(!restoreAll.xml.includes('omk-source'), 'restoreAll 后仍残留 omk-source')
assert.deepEqual(bodyTextLines(restoreAll.xml), lines, 'restoreAll 还原的源码行与原文不一致')
assert.equal(parse(restoreAll.xml).documentElement.getAttribute('ID'), pageId, 'restoreAll 丢失了页面 ID')
// 还原后再全部转换仍能得到相同的 Markdown
const renderAgain = await runInPlaceConversion({ action: 'renderAll', pageXml: restoreAll.xml }, parse)
assert.equal(parseOneNotePage(renderAgain.xml, parse).markdown, source, '还原源码后再次转换的 Markdown 不一致')
console.log('整页：源码 → 渲染 → 还原 → 再渲染 往返通过')

// 2) 选区转换：选中「段落 **加粗** 与 `代码`」及其后两条列表项
const selectedIds = [
  '{11111111-1111-4111-8111-111111111111}{12}{B0}',
  '{11111111-1111-4111-8111-111111111111}{13}{B0}',
  '{11111111-1111-4111-8111-111111111111}{14}{B0}',
  '{11111111-1111-4111-8111-111111111111}{15}{B0}',
]
const selectionXml = selectionFromPage(plainPageXml(lines), selectedIds)
const renderSel = await runInPlaceConversion(
  { action: 'renderSelection', pageXml: plainPageXml(lines), selectionXml },
  parse,
)
const renderedDoc = parse(renderSel.xml)
assert.equal(
  parseOneNotePage(renderSel.xml, parse).markdown,
  '段落 **加粗** 与 `代码`\n\n- 列表一\n- 列表二',
  '选区转换后的渲染内容无法还原为选中部分的 Markdown',
)
// 未选中的源码行仍在页面里，整页转换应能识别混合状态并得到完整 Markdown
const renderAllFromMixed = await runInPlaceConversion({ action: 'renderAll', pageXml: renderSel.xml }, parse)
assert.equal(parseOneNotePage(renderAllFromMixed.xml, parse).markdown, source, '混合状态整页转换后 Markdown 不一致')
// 标题与空行（未选中）仍是源码，选中的内容已带 omk-source
const renderedOutline = Array.from(renderedDoc.documentElement.getElementsByTagNameNS(ONE, 'Outline')).find((el) => !isInsideTitle(el))!
const topOes = Array.from(renderedOutline.getElementsByTagNameNS(ONE, 'OEChildren')[0].children).filter((child) => child.localName === 'OE')
assert.equal(topOes[0].getAttribute('objectID'), '{11111111-1111-4111-8111-111111111111}{10}{B0}', '未选中的首行不应被改动')
assert.ok(topOes.some((oe) => oe.getElementsByTagNameNS(ONE, 'Meta').length > 0), '选中的内容没有生成渲染节点')

const renderSelReadback = simulateReadback(renderSel.xml)
const renderedSelIds = Array.from(parse(renderSelReadback).documentElement.getElementsByTagNameNS(ONE, 'OE'))
  .filter((oe) => !isInsideTitle(oe) && Array.from(oe.children).some((child) => child.localName === 'Meta' && child.getAttribute('name') === 'omk-source'))
  .map((oe) => oe.getAttribute('objectID') ?? '')
assert.equal(renderedSelIds.length, 3, '选区转换后应生成 3 个带源码的 OE（段落 + 2 个列表项）')
const restoreSelSelection = selectionFromPage(renderSelReadback, renderedSelIds)
const restoreSel = await runInPlaceConversion(
  { action: 'restoreSelection', pageXml: renderSelReadback, selectionXml: restoreSelSelection },
  parse,
)
assert.deepEqual(bodyTextLines(restoreSel.xml), lines, '选区还原后源码行与原文不一致')
const renderAfterRestoreSel = await runInPlaceConversion({ action: 'renderAll', pageXml: restoreSel.xml }, parse)
assert.equal(parseOneNotePage(renderAfterRestoreSel.xml, parse).markdown, source, '选区还原后再次整页转换的 Markdown 不一致')
console.log('选区：源码 → 选区转换 → 选区还原 往返通过')

// 3) 混合状态（部分已渲染）下整页还原
const mixedRestore = await runInPlaceConversion({ action: 'restoreAll', pageXml: renderSelReadback }, parse)
assert.deepEqual(bodyTextLines(mixedRestore.xml), lines, '混合状态下整页还原源码行不一致')
const renderAfterMixed = await runInPlaceConversion({ action: 'renderAll', pageXml: mixedRestore.xml }, parse)
assert.equal(parseOneNotePage(renderAfterMixed.xml, parse).markdown, source, '混合状态下整页还原后再次转换的 Markdown 不一致')
console.log('混合状态：部分渲染后整页还原通过')

// 3.5) 只选中已渲染列表（挂在前一段落的 OEChildren 中）还原选区：
//      源码行应回到段落序列中，不能被嵌套在前一段落 OE 的子节点里而丢失
const listOnlySource = ['段落前', '', '- 列表一', '- 列表二', '', '段落后'].join('\n')
const listOnlyRendered = await runInPlaceConversion({ action: 'renderAll', pageXml: plainPageXml(listOnlySource.split('\n')) }, parse)
const listOnlyReadback = simulateReadback(listOnlyRendered.xml)
const listItemIds = Array.from(parse(listOnlyReadback).documentElement.getElementsByTagNameNS(ONE, 'OE'))
  .filter((oe) => {
    const src = Array.from(oe.children)
      .find((child) => child.localName === 'Meta' && child.getAttribute('name') === 'omk-source')
      ?.getAttribute('content')
    return src === '列表一' || src === '列表二'
  })
  .map((oe) => oe.getAttribute('objectID') ?? '')
assert.equal(listItemIds.length, 2, '测试前提失败：没有找到已渲染的列表项')
const listOnlySelection = markupSelectionFromPage(listOnlyReadback, listItemIds)
const listOnlyRestored = await runInPlaceConversion(
  { action: 'restoreSelection', pageXml: listOnlyReadback, selectionXml: listOnlySelection },
  parse,
)
const listOnlyExport = await runInPlaceConversion({ action: 'exportMarkdown', pageXml: listOnlyRestored.xml }, parse)
assert.equal(listOnlyExport.markdown, listOnlySource, '只还原列表选区后导出的 Markdown 与原文不一致')
const listOnlyRerender = await runInPlaceConversion({ action: 'renderAll', pageXml: listOnlyRestored.xml }, parse)
assert.equal(parseOneNotePage(listOnlyRerender.xml, parse).markdown, listOnlySource, '只还原列表选区后再次整页转换的 Markdown 不一致')
console.log('列表选区：只还原列表项 往返通过')

// 3.6) 列表挂在不同宿主块（标题/代码/引用/表格/公式）后时，只选中列表项还原选区，
//      源码行都应回到宿主块之后，导出与再次整页转换都保持 Markdown 一致
const listHostCases: Array<{ label: string; markdown: string }> = [
  { label: '标题后列表', markdown: ['# 标题', '', '- 列表一', '- 列表二', '', '后续段落'].join('\n') },
  { label: '代码块后列表', markdown: ['```python', 'print(1)', '```', '', '- 列表一', '- 列表二', '', '后续段落'].join('\n') },
  { label: '引用块后列表', markdown: ['> 引用段落', '', '- 列表一', '- 列表二', '', '后续段落'].join('\n') },
  { label: '表格后列表', markdown: ['| A | B |', '| --- | --- |', '| 1 | 2 |', '', '- 列表一', '- 列表二', '', '后续段落'].join('\n') },
  { label: '公式后列表', markdown: ['$$ x^2 $$', '', '- 列表一', '- 列表二', '', '后续段落'].join('\n') },
]
for (const testCase of listHostCases) {
  const rendered = await runInPlaceConversion({ action: 'renderAll', pageXml: plainPageXml(testCase.markdown.split('\n')) }, parse)
  const readback = simulateReadback(rendered.xml)
  const itemIds = sourceOeIds(readback, (source) => source === '列表一' || source === '列表二')
  assert.equal(itemIds.length, 2, `${testCase.label}: 测试前提失败，没有找到列表项`)
  const selection = markupSelectionFromPage(readback, itemIds)
  const restored = await runInPlaceConversion({ action: 'restoreSelection', pageXml: readback, selectionXml: selection }, parse)
  const exported = await runInPlaceConversion({ action: 'exportMarkdown', pageXml: restored.xml }, parse)
  assert.equal(exported.markdown, testCase.markdown, `${testCase.label}: 只还原列表选区后导出的 Markdown 不一致`)
  const rerendered = await runInPlaceConversion({ action: 'renderAll', pageXml: restored.xml }, parse)
  assert.equal(
    parseOneNotePage(rerendered.xml, parse).markdown,
    testCase.markdown,
    `${testCase.label}: 只还原列表选区后再次整页转换的 Markdown 不一致`,
  )
}
console.log('列表选区：不同宿主块后的列表还原通过')

// 3.7) 只选中列表中的部分项时不能悄悄改动顺序；应提示需要完整选中整个列表块
const partialListSource = ['段落前', '', '- 列表一', '- 列表二', '- 列表三', '', '段落后'].join('\n')
const partialListRendered = await runInPlaceConversion({ action: 'renderAll', pageXml: plainPageXml(partialListSource.split('\n')) }, parse)
const partialListReadback = simulateReadback(partialListRendered.xml)
const middleItemIds = sourceOeIds(partialListReadback, (source) => source === '列表二')
assert.equal(middleItemIds.length, 1, '测试前提失败：没有找到中间列表项')
const partialListSelection = markupSelectionFromPage(partialListReadback, middleItemIds)
await assert.rejects(
  () => runInPlaceConversion({ action: 'restoreSelection', pageXml: partialListReadback, selectionXml: partialListSelection }, parse),
  /完整选中/,
)
console.log('列表选区：部分选中列表项时给出完整选中提示')

// 4) 空选区 / 已是源码时还原应给出中文错误
await assert.rejects(
  () => runInPlaceConversion({ action: 'restoreAll', pageXml: plainPageXml(lines) }, parse),
  /已经是源码状态/,
)
await assert.rejects(
  () => runInPlaceConversion({ action: 'renderSelection', pageXml: plainPageXml(lines) }, parse),
  /请先在 OneNote 中选中/,
)
console.log('边界错误提示通过')

// 5) 全量构建的页面（由 markdownToNodes/buildPageXml 生成）也可还原
const nodes = await markdownToNodes('# 标题\n\n段落 **加粗**')
const built = buildPageXml(nodes, { pageId, name: pageName })
const builtRestore = await runInPlaceConversion({ action: 'restoreAll', pageXml: simulateReadback(built) }, parse)
const builtRerender = await runInPlaceConversion({ action: 'renderAll', pageXml: builtRestore.xml }, parse)
assert.equal(parseOneNotePage(builtRerender.xml, parse).markdown, '# 标题\n\n段落 **加粗**')
console.log('buildPageXml 页面还原通过')

// 6) 真实 OneNote piSelection 形态：整页 XML + selected="none|partial|all" 选区标记
function markupSelectionFromPage(pageXml: string, objectIds: string[]): string {
  const doc = parse(pageXml)
  const all = Array.from(doc.getElementsByTagName('*'))
  const selectedOes = all.filter(
    (el) => el.localName === 'OE' && !isInsideTitle(el) && objectIds.includes(el.getAttribute('objectID') ?? ''),
  )
  assert.ok(selectedOes.length > 0, '测试前提失败：选区没有匹配到任何 OE')
  const contains = (ancestor: Element, element: Element): boolean => ancestor === element || ancestor.contains(element)
  for (const el of all) {
    let selected = 'none'
    if (!isInsideTitle(el)) {
      if (selectedOes.some((oe) => contains(oe, el))) selected = 'all'
      else if (selectedOes.some((oe) => contains(el, oe))) selected = 'partial'
    }
    el.setAttribute('selected', selected)
  }
  return new dom.window.XMLSerializer().serializeToString(doc)
}

const markupSelection = markupSelectionFromPage(plainPageXml(lines), selectedIds)
const renderSelMarkup = await runInPlaceConversion(
  { action: 'renderSelection', pageXml: plainPageXml(lines), selectionXml: markupSelection },
  parse,
)
assert.equal(
  parseOneNotePage(renderSelMarkup.xml, parse).markdown,
  '段落 **加粗** 与 `代码`\n\n- 列表一\n- 列表二',
  '带选区标记的整页 XML 无法正确提取选中部分',
)
const markupRestoreSelection = markupSelectionFromPage(renderSelReadback, renderedSelIds)
const restoreSelMarkup = await runInPlaceConversion(
  { action: 'restoreSelection', pageXml: renderSelReadback, selectionXml: markupRestoreSelection },
  parse,
)
assert.deepEqual(bodyTextLines(restoreSelMarkup.xml), lines, '带选区标记的选区还原后源码行与原文不一致')

// 7) 段落内局部文字选区：OneNote 在选区边界拆分 T run，只有选中 run 标记为 all
function partialMarkupSelection(pageXml: string, objectId: string, before: string, selected: string, after: string): string {
  const doc = parse(pageXml)
  for (const el of Array.from(doc.getElementsByTagName('*'))) el.setAttribute('selected', 'none')
  const oe = Array.from(doc.getElementsByTagNameNS(ONE, 'OE')).find((el) => el.getAttribute('objectID') === objectId)
  assert.ok(oe, '测试前提失败：没有找到局部选区所在 OE')
  for (const t of Array.from(oe.children).filter((child) => child.localName === 'T')) oe.removeChild(t)
  const makeRun = (text: string, state: string): Element => {
    const t = doc.createElementNS(ONE, 'one:T')
    t.setAttribute('selected', state)
    t.appendChild(doc.createCDATASection(text))
    return t
  }
  oe.appendChild(makeRun(before, 'none'))
  oe.appendChild(makeRun(selected, 'all'))
  oe.appendChild(makeRun(after, 'none'))
  oe.setAttribute('selected', 'partial')
  let parent = oe.parentElement
  while (parent) {
    parent.setAttribute('selected', 'partial')
    parent = parent.parentElement
  }
  return new dom.window.XMLSerializer().serializeToString(doc)
}

const partialPage = plainPageXml(['前缀**加粗**后缀'])
const partialSelection = partialMarkupSelection(
  partialPage,
  '{11111111-1111-4111-8111-111111111111}{10}{B0}',
  '前缀',
  '**加粗**',
  '后缀',
)
const renderSelPartial = await runInPlaceConversion(
  { action: 'renderSelection', pageXml: partialPage, selectionXml: partialSelection },
  parse,
)
const partialLines = bodyTextLines(renderSelPartial.xml)
assert.deepEqual(partialLines, ['前缀', '加粗', '后缀'], '局部选区应只替换选中文字并保留前后文字')
assert.ok(renderSelPartial.xml.includes('omk-source'), '局部选区转换没有生成渲染节点')

// 8) 光标停靠（空 T 的 selected="all"）或无选区标记内容时，不应误当成整页选区
const caretDoc = parse(plainPageXml(lines))
for (const el of Array.from(caretDoc.getElementsByTagName('*'))) el.setAttribute('selected', 'none')
const caretOe = Array.from(caretDoc.getElementsByTagNameNS(ONE, 'OE')).find(
  (el) => el.getAttribute('objectID') === '{11111111-1111-4111-8111-111111111111}{10}{B0}',
)!
const caretT = caretDoc.createElementNS(ONE, 'one:T')
caretT.setAttribute('selected', 'all')
caretOe.appendChild(caretT)
await assert.rejects(
  () =>
    runInPlaceConversion(
      { action: 'renderSelection', pageXml: plainPageXml(lines), selectionXml: new dom.window.XMLSerializer().serializeToString(caretDoc) },
      parse,
    ),
  /当前没有选中内容/,
)
console.log('真实选区标记（整页/局部/光标停靠）通过')

// 9) 空选区 / 已是源码时还原应给出中文错误
await assert.rejects(
  () => runInPlaceConversion({ action: 'restoreSelection', pageXml: plainPageXml(lines), selectionXml: markupSelectionFromPage(plainPageXml(lines), [selectedIds[0]]) }, parse),
  /选区中没有 Markdown 渲染内容/,
)
console.log('选区边界错误提示通过')

// 10) OneNote 读回会把 QuickStyleDef 压缩重排（如 h1 变成 index=1、p 变成 index=2），
//     写入已存在页面时必须按样式名解析实际索引，还原出的源码行不能被套成 h1 的 22pt。
function renumberQuickStyles(xml: string, order: string[]): string {
  const doc = parse(xml)
  const root = doc.documentElement
  const defs = Array.from(root.children).filter((child) => child.localName === 'QuickStyleDef')
  const byName = new Map(defs.map((def) => [def.getAttribute('name') ?? '', def]))
  const selected = order.map((name) => byName.get(name)).filter((def): def is Element => !!def)
  const remap = new Map<string, string>()
  selected.forEach((def, index) => remap.set(def.getAttribute('index') ?? '', String(index)))
  for (const def of defs) root.removeChild(def)
  const insertBefore = root.firstChild
  selected.forEach((def, index) => {
    def.setAttribute('index', String(index))
    root.insertBefore(def, insertBefore)
  })
  for (const el of Array.from(doc.getElementsByTagName('*'))) {
    const raw = el.getAttribute('quickStyleIndex')
    if (raw === null) continue
    const mapped = remap.get(raw)
    if (mapped !== undefined) el.setAttribute('quickStyleIndex', mapped)
  }
  return new dom.window.XMLSerializer().serializeToString(doc)
}

const compactPage = renumberQuickStyles(readback, ['PageTitle', 'h1', 'p', 'ul > p'])
const compactRestore = await runInPlaceConversion({ action: 'restoreAll', pageXml: compactPage }, parse)
const compactDoc = parse(compactRestore.xml)
const compactDefs = Array.from(compactDoc.documentElement.children).filter((child) => child.localName === 'QuickStyleDef')
const pDef = compactDefs.find((def) => def.getAttribute('name') === 'p')
assert.ok(pDef, '重排后页面缺少 p 快速样式定义')
const pIndex = pDef.getAttribute('index')
const restoredSourceOes = Array.from(compactDoc.documentElement.getElementsByTagNameNS(ONE, 'OE')).filter(
  (oe) => !isInsideTitle(oe),
)
for (const oe of restoredSourceOes) {
  assert.equal(oe.getAttribute('quickStyleIndex'), pIndex, '还原出的源码行没有使用页面实际的 p 样式索引')
  assert.match(oe.getAttribute('style') ?? '', /font-size:11\.0pt/, '还原出的源码行缺少 11pt 内联字号')
}
console.log('重排 QuickStyleDef 后整页还原源码样式正确')

// 在重排页面（h1=1、p=2）上把源码选区重新渲染，生成节点也应使用页面实际索引
const compactSourcePage = simulateReadback(compactRestore.xml)
const compactSourceDoc = parse(compactSourcePage)
const compactSourceIds = Array.from(compactSourceDoc.documentElement.getElementsByTagNameNS(ONE, 'OE'))
  .filter((oe) => !isInsideTitle(oe))
  .slice(0, 3)
  .map((oe) => oe.getAttribute('objectID') ?? '')
const compactSelection = selectionFromPage(compactSourcePage, compactSourceIds)
const compactRenderSel = await runInPlaceConversion(
  { action: 'renderSelection', pageXml: compactSourcePage, selectionXml: compactSelection },
  parse,
)
const compactRenderDoc = parse(compactRenderSel.xml)
const compactRenderDefs = Array.from(compactRenderDoc.documentElement.children).filter((child) => child.localName === 'QuickStyleDef')
const nameOfIndex = new Map(compactRenderDefs.map((def) => [def.getAttribute('index'), def.getAttribute('name')]))
const newRenderedOes = Array.from(compactRenderDoc.documentElement.getElementsByTagNameNS(ONE, 'OE')).filter(
  (oe) => !isInsideTitle(oe) && Array.from(oe.children).some((child) => child.localName === 'Meta'),
)
const headingOe = newRenderedOes.find((oe) =>
  Array.from(oe.children).some((child) => child.localName === 'Meta' && child.getAttribute('name') === 'omk-type'),
)
const paragraphOe = newRenderedOes.find((oe) =>
  Array.from(oe.children).some((child) => child.localName === 'Meta' && child.getAttribute('name') === 'omk-source' && !child.getAttribute('content')?.startsWith('#')),
)
assert.ok(headingOe && paragraphOe, '选区渲染没有生成标题与段落节点')
assert.equal(nameOfIndex.get(headingOe.getAttribute('quickStyleIndex')), 'h1', '新渲染的标题没有映射到页面实际的 h1 样式')
assert.equal(nameOfIndex.get(paragraphOe.getAttribute('quickStyleIndex')), 'p', '新渲染的段落没有映射到页面实际的 p 样式')
console.log('重排 QuickStyleDef 后选区渲染样式索引正确')

// 11) 导入 Markdown 时生成全新页面内容；导出当前页 Markdown
const importedSource = '# 导入标题\n\n导入段落 **加粗** 与 `代码`\n\n- 导入列表一\n- 导入列表二'
const importedTitle = '导入文件'
const importedPage = await runInPlaceConversion(
  {
    action: 'importMarkdown',
    pageXml: plainPageXml(['旧源码行']),
    markdown: importedSource,
    pageName: importedTitle,
  } as Parameters<typeof runInPlaceConversion>[0],
  parse,
)
assert.equal(importedPage.changed, true)
assert.ok(importedPage.xml.includes('omk-source'), '导入后没有立即生成渲染内容')
assert.equal(parseOneNotePage(importedPage.xml, parse).markdown, importedSource, '导入渲染结果无法还原为导入的 Markdown')
const importedRoot = parse(importedPage.xml).documentElement
assert.equal(importedRoot.getAttribute('ID') ?? '', '', '导入内容不应携带当前页面 ID')
assert.equal(importedRoot.getAttribute('name'), importedTitle, '导入页面标题没有使用指定文件名')
assert.equal(
  importedRoot.getElementsByTagNameNS(ONE, 'Title')[0]?.textContent,
  importedTitle,
  '导入页面可见标题没有使用指定文件名',
)
assert.ok(!importedPage.xml.includes('旧源码行'), '导入结果不应包含当前页面旧正文')
assert.ok(!/\bobjectID="/.test(importedPage.xml), '新建页面的导入内容不应复用当前页面 objectID')
const exportedRendered = await runInPlaceConversion({ action: 'exportMarkdown', pageXml: importedPage.xml }, parse)
assert.equal(exportedRendered.changed, false, '导出不应改动页面')
assert.equal(exportedRendered.markdown, importedSource, '渲染页面导出的 Markdown 与原文不一致')
const exportedPlain = await runInPlaceConversion({ action: 'exportMarkdown', pageXml: plainPageXml(lines) }, parse)
assert.equal(exportedPlain.markdown, source, '源码页面导出的 Markdown 与原文不一致')
const exportedMixed = await runInPlaceConversion({ action: 'exportMarkdown', pageXml: renderSelReadback }, parse)
assert.equal(exportedMixed.markdown, source, '混合状态导出的 Markdown 与原文不一致')
await assert.rejects(
  () => runInPlaceConversion({ action: 'importMarkdown', pageXml: plainPageXml(lines), markdown: '   ' }, parse),
  /没有内容/,
)
const emptyPageXml =
  `<?xml version="1.0"?><one:Page xmlns:one="${ONE}" ID="${pageId}" name="${pageName}">` +
  `<one:Title><one:OE alignment="left" quickStyleIndex="0"><one:T><![CDATA[${pageName}]]></one:T></one:OE></one:Title>` +
  '<one:Outline><one:OEChildren/></one:Outline></one:Page>'
await assert.rejects(
  () => runInPlaceConversion({ action: 'exportMarkdown', pageXml: emptyPageXml }, parse),
  /没有可导出/,
)
// 新分区没有任何页面时，加载项只传一个空页面壳给转换页；导入不应依赖当前页内容
const barePageShell = `<?xml version="1.0"?><one:Page xmlns:one="${ONE}" lang="zh-CN"></one:Page>`
const importedFromEmptySection = await runInPlaceConversion(
  { action: 'importMarkdown', pageXml: barePageShell, markdown: '# 空分区导入\n\n正文', pageName: '空分区导入' },
  parse,
)
assert.equal(
  parseOneNotePage(importedFromEmptySection.xml, parse).markdown,
  '# 空分区导入\n\n正文',
  '空分区占位页导入的渲染结果无法还原',
)
assert.equal(parse(importedFromEmptySection.xml).documentElement.getAttribute('name'), '空分区导入', '空分区导入页面标题不一致')
console.log('导入 Markdown 生成新页内容与导出 Markdown 通过')

// 12) 源码行中的 XML/HTML 标签与实体：one:T 按 HTML 解析，源码必须转义后再写入
const xmlCodeSource = [
  '```xml',
  '<root>',
  '  <item id="1" name="中文 & 符号">value &amp; more</item>',
  '  <empty />',
  '',
  '</root>',
  '```',
].join('\n')
const xmlCodeLines = xmlCodeSource.split('\n')
const escapeSourceLine = (line: string) =>
  line.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
const xmlPlainPage = plainPageXml(xmlCodeLines.map(escapeSourceLine))
const xmlRendered = await runInPlaceConversion({ action: 'renderAll', pageXml: xmlPlainPage }, parse)
assert.equal(parseOneNotePage(xmlRendered.xml, parse).markdown, xmlCodeSource, 'XML 代码块渲染后 Markdown 不一致')
const xmlReadback = simulateReadback(xmlRendered.xml)
const xmlRestored = await runInPlaceConversion({ action: 'restoreAll', pageXml: xmlReadback }, parse)
// 模拟 OneNote 将 one:T 的 CDATA 当作 HTML 解析后展示的文本；未转义的 XML 标签会被解析掉
const oneNoteVisibleLines = Array.from(parse(xmlRestored.xml).documentElement.getElementsByTagNameNS(ONE, 'OE'))
  .filter((oe) => !isInsideTitle(oe))
  .map((oe) => {
    const html = Array.from(oe.children).find((child) => child.localName === 'T')?.textContent ?? ''
    const div = dom.window.document.createElement('div')
    div.innerHTML = html
    return (div.textContent ?? '').replace(/ /g, ' ')
  })
assert.deepEqual(oneNoteVisibleLines, xmlCodeLines, '还原后的源码行被 OneNote 当成 HTML 解析，XML/HTML 标签与实体丢失')
const xmlRerendered = await runInPlaceConversion({ action: 'renderAll', pageXml: xmlRestored.xml }, parse)
assert.equal(
  parseOneNotePage(xmlRerendered.xml, parse).markdown,
  xmlCodeSource,
  '还原后的 XML 代码块再次整页转换不一致',
)
console.log('源码还原时 HTML/XML 特殊字符转义通过')

// 13) OneNote 对空文本 OE 可能不写选区标记：选中含空行的 markmap 源码块时仍应完整转换
const markmapSourceLines = [
  '```markmap',
  '# Linux',
  '',
  '  ',
  '## init',
  '- Systemd',
  '',
  '- OpenRC',
  '```',
]
const markmapSource = markmapSourceLines.join('\n')
const markmapSourcePage = plainPageXml(markmapSourceLines)
const markmapSourceDoc = parse(markmapSourcePage)
const markmapOutline = Array.from(markmapSourceDoc.documentElement.getElementsByTagNameNS(ONE, 'Outline')).find((el) => !isInsideTitle(el))!
const markmapSourceOes = Array.from(markmapOutline.getElementsByTagNameNS(ONE, 'OEChildren')[0]!.children).filter(
  (child) => child.localName === 'OE',
)
assert.equal(markmapSourceOes.length, markmapSourceLines.length, '测试前提失败：源码行 OE 数量不一致')
// 模拟 OneNote：只标记非空文本行，空行 OE 保持 selected="none"
const markmapSelectedIds = markmapSourceOes
  .filter((_, index) => markmapSourceLines[index]!.trim() !== '')
  .map((oe) => oe.getAttribute('objectID') ?? '')
const markmapSourceSelection = markupSelectionFromPage(markmapSourcePage, markmapSelectedIds)
const markmapRenderedSelection = await runInPlaceConversion(
  { action: 'renderSelection', pageXml: markmapSourcePage, selectionXml: markmapSourceSelection },
  parse,
)
assert.equal(
  parseOneNotePage(markmapRenderedSelection.xml, parse).markdown,
  markmapSource,
  '选区转换应保留 markmap 源码块中的空行',
)
const markmapRenderedReadback = simulateReadback(markmapRenderedSelection.xml)
const markmapRenderedRoot = Array.from(parse(markmapRenderedReadback).documentElement.getElementsByTagNameNS(ONE, 'OE')).find(
  (oe) =>
    !isInsideTitle(oe) &&
    Array.from(oe.children).some((child) => child.localName === 'Meta' && child.getAttribute('name') === 'omk-type'),
)
assert.ok(markmapRenderedRoot, '测试前提失败：选区转换后没有找到 markmap 渲染块')
const markmapRestoredAgain = await runInPlaceConversion(
  {
    action: 'restoreSelection',
    pageXml: markmapRenderedReadback,
    selectionXml: markupSelectionFromPage(markmapRenderedReadback, [markmapRenderedRoot.getAttribute('objectID') ?? '']),
  },
  parse,
)
assert.deepEqual(
  bodyTextLines(markmapRestoredAgain.xml),
  markmapSourceLines,
  '含空行的 markmap 选区渲染后应可完整还原源码',
)
console.log('含空行源码选区转换通过')

// 13.1) 同类问题：mermaid architecture-beta 代码块中间有空行，选区标记可能跳过空行 OE
const mermaidBlankLines = [
  '```mermaid',
  'architecture-beta',
  '    group api(cloud)[API]',
  '',
  '    service db(database)[数据库] in api',
  '',
  '    db:L -- R:server',
  '```',
]
const mermaidBlankSource = mermaidBlankLines.join('\n')
const mermaidBlankPage = plainPageXml(mermaidBlankLines)
const mermaidBlankOes = Array.from(parse(mermaidBlankPage).documentElement.getElementsByTagNameNS(ONE, 'Outline'))
  .find((el) => !isInsideTitle(el))!
  .getElementsByTagNameNS(ONE, 'OEChildren')[0]!
const mermaidBlankOeList = Array.from(mermaidBlankOes.children).filter((child) => child.localName === 'OE')
assert.equal(mermaidBlankOeList.length, mermaidBlankLines.length, '测试前提失败：mermaid 源码行 OE 数量不一致')
const mermaidBlankIds = mermaidBlankOeList
  .filter((_, index) => mermaidBlankLines[index]!.trim() !== '')
  .map((child) => child.getAttribute('objectID') ?? '')
const mermaidBlankSelection = markupSelectionFromPage(mermaidBlankPage, mermaidBlankIds)
const mermaidBlankConverted = await runInPlaceConversion(
  { action: 'renderSelection', pageXml: mermaidBlankPage, selectionXml: mermaidBlankSelection },
  parse,
)
assert.equal(
  parseOneNotePage(mermaidBlankConverted.xml, parse).markdown,
  mermaidBlankSource,
  '含空行的 mermaid 源码选区转换不应丢失空行',
)
console.log('含空行 mermaid 源码选区转换通过')

// 13.2) 单独还原一个已渲染代码块时，与前后已渲染块之间应保留 Markdown 空行
const codeContextSource = ['**代码块：**', '', '```python', 'print(1)', '```', '', '**提示框：**'].join('\n')
const codeContextNodes = await markdownToNodes(codeContextSource)
const codeContextRendered = buildPageXml(codeContextNodes, { pageId, name: pageName })
const codeContextReadback = simulateReadback(codeContextRendered)
const codeContextOe = Array.from(parse(codeContextReadback).documentElement.getElementsByTagNameNS(ONE, 'OE')).find(
  (oe) =>
    !isInsideTitle(oe) &&
    Array.from(oe.children).some(
      (child) => child.localName === 'Meta' && child.getAttribute('name') === 'omk-type' && child.getAttribute('content') === 'code-python',
    ),
)
assert.ok(codeContextOe, '测试前提失败：没有找到已渲染代码块')
const codeContextSelection = markupSelectionFromPage(codeContextReadback, [codeContextOe.getAttribute('objectID') ?? ''])
const codeContextRestored = await runInPlaceConversion(
  { action: 'restoreSelection', pageXml: codeContextReadback, selectionXml: codeContextSelection },
  parse,
)
assert.deepEqual(
  bodyTextLines(codeContextRestored.xml),
  ['代码块：', '', '```python', 'print(1)', '```', '', '提示框：'],
  '还原代码块选区后，源码块前后与相邻渲染块之间应保留空行',
)
// 再把还原出的源码代码块选区内转换回渲染块：作为边界的空行 OE 应被对称回收
const codeContextRestoredReadback = simulateReadback(codeContextRestored.xml)
const codeContextRestoredDoc = parse(codeContextRestoredReadback)
const codeContextOutline = Array.from(codeContextRestoredDoc.documentElement.getElementsByTagNameNS(ONE, 'Outline')).find(
  (el) => !isInsideTitle(el),
)!
const codeContextBodyOes = Array.from(codeContextOutline.getElementsByTagNameNS(ONE, 'OEChildren')[0]!.children).filter(
  (child) => child.localName === 'OE',
)
const sourceFenceIds = codeContextBodyOes
  .filter((oe) => {
    const text = (oe.textContent ?? '').replace(/<[^>]*>/g, '').trim()
    return text === '```python' || text === 'print(1)' || text === '```'
  })
  .map((oe) => oe.getAttribute('objectID') ?? '')
assert.equal(sourceFenceIds.length, 3, '测试前提失败：没有找到还原后的代码块源码行')
const codeContextRenderBack = await runInPlaceConversion(
  {
    action: 'renderSelection',
    pageXml: codeContextRestoredReadback,
    selectionXml: markupSelectionFromPage(codeContextRestoredReadback, sourceFenceIds),
  },
  parse,
)
const renderBackOutline = Array.from(parse(codeContextRenderBack.xml).documentElement.getElementsByTagNameNS(ONE, 'Outline')).find(
  (el) => !isInsideTitle(el),
)!
const renderBackBodyOes = Array.from(renderBackOutline.getElementsByTagNameNS(ONE, 'OEChildren')[0]!.children).filter(
  (child) => child.localName === 'OE',
)
assert.equal(renderBackBodyOes.length, 3, '重新渲染选区后，选区两侧的边界空行 OE 应被回收')
assert.ok(!codeContextRenderBack.xml.includes('<one:T><![CDATA[]]></one:T>'), '不应残留空白源码 OE')
assert.equal(
  parseOneNotePage(codeContextRenderBack.xml, parse).markdown,
  codeContextSource,
  '还原选区后再渲染选区应回到相同 Markdown',
)
console.log('选区还原保留块间空行并在重新渲染时回收通过')

// 13.3) 还原选区时同时选中了已还原的源码行和未还原的渲染块：不能丢掉已还原内容
const mixedTipOe = codeContextBodyOes.find(
  (oe) =>
    Array.from(oe.children).some(
      (child) => child.localName === 'Meta' && child.getAttribute('name') === 'omk-source' && child.getAttribute('content') === '**提示框：**',
    ),
)
assert.ok(mixedTipOe, '测试前提失败：没有找到已渲染的提示框段落')
const mixedSelectionIds = [...sourceFenceIds, mixedTipOe.getAttribute('objectID') ?? '']
const mixedSelection = markupSelectionFromPage(codeContextRestoredReadback, mixedSelectionIds)
const mixedConverted = await runInPlaceConversion(
  { action: 'renderSelection', pageXml: codeContextRestoredReadback, selectionXml: mixedSelection },
  parse,
)
const mixedConvertedExported = await runInPlaceConversion({ action: 'exportMarkdown', pageXml: mixedConverted.xml }, parse)
assert.equal(
  mixedConvertedExported.markdown,
  codeContextSource,
  '转换选区包含已还原源码行时，不能把已还原的源码删掉',
)
const mixedRestored = await runInPlaceConversion(
  { action: 'restoreSelection', pageXml: codeContextRestoredReadback, selectionXml: mixedSelection },
  parse,
)
const mixedExported = await runInPlaceConversion({ action: 'exportMarkdown', pageXml: mixedRestored.xml }, parse)
assert.equal(
  mixedExported.markdown,
  codeContextSource,
  '还原选区包含已还原源码行时，不能把已还原的源码删掉',
)
console.log('混合选区转换与还原保留已还原源码通过')

console.log('全部原地转换用例通过')
