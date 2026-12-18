/**
 * OneNote 内原地转换（无独立编辑器窗口）：
 * - renderAll：把整页 Markdown 源码转换为 OneNote 渲染内容
 * - restoreAll：把整页渲染内容还原为 Markdown 源码
 * - renderSelection：把选中的 Markdown 源码原地转换为渲染内容
 * - restoreSelection：把选中的渲染内容原地还原为 Markdown 源码
 *
 * 复用 src/core/ 中的 Markdown 解析、OneNote XML 构建、同步锚点与还原逻辑。
 * 纯函数只处理 XML 字符串，由加载项通过隐藏 WebView2 调用后经 COM 写回。
 */
import { escapeHtml, markdownToNodes } from './markdown'
import { renderMermaidNodes } from './mermaid'
import {
  buildOutlineChildrenXml,
  buildPageXml,
  QUICK_STYLE_NAMES,
  QS,
  quickStyleDefAttributes,
} from './xmlBuilder'
import { createSyncPlan } from './objectSync'
import { SOURCE_LINE_STYLE } from './textEdit'
import { browserParse, metaValue, parseOneNotePage, type ParseXml } from './xmlParser'
import { ONE_NAMESPACE, type MdNode } from './types'

export type InPlaceAction =
  | 'renderAll'
  | 'restoreAll'
  | 'renderSelection'
  | 'restoreSelection'
  | 'importMarkdown'
  | 'exportMarkdown'

export interface InPlaceRequest {
  action: InPlaceAction
  pageXml: string
  selectionXml?: string
  /** 导入的 Markdown 原文（action 为 importMarkdown 时使用）。 */
  markdown?: string
  /** 导入后新页面的标题；未提供时回退到当前页名称。 */
  pageName?: string
  /** 导入的 Markdown 文件所在目录，用于解析相对图片路径。 */
  baseDir?: string
}

export interface InPlaceResult {
  xml: string
  changed: boolean
  message: string
  /** 导出的 Markdown 文本（action 为 exportMarkdown 时返回）。 */
  markdown?: string
}

const ONE_NS = ONE_NAMESPACE

function childrenByLocalName(parent: Element, localName: string): Element[] {
  return Array.from(parent.children).filter((child) => child.localName === localName)
}

function childByLocalName(parent: Element, localName: string): Element | null {
  return childrenByLocalName(parent, localName)[0] ?? null
}

function hasParserError(doc: Document): boolean {
  return doc.getElementsByTagName('parsererror').length > 0
}

function parsePageDoc(xml: string, parse: ParseXml, label: string): Document {
  if (!xml || !xml.trim()) throw new Error(`${label}为空`)
  const doc = parse(xml)
  if (hasParserError(doc) || doc.documentElement.localName !== 'Page') {
    throw new Error(`${label}不是有效的 OneNote 页面 XML`)
  }
  return doc
}

function serializeXml(doc: Document): string {
  const Serializer = doc.defaultView?.XMLSerializer ?? globalThis.XMLSerializer
  return new Serializer().serializeToString(doc)
}

function serializeWithDeclaration(doc: Document): string {
  const text = serializeXml(doc)
  return text.startsWith('<?xml') ? text : `<?xml version="1.0"?>${text}`
}

function parseFragment(doc: Document, fragmentXml: string, parse: ParseXml): Element[] {
  const wrapped = `<one:Root xmlns:one="${ONE_NS}">${fragmentXml}</one:Root>`
  const fragmentDoc = parse(wrapped)
  if (hasParserError(fragmentDoc)) throw new Error('生成的转换内容不是有效的 XML')
  return Array.from(fragmentDoc.documentElement.children).map((element) => doc.importNode(element, true) as Element)
}

function decodeEntities(text: string): string {
  return text
    .replace(/&#x([0-9a-f]+);/gi, (_, hex: string) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec: string) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&nbsp;/g, ' ')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
}

/** OneNote 的 one:T 内部通常是内联 HTML（span/br），转换为纯文本并保留换行。 */
function htmlToPlainText(content: string): string {
  if (!content) return ''
  let text = content
    .replace(/<\s*br\s*\/?\s*>\s*/gi, '\n')
    .replace(/<one:Br\s*\/?>\s*/gi, '\n')
    .replace(/<[^>]*>/g, '')
  // OneNote 在 CDATA 里偶尔写入换行实体或 CRLF
  text = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n')
  return decodeEntities(text)
}

function oeDirectText(oe: Element): string {
  return childrenByLocalName(oe, 'T')
    .map((text) => htmlToPlainText(text.textContent ?? ''))
    .join('')
}

function isInsideTitle(element: Element): boolean {
  let parent = element.parentElement
  while (parent) {
    if (parent.localName === 'Title') return true
    parent = parent.parentElement
  }
  return false
}

function isRenderedElement(element: Element): boolean {
  const metas = Array.from(element.getElementsByTagNameNS(ONE_NS, 'Meta'))
  return metas.some((meta) => {
    const name = meta.getAttribute('name') ?? ''
    return name === 'omk-source' || name.startsWith('omk-type')
  })
}

function docHasOmkSource(doc: Document): boolean {
  return Array.from(doc.getElementsByTagNameNS(ONE_NS, 'Meta')).some(
    (meta) => meta.getAttribute('name') === 'omk-source',
  )
}

function bodyOesOfOutline(outline: Element): Element[] {
  const result: Element[] = []
  for (const children of childrenByLocalName(outline, 'OEChildren')) {
    result.push(...childrenByLocalName(children, 'OE'))
  }
  return result
}

function bodyOutlines(doc: Document): Element[] {
  return Array.from(doc.getElementsByTagNameNS(ONE_NS, 'Outline')).filter((outline) => !isInsideTitle(outline))
}

/** 纯源码页面：OE 没有 omk 元数据，按行还原为 Markdown 文本。 */
function plainLinesFromOes(objects: Element[], depth: number): string[] {
  const lines: string[] = []
  for (const oe of objects) {
    const text = oeDirectText(oe).replace(/\r\n/g, '\n').replace(/\r/g, '\n')
    const list = childByLocalName(oe, 'List')
    const tag = childByLocalName(oe, 'Tag')
    let marker = ''
    if (tag) marker = tag.getAttribute('completed') === 'false' ? '- [ ] ' : '- [x] '
    else if (list) marker = childByLocalName(list, 'Number') ? '1. ' : '- '
    const indent = ' '.repeat(Math.max(0, depth))
    const textLines = text.split('\n')
    for (let index = 0; index < textLines.length; index++) {
      lines.push(`${index === 0 ? indent + marker : indent}${textLines[index]}`)
    }
    const children = childByLocalName(oe, 'OEChildren')
    if (children) {
      lines.push(...plainLinesFromOes(childrenByLocalName(children, 'OE'), depth + 2))
    }
  }
  return lines
}

function plainSourceFromDoc(doc: Document): string {
  const lines: string[] = []
  for (const outline of bodyOutlines(doc)) {
    lines.push(...plainLinesFromOes(bodyOesOfOutline(outline), 0))
  }
  if (lines.length === 0) {
    // 有些选区 XML 可能不带 Outline，直接收集最外层正文 OE
    const allOes = Array.from(doc.getElementsByTagNameNS(ONE_NS, 'OE')).filter((oe) => !isInsideTitle(oe))
    const tops = allOes.filter((oe) => {
      let parent = oe.parentElement
      while (parent) {
        if (parent.localName === 'OE') return false
        parent = parent.parentElement
      }
      return true
    })
    lines.push(...plainLinesFromOes(tops, 0))
  }
  return lines.join('\n')
}

function markdownFromSingleOe(oe: Element, parse: ParseXml): string {
  try {
    const Serializer = oe.ownerDocument.defaultView?.XMLSerializer ?? globalThis.XMLSerializer
    const inner = new Serializer().serializeToString(oe)
    const synthetic = `<one:Page xmlns:one="${ONE_NS}"><one:Outline><one:OEChildren>${inner}</one:OEChildren></one:Outline></one:Page>`
    const parsed = parseOneNotePage(synthetic, parse)
    if (parsed.nodes.length > 0) return parsed.markdown
  } catch {
    // 解析失败时退回纯文本
  }
  return plainLinesFromOes([oe], 0).join('\n')
}

function isListLine(line: string): boolean {
  return /^\s*(?:[-+*]\s|\d+[.)]\s)/.test(line)
}

function extractPageSource(pageXml: string, parse: ParseXml): string {
  const doc = parsePageDoc(pageXml, parse, '当前页面 XML ')
  const outlines = bodyOutlines(doc)
  const topOes = outlines.flatMap(bodyOesOfOutline)
  if (topOes.length === 0) {
    throw new Error('当前页面没有可转换的内容，请先在 OneNote 页面中输入 Markdown 源码')
  }
  if (!docHasOmkSource(doc)) {
    return plainSourceFromDoc(doc)
  }
  if (outlines.length === 1 && topOes.every(isRenderedElement)) {
    try {
      const parsed = parseOneNotePage(pageXml, parse)
      if (parsed.nodes.length > 0) return parsed.markdown
    } catch {
      // 回退到逐块提取
    }
  }

  // 混合状态（部分选区已转换、部分仍是源码）或存在多个 Outline：按页面顺序逐行拼接。
  // 相邻的已渲染块如果块类型不同（例如段落后面接列表）补一个空行，保持 Markdown 块边界。
  const lines: string[] = []
  let previousRendered = false
  let previousKind: 'list' | 'block' | 'blank' = 'blank'
  const pushPlainLine = (line: string) => {
    const kind: 'list' | 'block' | 'blank' = !line.trim() ? 'blank' : isListLine(line) ? 'list' : 'block'
    if (kind !== 'blank' && previousRendered && previousKind !== 'blank' && !(kind === 'list' && previousKind === 'list')) {
      lines.push('')
    }
    lines.push(line)
    previousRendered = false
    previousKind = kind
  }
  for (const outline of outlines) {
    for (const oe of bodyOesOfOutline(outline)) {
      // 已渲染内容走 parseOneNotePage；其余没有渲染元数据的行都保持为未转换源码行（包括用户在 OneNote 中新建的行）。
      if (isRenderedElement(oe)) {
        const markdown = markdownFromSingleOe(oe, parse)
        const mdLines = sourceLines(markdown)
        const nonEmpty = mdLines.filter((line) => line.trim())
        if (nonEmpty.length === 0) continue
        const kind = isListLine(nonEmpty[0]) ? 'list' : 'block'
        if (previousKind !== 'blank' && !(kind === 'list' && previousKind === 'list')) {
          lines.push('')
        }
        lines.push(...mdLines)
        previousRendered = true
        previousKind = isListLine(nonEmpty[nonEmpty.length - 1]) ? 'list' : 'block'
      } else {
        for (const line of plainLinesFromOes([oe], 0)) pushPlainLine(line)
      }
    }
  }
  return lines.join('\n')
}

function sourceLines(source: string): string[] {
  return source.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n')
}

const SOURCE_STYLE = SOURCE_LINE_STYLE

/**
 * OneNote 读回页面时会压缩并重排 `QuickStyleDef` 的索引（例如只剩 PageTitle + h1 时 h1 就是 index=1）。
 * 写入已存在页面不能假定规范索引仍然成立，必须按样式名解析页面实际索引；
 * 页面缺少的标准样式定义按规范补回，避免新内容落到别的样式上。
 */
function ensureQuickStyleDefs(doc: Document): Map<string, number> {
  const root = doc.documentElement
  const existing = childrenByLocalName(root, 'QuickStyleDef')
  const styles = new Map<string, number>()
  let maxIndex = -1
  for (const def of existing) {
    const index = Number(def.getAttribute('index'))
    const name = def.getAttribute('name') ?? ''
    if (!Number.isInteger(index)) continue
    maxIndex = Math.max(maxIndex, index)
    if (name && !styles.has(name)) styles.set(name, index)
  }
  let anchor: Element | null = existing[existing.length - 1] ?? null
  for (let canonical = 0; canonical < QUICK_STYLE_NAMES.length; canonical++) {
    const name = QUICK_STYLE_NAMES[canonical]!
    if (styles.has(name)) continue
    const attributes = quickStyleDefAttributes(canonical)
    if (!attributes) continue
    const def = doc.createElementNS(ONE_NS, 'one:QuickStyleDef')
    const index = ++maxIndex
    def.setAttribute('index', String(index))
    for (const [key, value] of Object.entries(attributes)) def.setAttribute(key, value)
    if (anchor && anchor.parentNode === root) root.insertBefore(def, anchor.nextSibling)
    else root.insertBefore(def, root.firstChild)
    anchor = def
    styles.set(name, index)
  }
  return styles
}

function resolveQuickStyleIndex(styles: Map<string, number>, canonicalIndex: number): number {
  const name = QUICK_STYLE_NAMES[canonicalIndex]
  const actual = name ? styles.get(name) : undefined
  return actual ?? canonicalIndex
}

/** 规范索引构建出的片段写入已存在页面前，把 quickStyleIndex 换成页面实际索引。 */
function remapQuickStyleIndexes(nodes: Element[], styles: Map<string, number>): void {
  for (const root of nodes) {
    const elements = [root, ...Array.from(root.getElementsByTagNameNS(ONE_NS, '*'))]
    for (const element of elements) {
      const raw = element.getAttribute('quickStyleIndex')
      if (raw === null) continue
      const canonicalIndex = Number(raw)
      if (!Number.isInteger(canonicalIndex)) continue
      const name = QUICK_STYLE_NAMES[canonicalIndex]
      const actual = name ? styles.get(name) : undefined
      if (actual !== undefined) element.setAttribute('quickStyleIndex', String(actual))
    }
  }
}

function createSourceOe(doc: Document, text: string, styleIndex: number): Element {
  const oe = doc.createElementNS(ONE_NS, 'one:OE')
  oe.setAttribute('alignment', 'left')
  oe.setAttribute('quickStyleIndex', String(styleIndex))
  oe.setAttribute('style', SOURCE_STYLE)
  const mark = doc.createElementNS(ONE_NS, 'one:Meta')
  mark.setAttribute('name', 'omk-raw-line')
  mark.setAttribute('content', '1')
  oe.appendChild(mark)
  // one:T 的内容是 OneNote 会按 HTML 解析的富文本；源码里的 < > & 必须先转义，
  // 否则 XML/HTML 标签会被 OneNote 吃掉、实体（如 &amp;）会被解码。
  const html = escapeHtml(text)
  const run = doc.createElementNS(ONE_NS, 'one:T')
  if (html.includes(']]>')) run.appendChild(doc.createTextNode(html))
  else run.appendChild(doc.createCDATASection(html))
  oe.appendChild(run)
  return oe
}

function createSourceNodes(doc: Document, source: string, styleIndex: number): Element[] {
  return sourceLines(source).map((line) => createSourceOe(doc, line, styleIndex))
}

function replaceSourceBody(pageDoc: Document, source: string): void {
  const outlines = bodyOutlines(pageDoc)
  if (outlines.length === 0) throw new Error('页面里找不到正文大纲，无法还原源码')
  const outline = outlines[0]
  for (const extra of outlines.slice(1)) extra.parentNode?.removeChild(extra)

  let children = childByLocalName(outline, 'OEChildren')
  if (!children) {
    children = pageDoc.createElementNS(ONE_NS, 'one:OEChildren')
    outline.appendChild(children)
  }
  for (const child of Array.from(children.children)) {
    if (child.localName !== 'ChildOELayout') children.removeChild(child)
  }
  const styleIndex = resolveQuickStyleIndex(ensureQuickStyleDefs(pageDoc), QS.p)
  for (const node of createSourceNodes(pageDoc, source, styleIndex)) children.appendChild(node)
}

async function renderNodes(source: string): Promise<MdNode[]> {
  if (!source.trim()) throw new Error('没有可转换的 Markdown 源码')
  return renderMermaidNodes(await markdownToNodes(source))
}

function updatePageAttributesCheck(pageDoc: Document): void {
  if (pageDoc.documentElement.localName !== 'Page') throw new Error('当前页面 XML 无效')
}

function isSelectedMarkupValue(value: string | null): boolean {
  if (!value) return false
  const normalized = value.trim().toLowerCase()
  return normalized === 'all' || normalized === 'partial' || normalized === 'true'
}

function hasSelectionMarkup(doc: Document): boolean {
  return Array.from(doc.getElementsByTagName('*')).some((element) => element.hasAttribute('selected'))
}

type OeSelectionState = 'none' | 'all' | 'partial'

function oeSelectionState(oe: Element): OeSelectionState {
  const attr = (oe.getAttribute('selected') ?? '').trim().toLowerCase()
  if (attr === 'all' || attr === 'true') return 'all'
  const directTs = childrenByLocalName(oe, 'T')
  const selectedTs = directTs.filter((text) => isSelectedMarkupValue(text.getAttribute('selected')))
  const hasSelectedText = selectedTs.some((text) => (text.textContent ?? '').length > 0)
  const hasSelectedOther = Array.from(oe.children).some((child) => {
    const name = child.localName
    if (name === 'T' || name === 'OEChildren' || name === 'Meta' || name === 'List' || name === 'Tag') return false
    return isSelectedMarkupValue(child.getAttribute('selected'))
  })
  if (attr === 'partial' || selectedTs.length > 0 || hasSelectedOther) {
    return hasSelectedText || hasSelectedOther ? 'partial' : 'none'
  }
  return 'none'
}

function partialSelectedText(oe: Element): string | null {
  const directTs = childrenByLocalName(oe, 'T')
  if (directTs.length === 0) return null
  const selectedTs = directTs.filter((text) => isSelectedMarkupValue(text.getAttribute('selected')))
  if (selectedTs.length === 0 || selectedTs.length === directTs.length) return null
  return selectedTs.map((text) => text.textContent ?? '').join('')
}

function clearSelectedAttributes(element: Element): void {
  element.removeAttribute('selected')
  for (const child of Array.from(element.children)) clearSelectedAttributes(child)
}

function buildSelectionClone(doc: Document, oe: Element, state: OeSelectionState): Element {
  const clone = oe.cloneNode(true) as Element
  clearSelectedAttributes(clone)
  if (state === 'partial') {
    const selectedText = partialSelectedText(oe)
    if (selectedText !== null) {
      for (const text of childrenByLocalName(clone, 'T')) clone.removeChild(text)
      const replacement = doc.createElementNS(ONE_NS, 'one:T')
      replacement.appendChild(doc.createTextNode(selectedText))
      const nested = childByLocalName(clone, 'OEChildren')
      if (nested) clone.insertBefore(replacement, nested)
      else clone.appendChild(replacement)
    }
  }
  return clone
}

function escapeXmlAttribute(value: string): string {
  return value.replace(/&/g, '&amp;').replace(/"/g, '&quot;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

/** 空的源码行 OE：没有 omk 元数据、没有子块，且文本为空或仅空白。 */
function isBlankSourceOe(oe: Element): boolean {
  if (metaValue(oe, 'omk-source') !== null || metaValue(oe, 'omk-type') !== null) return false
  for (const child of Array.from(oe.children)) {
    if (child.localName !== 'T' && child.localName !== 'Meta') return false
  }
  return oeDirectText(oe).trim() === ''
}

/**
 * OneNote 的 piSelection 会返回整页 XML，并用 selected="none|partial|all" 标记选区：
 * 只有标记为 all/partial 且确实含选中文字或对象的节点属于选区；空 T 的 all 是光标停靠。
 * 这里把带选区标记的整页 XML 归一化为只包含选中内容的页面 XML，供后续匹配与转换复用。
 */
function normalizeSelectionXml(selectionXml: string, parse: ParseXml): string {
  const doc = parsePageDoc(selectionXml, parse, '当前选区 XML ')
  if (!hasSelectionMarkup(doc)) return selectionXml

  const bodyOes = Array.from(doc.getElementsByTagNameNS(ONE_NS, 'OE')).filter((oe) => !isInsideTitle(oe))
  const selectedStates = new Map<Element, OeSelectionState>()
  const selectedOrder: Element[] = []
  for (const oe of bodyOes) {
    let hasSelectedAncestor = false
    let parent = oe.parentElement
    while (parent) {
      if (parent.localName === 'OE' && !isInsideTitle(parent) && oeSelectionState(parent) !== 'none') {
        hasSelectedAncestor = true
        break
      }
      parent = parent.parentElement
    }
    if (hasSelectedAncestor) continue
    const state = oeSelectionState(oe)
    if (state === 'none') continue
    selectedStates.set(oe, state)
    selectedOrder.push(oe)
  }

  // OneNote 选中含空行的多行源码时，空文本 OE 可能没有选区标记；
  // 同一父级下相邻选中 OE 之间的空白源码行应补回选区，否则会被误判为不连续或丢失空行。
  for (const [parent, oes] of groupByParent(selectedOrder)) {
    const siblings = childrenByLocalName(parent, 'OE')
    const indexes = oes
      .map((oe) => siblings.indexOf(oe))
      .filter((index) => index >= 0)
      .sort((a, b) => a - b)
    for (let i = 1; i < indexes.length; i++) {
      for (let j = indexes[i - 1]! + 1; j < indexes[i]!; j++) {
        const gap = siblings[j]
        if (gap && isBlankSourceOe(gap)) selectedStates.set(gap, 'none')
      }
    }
  }

  const selected = bodyOes
    .filter((oe) => selectedStates.has(oe))
    .map((oe) => buildSelectionClone(doc, oe, selectedStates.get(oe) ?? 'none'))
  if (selected.length === 0) throw new Error('当前没有选中内容，请先在 OneNote 中选中要转换的内容')

  const pageId = escapeXmlAttribute(doc.documentElement.getAttribute('ID') ?? '')
  const shell = parsePageDoc(
    `<one:Page xmlns:one="${ONE_NS}" ID="${pageId}"><one:Outline><one:OEChildren></one:OEChildren></one:Outline></one:Page>`,
    parse,
    '当前选区 XML ',
  )
  const container = shell.getElementsByTagNameNS(ONE_NS, 'OEChildren')[0]
  for (const node of selected) container.appendChild(shell.importNode(node, true))
  return serializeWithDeclaration(shell)
}

function groupByParent(elements: Element[]): Map<Element, Element[]> {
  const groups = new Map<Element, Element[]>()
  for (const element of elements) {
    const parent = element.parentElement
    if (!parent) continue
    const list = groups.get(parent) ?? []
    list.push(element)
    groups.set(parent, list)
  }
  return groups
}

function selectionHasSourceMetadata(selectionXml: string, parse: ParseXml): boolean {
  const doc = parse(selectionXml)
  if (hasParserError(doc)) throw new Error('当前选区 XML 无法解析')
  return docHasOmkSource(doc)
}

function selectionSourceText(selectionXml: string, parse: ParseXml): string {
  try {
    // 选区可能同时包含已渲染块和已还原源码行，按混合页面规则提取，避免丢掉纯源码行
    return extractPageSource(selectionXml, parse)
  } catch {
    const doc = parsePageDoc(selectionXml, parse, '当前选区 XML ')
    return plainSourceFromDoc(doc)
  }
}

interface SelectionMatch {
  roots: Element[]
  parent: Element
  selectionTextById: Map<string, string>
}

function findSelectionRoots(pageDoc: Document, selectionDoc: Document): SelectionMatch {
  const pageOes = Array.from(pageDoc.getElementsByTagNameNS(ONE_NS, 'OE')).filter((oe) => !isInsideTitle(oe))
  const selectionOes = Array.from(selectionDoc.getElementsByTagNameNS(ONE_NS, 'OE')).filter((oe) => !isInsideTitle(oe))
  const pageByObjectId = new Map<string, Element>()
  for (const oe of pageOes) {
    const id = oe.getAttribute('objectID')
    if (id) pageByObjectId.set(id, oe)
  }

  const selectionTextById = new Map<string, string>()
  const matched = new Set<Element>()
  const matchedOrder: Element[] = []
  for (const selOe of selectionOes) {
    const id = selOe.getAttribute('objectID')
    if (!id) continue
    const pageOe = pageByObjectId.get(id)
    if (!pageOe) continue
    if (!selectionTextById.has(id)) selectionTextById.set(id, oeDirectText(selOe))
    if (!matched.has(pageOe)) {
      matched.add(pageOe)
      matchedOrder.push(pageOe)
    }
  }
  if (matched.size === 0) {
    throw new Error('没有找到选区对应的页面内容，请重新在 OneNote 中选中要转换的内容')
  }

  // 顶层列表被包在 omk-type="list" 容器 OE 的 OEChildren 中：如果选中的是该容器内的全部列表项，
  // 把容器本身提升为选区根，保证它与其它顶层内容块处于同一层级，替换时整体处理。
  const promoted = new Set<Element>()
  for (const oe of matched) {
    const childrenEl = oe.parentElement
    if (!childrenEl || childrenEl.localName !== 'OEChildren') continue
    const container = childrenEl.parentElement
    if (!container || container.localName !== 'OE' || metaValue(container, 'omk-type') !== 'list') continue
    const siblings = childrenByLocalName(childrenEl, 'OE')
    if (siblings.length > 0 && siblings.every((sibling) => matched.has(sibling))) promoted.add(container)
  }
  for (const container of promoted) {
    if (matched.has(container)) continue
    matched.add(container)
    matchedOrder.push(container)
  }

  // 选中内容可能同时包含父 OE 与嵌套子 OE，只保留最外层根节点
  const roots = matchedOrder.filter((oe) => {
    let parent = oe.parentElement
    while (parent) {
      if (parent.localName === 'OE' && matched.has(parent)) return false
      parent = parent.parentElement
    }
    return true
  })

  const order = new Map<Element, number>()
  Array.from(pageDoc.getElementsByTagNameNS(ONE_NS, 'OE')).forEach((oe, index) => order.set(oe, index))
  roots.sort((a, b) => (order.get(a) ?? 0) - (order.get(b) ?? 0))

  const parent = roots[0]?.parentElement
  if (!parent || parent.localName !== 'OEChildren' || roots.some((root) => root.parentElement !== parent)) {
    throw new Error('请选择同一层级的连续段落或内容块后再转换')
  }
  const siblingOes = childrenByLocalName(parent, 'OE')
  const indexes = roots.map((root) => siblingOes.indexOf(root))
  if (indexes.some((index) => index < 0)) throw new Error('无法定位选区在页面中的位置')
  for (let i = 1; i < indexes.length; i++) {
    if (indexes[i] !== indexes[i - 1] + 1) {
      throw new Error('请选择连续的内容块后再转换')
    }
  }

  return { roots, parent, selectionTextById }
}

interface SelectionInsertionBounds {
  siblings: Element[]
  previousIndex: number
  nextIndex: number
}

/** 替换选区后，新内容相对同级 OE 列表的插入边界（同时适用于顶层与宿主 OEChildren 内选区）。 */
function selectionInsertionBounds(match: SelectionMatch): SelectionInsertionBounds | null {
  const parent = match.parent
  const host = parent.parentElement
  if (host && host.localName === 'OE') {
    const insertParent = host.parentElement
    if (!insertParent) return null
    const siblings = childrenByLocalName(insertParent, 'OE')
    const index = siblings.indexOf(host)
    if (index < 0) return null
    return { siblings, previousIndex: index, nextIndex: index + 1 }
  }
  const siblings = childrenByLocalName(parent, 'OE')
  const firstIndex = match.roots[0] ? siblings.indexOf(match.roots[0]) : -1
  const lastRoot = match.roots[match.roots.length - 1]
  const lastIndex = lastRoot ? siblings.indexOf(lastRoot) : -1
  if (firstIndex < 0 || lastIndex < 0) return null
  return { siblings, previousIndex: firstIndex - 1, nextIndex: lastIndex + 1 }
}

/** 选区替换写回后，紧邻替换内容的左右同级 OE（用于判断是否需要保留 Markdown 块间空行）。 */
function selectionNeighborOes(match: SelectionMatch): { previous: Element | null; next: Element | null } {
  const bounds = selectionInsertionBounds(match)
  if (!bounds) return { previous: null, next: null }
  return {
    previous: bounds.siblings[bounds.previousIndex] ?? null,
    next: bounds.siblings[bounds.nextIndex] ?? null,
  }
}

/**
 * 与 restoreSelection 补边界空行对称：把新渲染内容与相邻已渲染块之间那个临时空行 OE 回收。
 * 只回收紧邻选区的单个空白源码行，且它另一侧必须是已渲染块，避免误删源码区里用户原有的空行。
 */
function stripBoundaryBlankOes(match: SelectionMatch): void {
  const bounds = selectionInsertionBounds(match)
  if (!bounds) return
  const { siblings, previousIndex, nextIndex } = bounds
  const previousBlank = siblings[previousIndex]
  if (
    previousBlank &&
    isBlankSourceOe(previousBlank) &&
    siblings[previousIndex - 1] &&
    isRenderedElement(siblings[previousIndex - 1]!)
  ) {
    previousBlank.parentElement?.removeChild(previousBlank)
  }
  const nextBlank = siblings[nextIndex]
  if (
    nextBlank &&
    isBlankSourceOe(nextBlank) &&
    siblings[nextIndex + 1] &&
    isRenderedElement(siblings[nextIndex + 1]!)
  ) {
    nextBlank.parentElement?.removeChild(nextBlank)
  }
}

function insertBefore(parent: Element, anchor: Element | null, nodes: Element[]): void {
  for (const node of nodes) parent.insertBefore(node, anchor)
}

function replaceRootsWithNodes(match: SelectionMatch, replacement: Element[]): void {
  const parent = match.parent
  const host = parent.parentElement
  if (host && host.localName === 'OE') {
    // 选区位于宿主 OE 的 OEChildren 内（例如挂在前一段落下的列表项）：替换内容放到宿主块之后的同级位置，
    // 否则还原出的源码 OE 会留在 OEChildren 内，被解析当作嵌套内容而丢失。
    const insertParent = host.parentElement
    if (!insertParent) throw new Error('选区定位失败')
    for (const root of match.roots) parent.removeChild(root)
    if (childrenByLocalName(parent, 'OE').length === 0) host.removeChild(parent)
    const anchor = host.nextSibling
    for (const node of replacement) insertParent.insertBefore(node, anchor)
    return
  }
  const anchor = match.roots[0] ?? null
  if (!anchor) throw new Error('选区定位失败')
  insertBefore(parent, anchor, replacement)
  for (const root of match.roots) parent.removeChild(root)
}

function trimTrailingNewline(source: string): string {
  return source.replace(/\n$/, '')
}

async function renderSelection(
  pageDoc: Document,
  selectionDoc: Document,
  selectionXml: string,
  parse: ParseXml,
): Promise<{ xml: string; changed: boolean; message: string }> {
  const match = findSelectionRoots(pageDoc, selectionDoc)
  const source = selectionSourceText(selectionXml, parse)
  if (!source.trim()) throw new Error('选区内没有可转换的 Markdown 源码')

  const styles = ensureQuickStyleDefs(pageDoc)
  const nodes = await renderNodes(source)
  const fragment = buildOutlineChildrenXml(nodes)
  const replacementNodes = parseFragment(pageDoc, fragment, parse)
  remapQuickStyleIndexes(replacementNodes, styles)
  const sourceStyleIndex = resolveQuickStyleIndex(styles, QS.p)

  // 如果 OneNote 返回的是段落内局部文字选区，按首尾 OE 拆开保留未选中的文字
  const partials = match.roots.map((root) => {
    const id = root.getAttribute('objectID') ?? ''
    const fullText = oeDirectText(root)
    const selectedText = match.selectionTextById.get(id)
    if (!selectedText || selectedText === fullText || !fullText || isRenderedElement(root)) {
      return { root, fullText, selectedText, partial: false, before: '', after: '' }
    }
    const index = fullText.indexOf(selectedText)
    if (index < 0) return { root, fullText, selectedText, partial: false, before: '', after: '' }
    return {
      root,
      fullText,
      selectedText,
      partial: true,
      before: fullText.slice(0, index),
      after: fullText.slice(index + selectedText.length),
    }
  })
  const partialIndexes = partials.map((entry, index) => (entry.partial ? index : -1)).filter((index) => index >= 0)
  if (partialIndexes.length > 0) {
    if (partialIndexes.some((index) => index !== 0 && index !== partials.length - 1)) {
      throw new Error('请完整选中中间的段落/内容块，或只对首尾段落做局部选区')
    }
    const parts: Element[] = []
    const first = partials[0]
    if (first?.partial && first.before) parts.push(...createSourceNodes(pageDoc, trimTrailingNewline(first.before), sourceStyleIndex))
    parts.push(...replacementNodes)
    const last = partials[partials.length - 1]
    if (last?.partial && last.after) parts.push(...createSourceNodes(pageDoc, trimTrailingNewline(last.after), sourceStyleIndex))
    stripBoundaryBlankOes(match)
    replaceRootsWithNodes(match, parts)
  } else {
    stripBoundaryBlankOes(match)
    replaceRootsWithNodes(match, replacementNodes)
  }

  updatePageAttributesCheck(pageDoc)
  return { xml: serializeWithDeclaration(pageDoc), changed: true, message: '选区已转换为 OneNote 渲染内容' }
}

function restoreSelection(
  pageDoc: Document,
  selectionDoc: Document,
  selectionXml: string,
  parse: ParseXml,
): { xml: string; changed: boolean; message: string } {
  if (!selectionHasSourceMetadata(selectionXml, parse)) {
    throw new Error('选区中没有 Markdown 渲染内容，无法还原源码')
  }
  let markdown: string
  try {
    markdown = extractPageSource(selectionXml, parse)
    if (!markdown.trim()) throw new Error('选区中没有可还原的节点')
  } catch {
    throw new Error('选区中的内容无法还原为 Markdown 源码，请完整选中已转换的内容块')
  }
  const match = findSelectionRoots(pageDoc, selectionDoc)
  // 选区位于宿主 OE 的 OEChildren 内（例如挂在前一段落/标题下的列表项）时，
  // 源码会整体移到宿主块之后；只选中其中一部分会导致剩余项顺序错位，因此要求完整选中。
  const host = match.parent.parentElement
  if (host && host.localName === 'OE' && childrenByLocalName(match.parent, 'OE').length > match.roots.length) {
    throw new Error('还原选区请完整选中整个列表或内容块后再操作')
  }
  for (const root of match.roots) {
    const id = root.getAttribute('objectID') ?? ''
    const selectedText = match.selectionTextById.get(id)
    const fullText = oeDirectText(root)
    if (selectedText && selectedText !== fullText && fullText) {
      throw new Error('还原选区请完整选中一个或多个已转换的内容块')
    }
  }
  const sourceStyleIndex = resolveQuickStyleIndex(ensureQuickStyleDefs(pageDoc), QS.p)
  const sourceNodes = createSourceNodes(pageDoc, markdown, sourceStyleIndex)
  // 已渲染的 OneNote 块之间没有空行 OE，选区还原后需要按 Markdown 块边界补回空行，
  // 否则源码会直接贴在相邻的已渲染段落/标题等块下面。
  const lines = sourceLines(markdown)
  const { previous, next } = selectionNeighborOes(match)
  const replacement: Element[] = []
  if (previous && isRenderedElement(previous) && lines[0]?.trim()) {
    replacement.push(createSourceOe(pageDoc, '', sourceStyleIndex))
  }
  replacement.push(...sourceNodes)
  if (next && isRenderedElement(next) && lines[lines.length - 1]?.trim()) {
    replacement.push(createSourceOe(pageDoc, '', sourceStyleIndex))
  }
  replaceRootsWithNodes(match, replacement)
  updatePageAttributesCheck(pageDoc)
  return { xml: serializeWithDeclaration(pageDoc), changed: true, message: '选区已还原为 Markdown 源码' }
}

export async function runInPlaceConversion(
  request: InPlaceRequest,
  parse: ParseXml = browserParse,
): Promise<InPlaceResult> {
  const { action, pageXml } = request
  const pageDoc = parsePageDoc(pageXml, parse, '当前页面 XML ')

  if (action === 'renderAll') {
    const source = extractPageSource(pageXml, parse)
    const nodes = await renderNodes(source)
    const root = pageDoc.documentElement
    const pageId = root.getAttribute('ID') ?? ''
    if (!pageId) throw new Error('当前页面缺少 ID')
    const name = root.getAttribute('name') ?? ''
    const lang = root.getAttribute('lang') ?? 'zh-CN'
    const objectIds = /\bobjectID="/.test(pageXml) ? createSyncPlan(pageXml, nodes, parse) : undefined
    const cwd = metaValue(pageDoc.documentElement, 'omk-cwd') ?? undefined
    const xml = buildPageXml(nodes, { pageId, name, lang, objectIds, cwd })
    return { xml, changed: true, message: '当前页已全部转换为 OneNote 渲染内容' }
  }

  if (action === 'importMarkdown') {
    const source = (request.markdown ?? '').replace(/\r\n/g, '\n').replace(/\r/g, '\n')
    if (!source.trim()) throw new Error('导入的 Markdown 文件没有内容')
    const nodes = await renderNodes(source)
    const root = pageDoc.documentElement
    const name = (request.pageName ?? '').trim() || root.getAttribute('name') || 'Markdown'
    const lang = root.getAttribute('lang') ?? 'zh-CN'
    const xml = buildPageXml(nodes, { pageId: '', name, lang, cwd: request.baseDir })
    return { xml, changed: true, message: '已生成新页面的 Markdown 渲染内容' }
  }

  if (action === 'exportMarkdown') {
    let source = ''
    try {
      source = extractPageSource(pageXml, parse)
    } catch {
      source = ''
    }
    if (!source.trim()) throw new Error('当前页面没有可导出的 Markdown 内容')
    return { xml: pageXml, changed: false, message: '已提取当前页的 Markdown 源码', markdown: source }
  }

  if (action === 'restoreAll') {
    if (!docHasOmkSource(pageDoc)) {
      throw new Error('当前页面已经是源码状态，或没有可还原的 Markdown 渲染内容')
    }
    const source = extractPageSource(pageXml, parse)
    if (!source.trim()) throw new Error('当前页面没有可还原的源码')
    replaceSourceBody(pageDoc, source)
    updatePageAttributesCheck(pageDoc)
    return { xml: serializeWithDeclaration(pageDoc), changed: true, message: '当前页已全部还原为 Markdown 源码' }
  }

  if (!request.selectionXml || !request.selectionXml.trim()) {
    throw new Error('请先在 OneNote 中选中要转换的内容')
  }
  const selectionXml = normalizeSelectionXml(request.selectionXml, parse)
  const selectionDoc = parsePageDoc(selectionXml, parse, '当前选区 XML ')
  if (action === 'renderSelection') {
    return renderSelection(pageDoc, selectionDoc, selectionXml, parse)
  }
  if (action === 'restoreSelection') {
    return restoreSelection(pageDoc, selectionDoc, selectionXml, parse)
  }
  throw new Error(`不支持的转换操作：${String(action)}`)
}
