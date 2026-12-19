import type { BlockquoteContent, Inline, ListItem, MdNode, MermaidImage, TocEntry } from './types'
import { ONE_NAMESPACE } from './types'
import { sourcesFromNodes, structureAnchor, type StructureRole } from './objectSync'
import {
  BASE_THEME,
  bodyStyle,
  DEFAULT_THEME,
  findQuickStyle,
  headingStyle,
  resolveTheme,
  type MarkdownAddInTheme,
} from './theme'

export { BASE_THEME, DEFAULT_THEME, resolveTheme }
export type { MarkdownAddInTheme }

/** `one:QuickStyleDef/@index`，与主题 quickStyles 的顺序一一对应。 */
export const QS = {
  title: 0,
  p: 1,
  h1: 2,
  h2: 3,
  ul: 4,
  ol: 5,
  task: 6,
  quote: 7,
  code: 8,
  thead: 9,
  oddRow: 10,
  evenRow: 11,
  math: 12,
  h3: 13,
  h4: 14,
  h5: 15,
  h6: 16,
} as const

export interface BuildOptions {
  theme?: MarkdownAddInTheme
  /**
   * 为每个对象附带 `objectID` 的来源。默认不带（新页面）。
   * - 新页面自带 ID 会被 `UpdatePageContent` 拒绝（0x8004200E）；省略时 OneNote 自行补全 ID、作者与时间戳。
   * - 已有页面不带 ID 写入是追加而不是替换；原地更新应传入 `createSyncPlan()` 生成的计划：
   *   按 `omk-source` 精确匹配/邻接改写复用 ID，新插入对象不带 ID，已删除对象的 ID 不再出现。
   */
  objectIds?: ObjectIdSource
}

/** 页面级样式表：由主题生成 MarkdownAddIn 的 `one:Meta` CSS 规则。 */
function pageStyleMeta(theme: MarkdownAddInTheme): Array<[string, string]> {
  if (!theme.page.emitStyleMeta) return []
  const pQuick = findQuickStyle(theme, 'p')
  const olQuick = findQuickStyle(theme, 'ol > p')
  const ulQuick = findQuickStyle(theme, 'ul > p')
  const pageFontSize = pQuick ? pQuick.fontSize.replace(/\.0$/, '') : ''
  const olFontSize = olQuick ? olQuick.fontSize.replace(/\.0$/, '') : ''
  const ulFontSize = ulQuick ? ulQuick.fontSize.replace(/\.0$/, '') : ''
  const lowerColor = (value: string) => value.toLowerCase()
  const codeBackground = lowerColor(theme.color.codeBackground)
  const quoteBackground = lowerColor(theme.color.quoteBackground)
  const inlineCodeParts: string[] = []
  if (theme.font.codeFamily) inlineCodeParts.push(`font-family:'${theme.font.codeFamily}'`)
  if (theme.color.inlineCodeText) inlineCodeParts.push(`color:${lowerColor(theme.color.inlineCodeText)}`)
  if (theme.font.inlineCodeSize) inlineCodeParts.push(`font-size:${theme.font.inlineCodeSize}`)
  if (theme.color.inlineCodeBackground) inlineCodeParts.push(`background:${lowerColor(theme.color.inlineCodeBackground)}`)
  return [
    ['[omk-style-inline].omk .math-inline', `color:${theme.color.text};font-size:${pageFontSize}pt;background:none`],
    [
      '[omk-style-table].omk pre',
      `block-background:${codeBackground};spaceBetween:${theme.layout.code.pageMeta.spaceBetween};spaceAfter:${theme.layout.code.pageMeta.spaceAfter};spaceBefore:${theme.layout.code.pageMeta.spaceBefore}`,
    ],
    [
      '[omk-style-table].omk blockquote > blockquote',
      `block-background:${quoteBackground};spaceBetween:${theme.layout.quote.pageMeta.spaceBetween};spaceAfter:${theme.layout.quote.pageMeta.spaceAfter};spaceBefore:${theme.layout.quote.pageMeta.nestedSpaceBefore}`,
    ],
    [
      '[omk-style-table].omk blockquote',
      `block-background:${quoteBackground};spaceBetween:${theme.layout.quote.pageMeta.spaceBetween};spaceAfter:${theme.layout.quote.pageMeta.spaceAfter};spaceBefore:${theme.layout.quote.pageMeta.spaceBefore}`,
    ],
    ['[omk-style-table].omk .toc', `block-background:${theme.layout.toc.pageMetaBackground}`],
    [
      '[omk-style-inline].omk ol',
      `fontSize:${olFontSize};fontColor:${olQuick?.fontColor ?? theme.color.text};font:${olQuick?.font ?? ''}`,
    ],
    ['[omk-style-inline].omk ul', `fontSize:${ulFontSize};fontColor:${ulQuick?.fontColor ?? theme.color.text}`],
    ['[omk-style-inline].omk a', theme.page.linkStyle],
    ['[omk-style-inline].omk code[before][after]', inlineCodeParts.join(';')],
    ['[omk-style-inline].omk em', theme.inline.em],
    ['[omk-style-inline].omk strong', theme.inline.strong],
  ]
}

/** 按规范索引（QS.*）排列的快速样式名；写入已存在页面时需按名称解析页面实际索引。 */
export const QUICK_STYLE_NAMES: readonly string[] = DEFAULT_THEME.quickStyles.map((style) => style.name)

/** 规范索引对应快速样式的属性（不含 index），用于给已存在页面补回缺失的样式定义。 */
export function quickStyleDefAttributes(
  canonicalIndex: number,
  theme: MarkdownAddInTheme = DEFAULT_THEME,
): Record<string, string> | null {
  const entry = theme.quickStyles[canonicalIndex]
  if (!entry) return null
  const attributes: Record<string, string> = {
    name: entry.name,
    fontColor: entry.fontColor,
    highlightColor: entry.highlightColor,
    font: entry.font,
    fontSize: entry.fontSize,
    spaceBefore: entry.spaceBefore,
    spaceAfter: entry.spaceAfter,
  }
  if (entry.bold) attributes.bold = 'true'
  if (entry.italic) attributes.italic = 'true'
  return attributes
}

export function escapeXmlAttribute(value: string): string {
  // 换行/制表符必须用字符引用，否则 XML 解析器会把它们规范化成普通空格（多行 Mermaid 源码会丢失）
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/\r/g, '&#xD;')
    .replace(/\n/g, '&#xA;')
    .replace(/\t/g, '&#x9;')
}

/** 值非空时输出 ` name="value"`，供底层主题省略未定制属性。 */
function xmlAttr(name: string, value: string): string {
  return value ? ` ${name}="${escapeXmlAttribute(value)}"` : ''
}

/**
 * 按容器嵌套缩小宽度（pt）：
 * - 引用块每深一层减去 quoteNestedStep（单元格内边距）；
 * - OEChildren 缩进每深一层减去页面缩进 `indents.indent`（列表项及其子块）。
 */
function shrinkWidthForNesting(
  theme: MarkdownAddInTheme,
  baseWidth: string,
  quoteDepth: number,
  indentDepth = 0,
): string {
  if (quoteDepth <= 0 && indentDepth <= 0) return baseWidth
  const base = Number.parseFloat(baseWidth)
  if (!Number.isFinite(base)) return baseWidth
  let value = base
  const quoteStep = Number.parseFloat(theme.layout.columns.quoteNestedStep)
  if (quoteDepth > 0 && Number.isFinite(quoteStep) && quoteStep > 0) value -= quoteStep * quoteDepth
  const indentStep = Number.parseFloat(theme.page.indents.indent)
  if (indentDepth > 0 && Number.isFinite(indentStep) && indentStep > 0) value -= indentStep * indentDepth
  return formatNumber(Math.max(1, value))
}

/** 当前嵌套位置可用的单格表格列宽（代码块 / 引用块等）。 */
function availableTableWidth(theme: MarkdownAddInTheme, quoteDepth: number, indentDepth = 0): string {
  return shrinkWidthForNesting(theme, theme.layout.columns.singleCell, quoteDepth, indentDepth)
}

function formatNumber(value: number): string {
  return Number.isInteger(value) ? `${value}.0` : String(Math.round(value * 100) / 100)
}

/** `<one:T>` 的内容放在 CDATA 里；内容中的 `]]>` 需要拆成两段。 */
export function cdata(content: string): string {
  return `<![CDATA[${content.replace(/]]>/g, ']]]]><![CDATA[>')}]]>`
}

function escapeHtmlText(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

interface ObjectIds {
  next(source?: string, anchor?: { role: StructureRole; source: string }): string | null
}

/**
 * `objectID` 的来源。
 * - `ObjectIdPlan`：`omk-source → objectID` 的精确/邻接匹配结果 + 结构锚点匹配 + 无源码对象的 ID 池；
 * - `string[]`：旧接口，按文档顺序依次取用（兼容早期调用）。
 * 自造的 ID 会被 OneNote 拒绝，因此不提供生成随机 ID 的选项。
 */
export interface ObjectIdPlan {
  /** 只能按文档顺序匹配的对象（Title 的 OE、Outline 等） */
  structural: string[]
  /** 每个 omk-source 对应的 objectID 队列（同源码重复出现时按序取用） */
  bySource: Map<string, string[]>
  /** 无源码结构对象（代码/引用外层、Table、Row、Cell、Image）的 objectID 队列 */
  byAnchor: Map<string, string[]>
}

export type ObjectIdSource = ObjectIdPlan | string[]

function createObjectIds(source: ObjectIdSource | undefined): ObjectIds {
  const planMode = source !== undefined && !Array.isArray(source)
  const plan = Array.isArray(source)
    ? { structural: source, bySource: new Map<string, string[]>(), byAnchor: new Map<string, string[]>() }
    : source
  const structural = [...(plan?.structural ?? [])]
  const bySource = new Map(plan?.bySource ?? [])
  const byAnchor = new Map(plan?.byAnchor ?? [])
  const anchorCounts = new Map<string, number>()
  let index = 0
  return {
    next(omkSource?: string, anchor?: { role: StructureRole; source: string }) {
      if (omkSource !== undefined) {
        const queue = bySource.get(omkSource)
        if (queue?.length) return queue.shift() ?? null
        // 计划模式下未匹配到源码的对象是新插入的，绝不能拿结构对象的 ID 顶替
        if (planMode) return null
      }
      if (anchor) {
        const base = `${anchor.role}\u0000${anchor.source}`
        const occurrence = anchorCounts.get(base) ?? 0
        anchorCounts.set(base, occurrence + 1)
        const queue = byAnchor.get(structureAnchor(anchor.role, anchor.source, occurrence))
        if (queue?.length) return queue.shift() ?? null
        // 计划模式下未命中的结构对象是新块，交给 OneNote 分配 ID
        if (planMode) return null
      }
      return structural[index++] ?? null
    },
  }
}

/** 按文档顺序收集页面 XML 中出现的全部 `objectID`。 */
export function collectObjectIds(xml: string): string[] {
  return [...xml.matchAll(/\bobjectID="([^"]*)"/g)].map((match) => match[1] as string)
}

function meta(name: string, content: string): string {
  return `<one:Meta name="${escapeXmlAttribute(name)}" content="${escapeXmlAttribute(content)}"/>`
}

function textRun(html: string): string {
  if (!html) return ''
  // OneNote 会忽略 one:T 中的 <br> / <br/> 标签，只把字面换行转换为换行；
  // 因此写入前把换行标签统一转换为字面换行（预览 HTML 仍保留 <br/>）。
  const oneNoteHtml = html.replace(/<br\s*\/?>/gi, '\n')
  return `<one:T>${cdata(oneNoteHtml)}</one:T>`
}

function objectAttrs(ids: ObjectIds, omkSource?: string, anchor?: { role: StructureRole; source: string }): string {
  const id = ids.next(omkSource, anchor)
  return id ? ` objectID="${id}"` : ''
}

function oeChildrenXml(children?: () => string): string {
  if (!children) return ''
  const content = children()
  return content ? `<one:OEChildren>${content}</one:OEChildren>` : ''
}

function simpleObject(
  ids: ObjectIds,
  theme: MarkdownAddInTheme,
  quickStyle: number,
  attributes: string,
  inner: string,
  omkSource?: string,
  children?: () => string,
  alignment = 'left',
): string {
  // 先分配宿主 OE 的 objectID，再延迟生成子节点，保持与文档顺序一致
  const own = objectAttrs(ids, omkSource)
  const spacing =
    xmlAttr('spaceBefore', theme.layout.oe.spaceBefore) +
    xmlAttr('spaceAfter', theme.layout.oe.spaceAfter) +
    xmlAttr('spaceBetween', theme.layout.oe.spaceBetween)
  return `<one:OE${own} alignment="${alignment}"${spacing} quickStyleIndex="${quickStyle}"${attributes}>${inner}${oeChildrenXml(children)}</one:OE>`
}

function textContent(source: string, html: string): string {
  return meta('omk-source', source) + textRun(html)
}

// 渲染尚未完成时的占位图（1x1 透明 PNG），保证 XML 始终是合法的图片对象
const TRANSPARENT_PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFAAH/q842iQAAAABJRU5ErkJggg=='

/** `[toc]` 条目初始占位链接前缀；桌面宿主写回后由 COM 替换为真实的 OneNote 页内链接。 */
export const TOC_LINK_PLACEHOLDER_PREFIX = 'https://markdownaddin.invalid/toc/'

/** OneMark 使用的 1×1 分隔线 PNG，通过 Size 拉伸为 534×0.8 的细线。 */
const HR_LINE_PNG =
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAAAXNSR0IArs4c6QAAAAlwSFlzAAAOxAAADsQBlSsOGwAAABl0RVh0U29mdHdhcmUATWljcm9zb2Z0IE9mZmljZX/tNXEAAAAMSURBVBhXY3j37h0ABZgCy4Oh2ogAAAAASUVORK5CYII='

/** `one:Image`：Mermaid 的位图数据放在 `one:Data` 中，源码与类型由外层 OE 的 Meta 保存。 */
function imageXml(image: MermaidImage | null, ids: ObjectIds, source: string): string {
  const attrs = objectAttrs(ids, undefined, { role: 'Image', source })
  const format = image?.format ?? 'png'
  const data = image?.data || TRANSPARENT_PNG
  const width = image?.width || 1
  const height = image?.height || 1
  return (
    `<one:Image${attrs} format="${format}">` +
    `<one:Size width="${width}" height="${height}" isSetByUser="true"/>` +
    `<one:Data>${data}</one:Data>` +
    '</one:Image>'
  )
}

/**
 * 代码块与引用块共用的单格表格容器。
 * 默认隐藏边框；嵌套引用按 OneMark 导出的结构显示边框（`bordersVisible="true"`）。
 * `children` 延迟求值，保证 Table、Row、Cell 的 objectID 先于内部各行分配（与文档顺序一致）。
 */
function singleCellTable(
  ids: ObjectIds,
  theme: MarkdownAddInTheme,
  shadingColor: string,
  layoutAfter: string,
  source: string,
  children: () => string,
  bordersVisible = false,
  columnWidth = theme.layout.columns.singleCell,
): string {
  const table = objectAttrs(ids, undefined, { role: 'Table', source })
  const row = objectAttrs(ids, undefined, { role: 'Row', source })
  const cell = objectAttrs(ids, undefined, { role: 'Cell', source })
  const meetingContentType = layoutAfter ? ` meetingContentType="${escapeXmlAttribute(layoutAfter.replace(/\.0$/, ''))}"` : ''
  const shading = shadingColor ? ` shadingColor="${escapeXmlAttribute(shadingColor)}"` : ''
  const listSpacing = xmlAttr('listSpacing', theme.layout.list.nested.listSpacing)
  return (
    `<one:Table${table} bordersVisible="${bordersVisible ? 'true' : 'false'}" hasHeaderRow="false">` +
    `<one:Columns><one:Column index="0"${xmlAttr('width', columnWidth)} isLocked="true"/></one:Columns>` +
    `<one:Row${row}${meetingContentType}><one:Cell${cell}${shading}>` +
    `<one:OEChildren><one:ChildOELayout${xmlAttr('spaceAfter', layoutAfter)}${listSpacing}/>${children()}</one:OEChildren>` +
    `</one:Cell></one:Row></one:Table>`
  )
}

function headingXml(
  opts: BuildOptions,
  ids: ObjectIds,
  node: Extract<MdNode, { kind: 'heading' }>,
  extraChildren?: () => string,
  quoteDepth = 0,
  indentDepth = 0,
): string {
  const theme = opts.theme ?? DEFAULT_THEME
  const level = Math.min(6, Math.max(1, node.level))
  const nativeHeading = theme.headingMode === 'native'
  // native 模式使用 OneNote 内置 Heading 1–6 的 QuickStyleDef；quick-style 模式沿用项目原外观（h1/h2 + 内联样式）
  const quickStyle = nativeHeading
    ? level === 1
      ? QS.h1
      : level === 2
        ? QS.h2
        : level === 3
          ? QS.h3
          : level === 4
            ? QS.h4
            : level === 5
              ? QS.h5
              : QS.h6
    : level === 1
      ? QS.h1
      : level === 2
        ? QS.h2
        : QS.p
  const inlineStyle = nativeHeading ? '' : headingStyle(theme, level)
  const attributes = inlineStyle ? ` style="${escapeXmlAttribute(inlineStyle)}"` : ''
  const spacing = theme.layout.heading[level] ?? theme.layout.heading[6]
  const spacingAttrs = spacing
    ? xmlAttr('spaceBefore', spacing.before) + xmlAttr('spaceAfter', spacing.before) + xmlAttr('spaceBetween', spacing.between)
    : ''
  const html = nativeHeading ? node.html : `<span style='${theme.inline.heading}'>${node.html}</span>`
  const own = objectAttrs(ids, node.source)
  const childContent =
    (node.children.length ? nodesXml(node.children, opts, ids, quoteDepth, indentDepth + 1) : '') +
    (extraChildren?.() ?? '')
  const children = childContent ? `<one:OEChildren>${childContent}</one:OEChildren>` : ''
  return (
    `<one:OE${own} alignment="left"${spacingAttrs} quickStyleIndex="${quickStyle}"${attributes}>` +
    meta('omk-source', node.source) +
    meta('omk-type', `heading-h${level}`) +
    textRun(html) +
    children +
    '</one:OE>'
  )
}

function listItemXml(
  opts: BuildOptions,
  ids: ObjectIds,
  item: ListItem,
  ordered: boolean,
  quoteDepth = 0,
  itemDepth = 1,
  htmlSource?: string,
  htmlList = false,
): string {
  const theme = opts.theme ?? DEFAULT_THEME
  const bodyStyleValue = bodyStyle(theme)
  const headingLevel = item.headingLevel ? Math.min(6, Math.max(1, item.headingLevel)) : undefined
  const nativeHeading = theme.headingMode === 'native'
  const headingQuickStyle = headingLevel
    ? nativeHeading
      ? headingLevel === 1
        ? QS.h1
        : headingLevel === 2
          ? QS.h2
          : headingLevel === 3
            ? QS.h3
            : headingLevel === 4
              ? QS.h4
              : headingLevel === 5
                ? QS.h5
                : QS.h6
      : headingLevel === 1
        ? QS.h1
        : headingLevel === 2
          ? QS.h2
          : QS.p
    : undefined
  const headingStyleValue = headingLevel && !nativeHeading ? headingStyle(theme, headingLevel) : ''
  const styleValue = headingLevel ? headingStyleValue : bodyStyleValue
  const style = styleValue ? ` style="${escapeXmlAttribute(styleValue)}"` : ''
  const itemHtml = headingLevel
    ? nativeHeading
      ? item.html
      : `<span style='${theme.inline.heading}'>${item.html}</span>`
    : item.html
  const isTask = item.task !== undefined
  const markerSize = theme.font.listMarkerSize
  const markerFont = theme.font.listMarkerFont
  const orderedLayout = theme.layout.list.ordered
  // sample 中的元素顺序：任务项为 Tag, Meta, T；普通列表项为 Meta, List, T
  // 任务项保留 one:Tag；若任务位于有序列表则额外写 one:List/Number，便于还原标记类型
  const tag = isTask
    ? `<one:Tag index="0" completed="${item.task?.done ?? false}" disabled="false" creationDate="${new Date().toISOString()}"/>`
    : ''
  const list = ordered
    ? `<one:List><one:Number numberSequence="${escapeXmlAttribute(orderedLayout.numberSequence)}" numberFormat="${escapeXmlAttribute(orderedLayout.numberFormat)}" fontSize="${escapeXmlAttribute(markerSize)}" font="${escapeXmlAttribute(markerFont)}" text="${escapeXmlAttribute(orderedLayout.text)}"/></one:List>`
    : isTask
      ? ''
      : `<one:List><one:Bullet bullet="${escapeXmlAttribute(theme.layout.list.bullet)}" fontSize="${escapeXmlAttribute(markerSize)}"/></one:List>`
  const metaXml = meta('omk-source', item.source)
  const markerMeta = ordered && item.marker ? meta('omk-list-marker', item.marker) : ''
  const own = objectAttrs(ids, item.source)
  const nestedLayout =
    xmlAttr('listSpacing', theme.layout.list.nested.listSpacing) +
    xmlAttr('listAlignment', theme.layout.list.nested.listAlignment)
  const childContent = (item.blocks ?? [])
    .map((block) =>
      block.kind === 'subitem'
        ? listItemXml(opts, ids, block.item, block.item.ordered ?? ordered, quoteDepth, itemDepth + 1)
        : nodeXml(block.node as NonListMdNode, opts, ids, undefined, quoteDepth, itemDepth + 1),
    )
    .join('')
  const children = childContent ? `<one:OEChildren><one:ChildOELayout${nestedLayout}/>${childContent}</one:OEChildren>` : ''
  const spacing =
    xmlAttr('spaceBefore', theme.layout.oe.spaceBefore) +
    xmlAttr('spaceAfter', theme.layout.oe.spaceAfter) +
    xmlAttr('spaceBetween', theme.layout.oe.spaceBetween)
  // 顺序必须是 Meta 先于 List/T：OneNote 2013 schema 不接受 List 之后的 Meta。
  const breakMeta = item.breakBefore ? meta('omk-list-break', '1') : ''
  const htmlMeta = htmlList
    ? htmlSource
      ? meta('omk-html-source', htmlSource)
      : meta('omk-html-list', '1')
    : ''
  const inner = isTask
    ? tag + metaXml + markerMeta + breakMeta + htmlMeta + list + textRun(itemHtml)
    : metaXml + markerMeta + breakMeta + htmlMeta + list + textRun(itemHtml)
  const quickStyle = headingQuickStyle ?? (isTask ? QS.task : ordered ? QS.ol : QS.ul)
  return `<one:OE${own} alignment="left"${spacing} quickStyleIndex="${quickStyle}"${style}>${inner + children}</one:OE>`
}

/** 结构块锚点：块内第一个 omk-source；引用块没有段落时取子块的第一个源码。 */
function anchorSource(node: MdNode): string {
  const [first] = sourcesFromNodes([node])
  if (first !== undefined) return first
  if (node.kind === 'blockquote') return sourcesFromNodes(node.children)[0] ?? ''
  return ''
}

type NonListMdNode = Exclude<MdNode, { kind: 'list' }>
type ListNode = Extract<MdNode, { kind: 'list' }>
type SequenceItem =
  | { kind: 'node'; node: MdNode; quoteBreak?: boolean }
  | { kind: 'quoteParagraph'; paragraph: Inline; quoteBreak?: boolean }

function isListSequenceItem(item: SequenceItem): item is { kind: 'node'; node: ListNode } {
  return item.kind === 'node' && item.node.kind === 'list'
}

function quoteParagraphXml(
  ids: ObjectIds,
  theme: MarkdownAddInTheme,
  paragraph: Inline,
  children?: () => string,
  breakBefore = false,
): string {
  const inner = (breakBefore ? meta('omk-quote-break', '1') : '') + textContent(paragraph.source, paragraph.html)
  return simpleObject(ids, theme, QS.quote, '', inner, paragraph.source, children)
}

/** 在节点 OE 开头插入引用块空行标记 Meta。 */
function withQuoteBreak(xml: string, breakBefore?: boolean): string {
  if (!breakBefore || !xml) return xml
  return xml.replace(/^(<one:OE\b[^>]*>)/, `$1${meta('omk-quote-break', '1')}`)
}

function tocEntriesXml(
  entries: TocEntry[],
  ids: ObjectIds,
  counter: { value: number },
  theme: MarkdownAddInTheme,
): string {
  const nestedLayout =
    xmlAttr('listSpacing', theme.layout.list.nested.listSpacing) +
    xmlAttr('listAlignment', theme.layout.list.nested.listAlignment)
  const spacingAttrs =
    xmlAttr('spaceBefore', theme.layout.toc.entrySpacing.spaceBefore) +
    xmlAttr('spaceAfter', theme.layout.toc.entrySpacing.spaceAfter) +
    xmlAttr('spaceBetween', theme.layout.toc.entrySpacing.spaceBetween)
  const tocFont = theme.font.tocFamily
  return entries
    .map((entry) => {
      const index = counter.value++
      const placeholder = `${TOC_LINK_PLACEHOLDER_PREFIX}${index}`
      const source = `[${entry.text}](${placeholder})`
      const own = objectAttrs(ids, source)
      const linkHtml = tocFont
        ? `<a href="${placeholder}"><span style='font-family:${tocFont}' lang=x-none>${escapeHtmlText(entry.text)}</span></a>`
        : `<a href="${placeholder}">${escapeHtmlText(entry.text)}</a>`
      const children = entry.children.length
        ? `<one:OEChildren><one:ChildOELayout${nestedLayout}/>${tocEntriesXml(entry.children, ids, counter, theme)}</one:OEChildren>`
        : ''
      return (
        `<one:OE${own} alignment="left"${spacingAttrs} quickStyleIndex="${QS.ul}">` +
        meta('omk-source', source) +
        textRun(linkHtml) +
        children +
        '</one:OE>'
      )
    })
    .join('')
}

function tocXml(
  node: Extract<MdNode, { kind: 'toc' }>,
  ids: ObjectIds,
  theme: MarkdownAddInTheme,
  quoteDepth = 0,
  indentDepth = 0,
): string {
  const source = node.source || '[toc]'
  const own = objectAttrs(ids, source)
  const table = objectAttrs(ids, undefined, { role: 'Table', source })
  const row = objectAttrs(ids, undefined, { role: 'Row', source })
  const cell = objectAttrs(ids, undefined, { role: 'Cell', source })
  const entries = tocEntriesXml(node.entries, ids, { value: 0 }, theme)
  const rowType = xmlAttr('meetingContentType', theme.layout.toc.meetingContentType)
  const tocLayout =
    xmlAttr('spaceAfter', theme.layout.toc.tableLayoutAfter) +
    xmlAttr('listSpacing', theme.layout.list.nested.listSpacing)
  const width = shrinkWidthForNesting(theme, theme.layout.columns.toc, quoteDepth, indentDepth)
  return (
    `<one:OE${own} alignment="left">${meta('omk-source', source)}${meta('omk-type', 'toc')}` +
    `<one:Table${table} bordersVisible="false" hasHeaderRow="false">` +
    `<one:Columns><one:Column index="0"${xmlAttr('width', width)} isLocked="true"/></one:Columns>` +
    `<one:Row${row}${rowType}><one:Cell${cell}><one:OEChildren><one:ChildOELayout${tocLayout}/>${entries}</one:OEChildren></one:Cell></one:Row>` +
    `</one:Table></one:OE>`
  )
}

function nodeXml(
  node: NonListMdNode,
  opts: BuildOptions,
  ids: ObjectIds,
  extraChildren?: () => string,
  quoteDepth = 0,
  indentDepth = 0,
): string {
  const theme = opts.theme ?? DEFAULT_THEME
  switch (node.kind) {
    case 'paragraph': {
      const ownChildren = node.children?.length
        ? () => paragraphChildrenXml(node.children ?? [], opts, ids, quoteDepth, indentDepth + 1)
        : undefined
      const children =
        ownChildren && extraChildren ? () => `${ownChildren()}${extraChildren()}` : (ownChildren ?? extraChildren)
      return simpleObject(ids, theme, QS.p, '', textContent(node.source, node.html), node.source, children, node.align ?? 'left')
    }
    case 'heading':
      return headingXml(opts, ids, node, extraChildren, quoteDepth, indentDepth)
    case 'code': {
      const source = anchorSource(node)
      const own = objectAttrs(ids, undefined, { role: 'code', source })
      const lineSpacing = xmlAttr('spaceBetween', theme.layout.code.lineSpacing)
      const emptyLine = theme.color.codeTextColor ? `<span style="color:${theme.color.codeTextColor}"></span>` : ''
      const table = singleCellTable(
        ids,
        theme,
        theme.color.codeBackground,
        theme.layout.code.tableLayoutAfter,
        source,
        () =>
          node.lines
            .map(
              (line) =>
                `<one:OE${objectAttrs(ids, line.source)} alignment="left"${lineSpacing} quickStyleIndex="${QS.code}">${textContent(line.source, line.html || emptyLine)}</one:OE>`,
            )
            .join(''),
        false,
        availableTableWidth(theme, quoteDepth, indentDepth),
      )
      const blockSpacing =
        xmlAttr('spaceBefore', theme.layout.code.blockSpacing.spaceBefore) +
        xmlAttr('spaceAfter', theme.layout.code.blockSpacing.spaceAfter)
      return `<one:OE${own} alignment="left"${blockSpacing}>${meta('omk-type', `code-${node.lang}`)}${node.htmlSource ? meta('omk-html-source', node.htmlSource) : ''}${table}${oeChildrenXml(extraChildren)}</one:OE>`
    }
    case 'toc':
      return tocXml(node, ids, theme, quoteDepth, indentDepth)
    case 'frontmatter':
      return ''
    case 'hr': {
      const own = objectAttrs(ids, node.source)
      const image = objectAttrs(ids, undefined, { role: 'Image', source: node.source })
      const spacing =
        xmlAttr('spaceBefore', theme.layout.hr.spacing.spaceBefore) +
        xmlAttr('spaceAfter', theme.layout.hr.spacing.spaceAfter)
      const hrWidth = shrinkWidthForNesting(theme, theme.layout.hr.width, quoteDepth, indentDepth)
      return (
        `<one:OE${own} alignment="center"${spacing}>` +
        meta('omk-type', 'hr') +
        meta('omk-source', node.source) +
        `<one:Image${image}><one:Size width="${escapeXmlAttribute(hrWidth)}" height="${escapeXmlAttribute(theme.layout.hr.height)}" isSetByUser="true"/><one:Data>${HR_LINE_PNG}</one:Data></one:Image>` +
        '</one:OE>'
      )
    }
    case 'blockquote': {
      const source = anchorSource(node)
      const own = objectAttrs(ids, undefined, { role: 'blockquote', source })
      // 嵌套引用（引用块内的引用块）：外层 OE 段前 5.5，表格边框可见，与 OneMark 导出对齐
      const nested = quoteDepth > 0
      const quote = theme.layout.quote
      const quoteWidth = availableTableWidth(theme, quoteDepth, indentDepth)
      const table = singleCellTable(
        ids,
        theme,
        theme.color.quoteBackground,
        quote.tableLayoutAfter,
        source,
        () => {
          const content: BlockquoteContent[] =
            node.blocks ?? [
              ...node.paragraphs.map((paragraph) => ({ kind: 'paragraph' as const, paragraph })),
              ...node.children.map((child) => ({ kind: 'node' as const, node: child })),
            ]
          const items: SequenceItem[] = content.map((block): SequenceItem =>
            block.kind === 'paragraph'
              ? { kind: 'quoteParagraph', paragraph: block.paragraph, quoteBreak: block.breakBefore }
              : { kind: 'node', node: block.node, quoteBreak: block.breakBefore },
          )
          return renderSequence(items, opts, ids, quoteDepth + 1, indentDepth)
        },
        nested ? quote.nestedBordersVisible : quote.bordersVisible,
        quoteWidth,
      )
      const spaceBefore = nested ? quote.blockSpacing.spaceBeforeNested : quote.blockSpacing.spaceBefore
      const spacing = xmlAttr('spaceBefore', spaceBefore) + xmlAttr('spaceAfter', quote.blockSpacing.spaceAfter)
      return `<one:OE${own} alignment="left"${spacing}>${meta('omk-type', 'blockquote')}${node.htmlSource ? meta('omk-html-source', node.htmlSource) : ''}${table}${oeChildrenXml(extraChildren)}</one:OE>`
    }
    case 'table': {
      const columns = Math.max(1, ...node.rows.map((row) => row.length))
      const baseColumnWidth = Number.parseFloat(theme.layout.columns.table)
      const availableWidth = Number.parseFloat(availableTableWidth(theme, quoteDepth, indentDepth))
      const totalBaseWidth = baseColumnWidth * columns
      const columnWidth =
        Number.isFinite(baseColumnWidth) &&
        Number.isFinite(availableWidth) &&
        totalBaseWidth > availableWidth
          ? formatNumber(availableWidth / columns)
          : theme.layout.columns.table
      const colXml = Array.from(
        { length: columns },
        (_, index) => `<one:Column index="${index}"${xmlAttr('width', columnWidth)}/>`,
      ).join('')
      const source = anchorSource(node)
      const own = objectAttrs(ids, undefined, { role: 'table', source })
      const tableAttrs = objectAttrs(ids, undefined, { role: 'Table', source })
      const bodyStyleValue = bodyStyle(theme)
      const rows = node.rows
        .map((row, rowIndex) => {
          const rowSource = row[0]?.source ?? ''
          const rowAttrs = objectAttrs(ids, undefined, { role: 'Row', source: rowSource })
          const cells = row
            .map((cell) => {
              const cellAttrs = objectAttrs(ids, undefined, { role: 'Cell', source: cell.source })
              const bodyStyleAttr = rowIndex === 0 || !bodyStyleValue ? '' : ` style="${escapeXmlAttribute(bodyStyleValue)}"`
              const quickStyle = rowIndex === 0 ? QS.thead : rowIndex % 2 === 1 ? QS.oddRow : QS.evenRow
              const content = simpleObject(ids, theme, quickStyle, bodyStyleAttr, textContent(cell.source, cell.html), cell.source)
              return `<one:Cell${cellAttrs}><one:OEChildren>${content}</one:OEChildren></one:Cell>`
            })
            .join('')
          return `<one:Row${rowAttrs}>${cells}</one:Row>`
        })
        .join('')
      const spacing =
        xmlAttr('spaceBefore', theme.layout.table.blockSpacing.spaceBefore) +
        xmlAttr('spaceAfter', theme.layout.table.blockSpacing.spaceAfter)
      return `<one:OE${own} alignment="left"${spacing}>${node.htmlSource ? meta('omk-html-source', node.htmlSource) : ''}<one:Table${tableAttrs} bordersVisible="${theme.layout.table.bordersVisible ? 'true' : 'false'}" hasHeaderRow="false"><one:Columns>${colXml}</one:Columns>${rows}</one:Table>${oeChildrenXml(extraChildren)}</one:OE>`
    }
    case 'math': {
      if (!node.display) return ''
      const own = objectAttrs(ids, node.source)
      const spacing =
        xmlAttr('spaceBefore', theme.layout.math.blockSpacing.spaceBefore) +
        xmlAttr('spaceAfter', theme.layout.math.blockSpacing.spaceAfter) +
        xmlAttr('spaceBetween', theme.layout.math.blockSpacing.spaceBetween)
      return (
        `<one:OE${own} alignment="center"${spacing} quickStyleIndex="${QS.math}">` +
        meta('omk-source', node.source) +
        meta('omk-type', 'latex') +
        textRun(node.html) +
        oeChildrenXml(extraChildren) +
        '</one:OE>'
      )
    }
    case 'mermaid': {
      // Mermaid 渲染链路暂不纳入主题，保持原有页面 XML 样式。
      const own = objectAttrs(ids, node.source)
      let image = node.image
      if (image && (quoteDepth > 0 || indentDepth > 0)) {
        const availableWidth = Number.parseFloat(availableTableWidth(theme, quoteDepth, indentDepth))
        if (Number.isFinite(availableWidth) && image.width > availableWidth) {
          const scale = availableWidth / image.width
          image = {
            ...image,
            width: Math.max(1, Math.round(image.width * scale * 10) / 10),
            height: Math.max(1, Math.round(image.height * scale * 10) / 10),
          }
        }
      }
      const imageElement = imageXml(image, ids, node.source)
      return (
        `<one:OE${own} alignment="center" spaceBefore="8.8" spaceAfter="8.8" quickStyleIndex="${QS.math}">` +
        meta('omk-source', node.source) +
        meta('omk-type', 'mermaid') +
        imageElement +
        oeChildrenXml(extraChildren) +
        '</one:OE>'
      )
    }
    case 'markmap': {
      const own = objectAttrs(ids, node.source)
      let image = node.image
      if (image && (quoteDepth > 0 || indentDepth > 0)) {
        const availableWidth = Number.parseFloat(availableTableWidth(theme, quoteDepth, indentDepth))
        if (Number.isFinite(availableWidth) && image.width > availableWidth) {
          const scale = availableWidth / image.width
          image = {
            ...image,
            width: Math.max(1, Math.round(image.width * scale * 10) / 10),
            height: Math.max(1, Math.round(image.height * scale * 10) / 10),
          }
        }
      }
      return (
        `<one:OE${own} alignment="center" spaceBefore="8.8" spaceAfter="8.8" quickStyleIndex="${QS.math}">` +
        meta('omk-source', node.source) +
        meta('omk-type', 'markmap') +
        imageXml(image, ids, node.source) +
        oeChildrenXml(extraChildren) +
        '</one:OE>'
      )
    }
    case 'image': {
      const own = objectAttrs(ids, node.source)
      const imageAttrs = objectAttrs(ids, undefined, { role: 'Image', source: node.source })
      const image = node.image ?? { format: 'png' as const, data: TRANSPARENT_PNG, width: 1, height: 1 }
      const availableWidth = Number.parseFloat(availableTableWidth(theme, quoteDepth, indentDepth))
      let imageWidth = image.width
      let imageHeight = image.height
      // HTML <img> 的 px 尺寸先换算成 pt 作为占位尺寸；下载后再由加载项按 width/height Meta 精确设置
      if (!node.image) {
        if (node.width) imageWidth = Math.max(1, Math.round(node.width * 0.75 * 10) / 10)
        if (node.height) imageHeight = Math.max(1, Math.round(node.height * 0.75 * 10) / 10)
      }
      if (Number.isFinite(availableWidth) && imageWidth > availableWidth) {
        const scale = availableWidth / imageWidth
        imageWidth = Math.max(1, Math.round(imageWidth * scale * 10) / 10)
        imageHeight = Math.max(1, Math.round(imageHeight * scale * 10) / 10)
      }
      const spacing =
        xmlAttr('spaceBefore', theme.layout.image.blockSpacing.spaceBefore) +
        xmlAttr('spaceAfter', theme.layout.image.blockSpacing.spaceAfter)
      return (
        `<one:OE${own} alignment="${node.align ?? 'center'}"${spacing}>` +
        meta('omk-type', 'image') +
        meta('omk-source', node.source) +
        meta('markdownaddin-image-src', node.src) +
        (node.width ? meta('markdownaddin-image-width', String(node.width)) : '') +
        (node.height ? meta('markdownaddin-image-height', String(node.height)) : '') +
        `<one:Image${imageAttrs} format="${image.format}">` +
        `<one:Size width="${imageWidth}" height="${imageHeight}" isSetByUser="true"/>` +
        `<one:Data>${image.data}</one:Data>` +
        '</one:Image>' +
        oeChildrenXml(extraChildren) +
        '</one:OE>'
      )
    }
  }
}

function listItemsXml(
  lists: ListNode[],
  opts: BuildOptions,
  ids: ObjectIds,
  quoteDepth = 0,
  itemDepth = 1,
): string {
  return lists
    .map((list) =>
      list.items
        .map((item, index) =>
          listItemXml(
            opts,
            ids,
            item,
            list.ordered,
            quoteDepth,
            itemDepth,
            index === 0 ? list.htmlSource : undefined,
            list.htmlSource !== undefined,
          ),
        )
        .join(''),
    )
    .join('')
}

function listBulletPrefix(item: ListItem, ordered: boolean, index: number): string {
  if (item.task) return item.task.done ? '[x] ' : '[ ] '
  if (ordered) {
    const marker = item.marker && /^\d+[.)]$/.test(item.marker) ? item.marker : `${index + 1}.`
    return `${marker} `
  }
  return '• '
}

/**
 * 脚注续段里的列表项：不写 `one:List`，用文本项目符号的缩进子段落显示。
 * 直接子列表的原生列表符号会悬挂到父段落左缘，看起来没有缩进；嵌套一层容器又会多出一空行。
 */
function footnoteListItemXml(
  opts: BuildOptions,
  ids: ObjectIds,
  item: ListItem,
  ordered: boolean,
  index: number,
  quoteDepth: number,
  itemDepth: number,
  htmlSource?: string,
  htmlList = false,
): string {
  const theme = opts.theme ?? DEFAULT_THEME
  const bodyStyleValue = bodyStyle(theme)
  const style = bodyStyleValue ? ` style="${escapeXmlAttribute(bodyStyleValue)}"` : ''
  const own = objectAttrs(ids, item.source)
  const spacing =
    xmlAttr('spaceBefore', theme.layout.oe.spaceBefore) +
    xmlAttr('spaceAfter', theme.layout.oe.spaceAfter) +
    xmlAttr('spaceBetween', theme.layout.oe.spaceBetween)
  const orderedMeta = ordered ? meta('omk-footnote-list-ordered', '1') : ''
  const htmlMeta = htmlList ? (htmlSource ? meta('omk-html-source', htmlSource) : meta('omk-html-list', '1')) : ''
  const nestedLayout =
    xmlAttr('listSpacing', theme.layout.list.nested.listSpacing) +
    xmlAttr('listAlignment', theme.layout.list.nested.listAlignment)
  let subIndex = 0
  const childContent = (item.blocks ?? [])
    .map((block) => {
      if (block.kind === 'subitem') {
        const subOrdered = block.item.ordered ?? ordered
        const xml = footnoteListItemXml(
          opts,
          ids,
          block.item,
          subOrdered,
          subIndex,
          quoteDepth,
          itemDepth + 1,
        )
        if (subOrdered) subIndex++
        return xml
      }
      subIndex = 0
      return nodeXml(block.node as NonListMdNode, opts, ids, undefined, quoteDepth, itemDepth + 1)
    })
    .join('')
  const children = childContent
    ? `<one:OEChildren><one:ChildOELayout${nestedLayout}/>${childContent}</one:OEChildren>`
    : ''
  const quickStyle = item.task ? QS.task : ordered ? QS.ol : QS.ul
  const inner =
    meta('omk-source', item.source) +
    meta('omk-type', 'footnote-list-item') +
    orderedMeta +
    htmlMeta +
    textRun(escapeHtmlText(listBulletPrefix(item, ordered, index)) + item.html)
  return `<one:OE${own} alignment="left"${spacing} quickStyleIndex="${quickStyle}"${style}>${inner}${children}</one:OE>`
}

function footnoteListItemsXml(
  lists: ListNode[],
  opts: BuildOptions,
  ids: ObjectIds,
  quoteDepth = 0,
  itemDepth = 1,
): string {
  return lists
    .map((list) =>
      list.items
        .map((item, index) =>
          footnoteListItemXml(
            opts,
            ids,
            item,
            list.ordered,
            index,
            quoteDepth,
            itemDepth,
            index === 0 ? list.htmlSource : undefined,
            list.htmlSource !== undefined,
          ),
        )
        .join(''),
    )
    .join('')
}

/** 段落（脚注第一段）的子块：列表用带缩进的文本项目符号，其余按普通块渲染。 */
function paragraphChildrenXml(
  nodes: MdNode[],
  opts: BuildOptions,
  ids: ObjectIds,
  quoteDepth: number,
  indentDepth: number,
): string {
  return nodes
    .map((node) =>
      node.kind === 'list'
        ? footnoteListItemsXml([node], opts, ids, quoteDepth, indentDepth)
        : nodeXml(node as NonListMdNode, opts, ids, undefined, quoteDepth, indentDepth),
    )
    .join('')
}

/** 列表位于序列开头、没有可挂载的前驱块时使用的容器 OE。 */
function listContainerXml(
  lists: ListNode[],
  opts: BuildOptions,
  ids: ObjectIds,
  quoteDepth = 0,
  indentDepth = 0,
): string {
  const source = anchorSource(lists[0]!)
  const own = objectAttrs(ids, undefined, { role: 'list', source })
  // 列表项位于容器 OE 的 OEChildren 中，比当前基线深一层
  const items = listItemsXml(lists, opts, ids, quoteDepth, indentDepth + 1)
  return `<one:OE${own} alignment="left">${meta('omk-type', 'list')}<one:OEChildren>${items}</one:OEChildren></one:OE>`
}

/**
 * 按顺序渲染节点。顶层列表不再直接挂在 Outline 根级（OneNote 会把根级列表符号悬挂到正文列左侧），
 * 而是由宿主块在自身 OEChildren 中传入列表项，使其比普通段落深一层，和 OneNote 手动输入的列表一致，
 * 同时不会额外产生空段落行。只有列表位于序列开头、没有可挂载的前驱块时才生成空的列表容器 OE。
 */
function renderSequence(
  items: SequenceItem[],
  opts: BuildOptions,
  ids: ObjectIds,
  quoteDepth = 0,
  indentDepth = 0,
): string {
  const out: string[] = []
  let index = 0
  while (index < items.length) {
    const item = items[index]!
    if (isListSequenceItem(item)) {
      const lists: ListNode[] = []
      while (index < items.length) {
        const current = items[index]!
        if (!isListSequenceItem(current)) break
        lists.push(current.node)
        index++
      }
      out.push(listContainerXml(lists, opts, ids, quoteDepth, indentDepth))
      continue
    }
    const following: ListNode[] = []
    let next = index + 1
    while (next < items.length) {
      const candidate = items[next]!
      if (!isListSequenceItem(candidate)) break
      following.push(candidate.node)
      next++
    }
    // 列表项挂在前驱块的 OEChildren 中，比前驱块深一层
    const children = following.length
      ? () => listItemsXml(following, opts, ids, quoteDepth, indentDepth + 1)
      : undefined
    const xml =
      item.kind === 'node'
        ? withQuoteBreak(
            nodeXml(item.node as NonListMdNode, opts, ids, children, quoteDepth, indentDepth),
            item.quoteBreak,
          )
        : quoteParagraphXml(ids, opts.theme ?? DEFAULT_THEME, item.paragraph, children, item.quoteBreak)
    if (xml) out.push(xml)
    else if (following.length) out.push(listContainerXml(following, opts, ids, quoteDepth, indentDepth))
    index = next
  }
  return out.join('')
}

function nodesXml(nodes: MdNode[], opts: BuildOptions, ids: ObjectIds, quoteDepth = 0, indentDepth = 0): string {
  return renderSequence(
    nodes.map((node): SequenceItem => ({ kind: 'node', node })),
    opts,
    ids,
    quoteDepth,
    indentDepth,
  )
}

/**
 * 生成 `<one:OEChildren>` 的内容（不含外层 OEChildren 元素）。
 * 传入 `objectIds` 时，它应当只包含这个大纲内部各对象按文档顺序排列的 ID。
 */
export function buildOutlineChildrenXml(nodes: MdNode[], options: BuildOptions = {}): string {
  return nodesXml(nodes, options, createObjectIds(options.objectIds))
}

function tagDefXml(theme: MarkdownAddInTheme): string {
  const tag = theme.page.tagDef
  return (
    `<one:TagDef index="${escapeXmlAttribute(tag.index)}" type="${escapeXmlAttribute(tag.type)}" symbol="${escapeXmlAttribute(tag.symbol)}"` +
    ` fontColor="${escapeXmlAttribute(tag.fontColor)}" highlightColor="${escapeXmlAttribute(tag.highlightColor)}" name="${escapeXmlAttribute(tag.name)}"/>`
  )
}

function fontMetaXml(theme: MarkdownAddInTheme): string {
  const fontMeta = theme.page.fontMeta
  if (!fontMeta) return ''
  const json = JSON.stringify({
    fontSize: fontMeta.fontSize,
    color: fontMeta.color,
    lang: fontMeta.lang,
    font: fontMeta.font,
  })
  // meta() 会对属性做一次 XML 转义，最终 XML 中为 &quot;；解析后的 content 是合法 JSON。
  // 不能先手动替换成 &quot; 再交给 meta()，否则会二次转义成 &amp;quot;，其他读取该字段的插件会解析失败。
  return meta('omk-font', json)
}

function pageStylesXml(theme: MarkdownAddInTheme, frontMatter?: string, cwd?: string): string {
  return (
    tagDefXml(theme) +
    theme.quickStyles
      .map(
        (style, index) =>
          `<one:QuickStyleDef index="${index}" name="${escapeXmlAttribute(style.name)}" fontColor="${escapeXmlAttribute(style.fontColor)}" highlightColor="${escapeXmlAttribute(style.highlightColor)}" font="${escapeXmlAttribute(style.font)}" fontSize="${escapeXmlAttribute(style.fontSize)}"${style.bold ? ' bold="true"' : ''}${style.italic ? ' italic="true"' : ''}${xmlAttr('spaceBefore', style.spaceBefore)}${xmlAttr('spaceAfter', style.spaceAfter)}/>`,
      )
      .join('') +
    pageStyleMeta(theme)
      .map(([name, content]) => meta(name, content))
      .join('') +
    meta('omk-schema', '2') +
    fontMetaXml(theme) +
    (theme.id ? meta('omk-theme', theme.id) : '') +
    (cwd ? meta('omk-cwd', cwd) : '') +
    (frontMatter ? meta('omk-frontmatter', frontMatter) : '')
  )
}

export interface PageXmlOptions extends BuildOptions {
  pageId: string
  name: string
  lang?: string
  /** 导入 Markdown 文件的所在目录，用于解析相对图片路径。 */
  cwd?: string
}

/**
 * 生成完整的 OneNote 页面 XML，可直接作为 `UpdatePageContent` 的输入。
 * `pageId` 必须是目标页面的 ID；对新建页面应使用 `CreateNewPage` 返回的 ID。
 * 已验证：省略 objectID、author、时间戳的页面可以被 OneNote 接受，读回时由它补全。
 */
export function buildPageXml(nodes: MdNode[], options: PageXmlOptions): string {
  const ids = createObjectIds(options.objectIds)
  const theme = options.theme ?? DEFAULT_THEME
  const name = escapeXmlAttribute(options.name)
  const lang = escapeXmlAttribute(options.lang ?? 'zh-CN')
  // 按文档顺序分配 objectID：标题 → 大纲 → 正文
  const titleAttrs = objectAttrs(ids)
  const outlineAttrs = objectAttrs(ids)
  const body = nodesXml(nodes, options, ids)
  const frontMatter = nodes.find((node): node is Extract<MdNode, { kind: 'frontmatter' }> => node.kind === 'frontmatter')?.source
  const { position, size, indents, outlineChildLayout } = theme.page
  const outlineLayout =
    xmlAttr('listSpacing', outlineChildLayout.listSpacing) + xmlAttr('listAlignment', outlineChildLayout.listAlignment)
  const indentXml = indents.levels
    .map((level) => `<one:Indent level="${escapeXmlAttribute(level)}" indent="${escapeXmlAttribute(indents.indent)}"/>`)
    .join('')
  return (
    `<?xml version="1.0"?>` +
    `<one:Page xmlns:one="${ONE_NAMESPACE}" ID="${escapeXmlAttribute(options.pageId)}" name="${name}" lang="${lang}">` +
    pageStylesXml(theme, frontMatter, options.cwd) +
    `<one:Title lang="${lang}"><one:OE${titleAttrs} alignment="left" quickStyleIndex="${QS.title}">${textRun(options.name)}</one:OE></one:Title>` +
    `<one:Outline${outlineAttrs}>` +
    `<one:Position x="${escapeXmlAttribute(position.x)}" y="${escapeXmlAttribute(position.y)}" z="${escapeXmlAttribute(position.z)}"/><one:Size width="${escapeXmlAttribute(size.width)}" height="${escapeXmlAttribute(size.height)}" isSetByUser="true"/>` +
    meta('markdownaddin', 'render') +
    `<one:Indents>${indentXml}</one:Indents>` +
    `<one:OEChildren><one:ChildOELayout${outlineLayout}/>${body}</one:OEChildren>` +
    '</one:Outline></one:Page>'
  )
}
