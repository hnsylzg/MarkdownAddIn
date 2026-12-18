import { analyzeInlineMarkdown } from './markdown'
import { convertOneNoteRichHtmlToMarkdown, restoreKbdTags } from './richText'
import {
  escapeMarkdownInlineText,
  extractTextFromOneNoteHtml,
  isSourceLineOe,
  normalizeCodeLine,
  normalizeInlineText,
} from './textEdit'
import type { BlockquoteContent, Inline, ListItem, ListItemBlock, MdNode } from './types'
import { ONE_NAMESPACE } from './types'

/** 解析 OneNote 页面 XML 得到的结果。 */
export interface ParsedPage {
  pageId: string
  name: string
  lastModifiedTime: string | null
  /** 页面级 `one:Meta`（主题样式表、`omk-schema` 等）。 */
  pageMeta: Record<string, string>
  /** `one:Outline` 上的 `one:Meta`。 */
  outlineMeta: Record<string, string>
  /** 按页面结构还原的节点；所有 `source` 都是原始 `omk-source`。 */
  nodes: MdNode[]
  /** 还原出的 Markdown 文本。 */
  markdown: string
  warnings: string[]
}

export type ParseXml = (xml: string) => Document

export const browserParse: ParseXml = (xml) => new DOMParser().parseFromString(xml, 'application/xml')

function childrenByLocalName(parent: Element, localName: string): Element[] {
  return Array.from(parent.children).filter((child) => child.localName === localName)
}

function childByLocalName(parent: Element, localName: string): Element | null {
  return childrenByLocalName(parent, localName)[0] ?? null
}

/** 直接挂在节点上的 `one:Meta/@content`；不存在时返回 null。 */
export function metaValue(object: Element, name: string): string | null {
  for (const meta of childrenByLocalName(object, 'Meta')) {
    if (meta.getAttribute('name') === name) return meta.getAttribute('content') ?? ''
  }
  return null
}

function metasOf(object: Element): Record<string, string> {
  const result: Record<string, string> = {}
  for (const meta of childrenByLocalName(object, 'Meta')) {
    result[meta.getAttribute('name') ?? ''] = meta.getAttribute('content') ?? ''
  }
  return result
}

const TEXT_NODE = 3
const CDATA_SECTION_NODE = 4

function serialize(node: Node): string {
  const Serializer = node.ownerDocument?.defaultView?.XMLSerializer ?? globalThis.XMLSerializer
  return new Serializer().serializeToString(node)
}

/** `one:T` 的原始内容：CDATA 取原文，普通节点序列化为 XML；存在多个 T 时按顺序拼接。 */
function textHtml(object: Element): string {
  return childrenByLocalName(object, 'T')
    .map((text) =>
      Array.from(text.childNodes)
        .map((node) => (node.nodeType === TEXT_NODE || node.nodeType === CDATA_SECTION_NODE ? node.nodeValue ?? '' : serialize(node)))
        .join(''),
    )
    .join('')
}

/** 容器内所有带 `omk-source` 的 OE，按文档顺序。 */
function sourceObjects(container: Element): Element[] {
  return Array.from(container.getElementsByTagNameNS(ONE_NAMESPACE, 'OE')).filter((oe) => metaValue(oe, 'omk-source') !== null)
}

/** 单格表格容器（代码块/引用块）中直接位于 Cell/OEChildren 下的 OE，保留嵌套层级。 */
function tableCellObjects(container: Element): Element[] {
  const table = childByLocalName(container, 'Table')
  const row = table && childByLocalName(table, 'Row')
  const cell = row && childByLocalName(row, 'Cell')
  const children = cell && childByLocalName(cell, 'OEChildren')
  return children ? childrenByLocalName(children, 'OE') : []
}

/**
 * 比较 `omk-source` 预期显示的文本与 OneNote 中实际的 `one:T` 文本：
 * - 未改动：原样返回 source，保证 Markdown 写法不丢失；
 * - 纯文本修改：返回转义后的新文本；
 * - 富文本修改：按 OneNote 样式/内容尽力反推 Markdown，尽量保存用户修改。
 */
function reconcileInlineSource(source: string, html: string, options: { implicitBold?: boolean } = {}): string {
  const analysis = analyzeInlineMarkdown(source)
  if (!analysis.comparable) return source
  const actualRaw = extractTextFromOneNoteHtml(html)
  if (normalizeInlineText(actualRaw) === normalizeInlineText(analysis.visibleText)) return source
  // 多段落列表项源码（\n\n）整体重写会丢段落边界，暂按富文本处理
  if (analysis.plainOnly && !/\n\s*\n/.test(source)) {
    return escapeMarkdownInlineText(actualRaw.replace(/^\s+|\s+$/g, ''))
  }
  // 富文本变化一律尽力回写：即使包含 <kbd> 内部文字变化、硬换行、标题显式粗体等
  // 无法完全保持原语法的情况，也优先保存用户修改后的内容，而不是保留旧源码并回退。
  const converted = convertOneNoteRichHtmlToMarkdown(html, {
    implicitBold: options.implicitBold,
    sourceLinks: analysis.linkHrefs,
    sourceMath: analysis.mathTokens,
  })
  const kbd = restoreKbdTags(converted, analysis.kbdTexts)
  return kbd.complete ? kbd.markdown : converted
}

/** 标题：保留 ATX/Setext 标记，只对标题正文做文本回写。 */
function reconcileHeadingSource(source: string, html: string): string {
  const normalized = source.replace(/\r\n?/g, '\n')
  let prefix = ''
  let content = ''
  let suffix = ''
  const atx = /^(#{1,6})([ \t]+)([\s\S]*)$/.exec(normalized)
  if (atx) {
    prefix = `${atx[1]}${atx[2]}`
    let rest = atx[3] ?? ''
    const closing = /([ \t]+#+[ \t]*)$/.exec(rest)
    if (closing) {
      suffix = closing[0]
      rest = rest.slice(0, rest.length - suffix.length)
    }
    content = rest
  } else {
    const lines = normalized.split('\n')
    const last = lines[lines.length - 1] ?? ''
    if (lines.length > 1 && /^[ \t]*(?:=+|-+)[ \t]*$/.test(last)) {
      content = lines.slice(0, -1).join('\n')
      suffix = `\n${last}`
    } else {
      return source
    }
  }
  return `${prefix}${reconcileInlineSource(content, html, { implicitBold: true })}${suffix}`
}

function readInline(oe: Element, options: { implicitBold?: boolean } = {}): Inline {
  const source = metaValue(oe, 'omk-source') ?? ''
  const html = textHtml(oe)
  return { source: reconcileInlineSource(source, html, options), html }
}

function readCodeLine(oe: Element): Inline {
  const source = metaValue(oe, 'omk-source') ?? ''
  const html = textHtml(oe)
  const actual = extractTextFromOneNoteHtml(html).replace(/\n+$/, '')
  return { source: normalizeCodeLine(actual) === normalizeCodeLine(source) ? source : actual, html }
}

/** 表格单元格：优先读已有 omk-source 的 OE；OneNote 中新增的单元格没有 source，取实际文本作为新内容。 */
function readTableCell(cell: Element, options: { implicitBold?: boolean } = {}): Inline {
  const first = sourceObjects(cell)[0]
  if (first) return readInline(first, options)
  const children = childByLocalName(cell, 'OEChildren')
  const candidate =
    children &&
    childrenByLocalName(children, 'OE').find((oe) => extractTextFromOneNoteHtml(textHtml(oe)).trim() !== '')
  if (!candidate) return { source: '', html: '' }
  const html = textHtml(candidate)
  const actual = extractTextFromOneNoteHtml(html).replace(/^\s+|\s+$/g, '')
  return { source: escapeMarkdownInlineText(actual), html }
}

function parseImageSource(source: string): { src: string; alt: string; title?: string } {
  const match = /^!\[([^\]]*)\]\(\s*(<[^>]*>|[^\s)]+)(?:\s+["']([^"']*)["'])?\s*\)$/.exec(source.trim())
  if (!match) return { src: '', alt: '' }
  const rawSrc = match[2] ?? ''
  const src = rawSrc.startsWith('<') && rawSrc.endsWith('>') ? rawSrc.slice(1, -1) : rawSrc
  return { src, alt: match[1] ?? '', title: match[3] }
}

type List = Extract<MdNode, { kind: 'list' }>
const isList = (node: MdNode): node is List => node.kind === 'list'

interface ListItemOrigin {
  /** 在原有序列表中的 0 基位置。 */
  index: number
  /** 原有序列表的起始编号。 */
  start: number
}

/** 只存在于解析阶段的列表位置元数据；用于检测 OneNote 中对列表项的新增/删除/重排。 */
const listItemOrigins = new WeakMap<ListItem, ListItemOrigin>()

/**
 * 读取一个 `one:OE`，返回它产生的块（可能为空）以及需要继续向下处理的子 OE。
 * 列表缩进不保存在 `omk-source` 里，而是由 `OEChildren` 的嵌套层数表达。
 */
function readObject(oe: Element, warnings: string[]): { node: MdNode | null; pendingChildren: Element[] } {
  const type = metaValue(oe, 'omk-type')
  const source = metaValue(oe, 'omk-source')
  const children = childByLocalName(oe, 'OEChildren')
  const pendingChildren = children ? childrenByLocalName(children, 'OE') : []
  const container = { node: null, pendingChildren: [] as Element[] }

  // 顶层列表容器：本身不产生块，继续向下收集其中的列表项
  if (type === 'list') return { node: null, pendingChildren }
  if (type?.startsWith('code-')) {
    // 只读取单格表格内的代码行；直接挂在代码块 OE 下的 OEChildren 是后续列表等块，不是代码内容
    const lines = tableCellObjects(oe).map(readCodeLine)
    if (lines.length === 0) warnings.push(`空代码块：${type}`)
    return { pendingChildren, node: { kind: 'code', lang: type.slice('code-'.length), lines } }
  }
  if (type === 'blockquote') {
    // 直接读取单元格下的 OE：段落保留为 Inline，列表/代码块等保留为子节点层级
    const paragraphs: Inline[] = []
    const children: MdNode[] = []
    const blocks: BlockquoteContent[] = []
    for (const cellOe of tableCellObjects(oe)) {
      const breakBefore = metaValue(cellOe, 'omk-quote-break') === '1'
      const nodes = walk([cellOe], warnings)
      nodes.forEach((node, index) => {
        const extra = index === 0 && breakBefore ? { breakBefore: true } : {}
        if (node.kind === 'paragraph') {
          const paragraph = { source: node.source, html: node.html }
          paragraphs.push(paragraph)
          blocks.push({ kind: 'paragraph', paragraph, ...extra })
        } else {
          children.push(node)
          blocks.push({ kind: 'node', node, ...extra })
        }
      })
    }
    return { pendingChildren, node: { kind: 'blockquote', paragraphs, children, blocks } }
  }
  if (type === 'toc') {
    return { pendingChildren, node: { kind: 'toc', source: source ?? '[toc]', entries: [] } }
  }
  if (type === 'hr') {
    return { pendingChildren, node: { kind: 'hr', source: source ?? '---' } }
  }
  if (type === 'image') {
    const image = childByLocalName(oe, 'Image')
    const data = image ? childByLocalName(image, 'Data')?.textContent?.trim() ?? '' : ''
    const size = image && childByLocalName(image, 'Size')
    const number = (name: string) => Number(size?.getAttribute(name)) || 1
    const parsed = parseImageSource(source ?? '')
    return {
      pendingChildren,
      node: {
        kind: 'image',
        source: source ?? '',
        src: parsed.src,
        alt: parsed.alt,
        title: parsed.title,
        image: data
          ? { format: image?.getAttribute('format') === 'svg' ? 'svg' : 'png', data, width: number('width'), height: number('height') }
          : null,
      },
    }
  }
  if (type === 'latex') {
    return { pendingChildren, node: { kind: 'math', display: true, source: source ?? '', tex: '', html: textHtml(oe) } }
  }
  if (type === 'mermaid' || type === 'markmap') {
    const image = childByLocalName(oe, 'Image')
    const data = image ? childByLocalName(image, 'Data')?.textContent?.trim() ?? '' : ''
    const size = image && childByLocalName(image, 'Size')
    const number = (name: string) => Number(size?.getAttribute(name)) || 1
    return {
      pendingChildren,
      node: {
        kind: type,
        source: source ?? '',
        image: data ? { format: image?.getAttribute('format') === 'svg' ? 'svg' : 'png', data, width: number('width'), height: number('height') } : null,
      },
    }
  }

  const table = childByLocalName(oe, 'Table')
  if (table && source === null) {
    const rows = childrenByLocalName(table, 'Row').map((row, rowIndex) =>
      childrenByLocalName(row, 'Cell').map((cell) =>
        readTableCell(cell, { implicitBold: rowIndex === 0 }),
      ),
    )
    return { pendingChildren, node: { kind: 'table', rows } }
  }

  if (type?.startsWith('heading-')) {
    const level = Number(type.slice('heading-'.length))
    const html = textHtml(oe)
    const updatedSource = reconcileHeadingSource(source ?? '', html)
    return {
      pendingChildren,
      node: { kind: 'heading', level: Number.isFinite(level) ? level : 1, source: updatedSource, html, children: [] },
    }
  }

  if (source !== null) {
    const html = textHtml(oe)
    const updatedSource = reconcileInlineSource(source, html)
    const list = childByLocalName(oe, 'List')
    const tag = childByLocalName(oe, 'Tag')
    if (list || tag) {
      const ordered = list ? childByLocalName(list, 'Number') !== null : false
      const item: ListItem = { source: updatedSource, html, ordered }
      const marker = metaValue(oe, 'omk-list-marker')
      if (ordered && marker) {
        item.marker = marker
        const rawIndex = metaValue(oe, 'omk-list-index')
        const rawStart = metaValue(oe, 'omk-list-start')
        const index = rawIndex === null ? Number.NaN : Number(rawIndex)
        const start = rawStart === null ? Number.NaN : Number(rawStart)
        if (Number.isInteger(index) && index >= 0 && Number.isFinite(start)) {
          listItemOrigins.set(item, { index, start })
        }
      }
      if (metaValue(oe, 'omk-list-break') === '1') item.breakBefore = true
      // 任务项带 `one:Tag`；位于有序列表中的任务项同时带 `one:List/Number`
      if (tag) item.task = { done: tag.getAttribute('completed') !== 'false' }
      return { pendingChildren, node: { kind: 'list', ordered, items: [item] } }
    }
    return { pendingChildren, node: { kind: 'paragraph', source: updatedSource, text: updatedSource, html } }
  }

  // 用户在 OneNote 中新增的普通行（没有 omk-source / omk-type）：
  // 按 OneMark 的模型视为未转换源码行，保留原始 Markdown 文本，不做转义/不自动当渲染段落；
  // 只有带 List/Tag 的新增项仍按新增渲染列表项处理。
  if (type === null && !isSourceLineOe(oe)) {
    const html = textHtml(oe)
    const actual = extractTextFromOneNoteHtml(html).replace(/\r\n?/g, '\n')
    if (actual.trim()) {
      const list = childByLocalName(oe, 'List')
      const tag = childByLocalName(oe, 'Tag')
      if (list || tag) {
        const escaped = escapeMarkdownInlineText(actual.replace(/^\s+|\s+$/g, ''))
        const ordered = list ? childByLocalName(list, 'Number') !== null : false
        const item: ListItem = { source: escaped, html, ordered }
        if (tag) item.task = { done: tag.getAttribute('completed') !== 'false' }
        return { pendingChildren, node: { kind: 'list', ordered, items: [item] } }
      }
      return { pendingChildren, node: { kind: 'paragraph', source: actual, text: actual, html } }
    }
  }

  // 无源码的 OE（页面标题、未知容器）不产生块，只继续处理其子节点
  if (type) warnings.push(`未识别的 omk-type：${type}`)
  return { ...container, pendingChildren }
}

/** 把一组平级的 OE 转成节点列表；连续的同类列表项合并为一个列表节点。 */
function walk(objects: Element[], warnings: string[]): MdNode[] {
  const nodes: MdNode[] = []
  for (const oe of objects) {
    const { node, pendingChildren } = readObject(oe, warnings)
    const nested = walk(pendingChildren, warnings)
    if (!node) {
      // 无源码容器（如顶层列表容器）里的子节点继续按平级处理；相邻列表容器仍合并为一个列表块
      for (const child of nested) {
        const last = nodes[nodes.length - 1]
        if (isList(child) && last && isList(last)) last.items.push(...child.items)
        else nodes.push(child)
      }
      continue
    }
    if (node.kind === 'heading') {
      node.children = nested
      nodes.push(node)
      continue
    }
    if (isList(node)) {
      // 子节点按原顺序保留：列表项成为嵌套子项，其余块（如脚注定义段落）作为列表项内的附加块
      const blocks: ListItemBlock[] = []
      for (const child of nested) {
        if (isList(child)) {
          for (const item of child.items) blocks.push({ kind: 'subitem', item })
        } else {
          blocks.push({ kind: 'node', node: child })
        }
      }
      if (blocks.length > 0) node.items[0].blocks = blocks
      const last = nodes[nodes.length - 1]
      if (last && isList(last)) last.items.push(...node.items)
      else nodes.push(node)
      continue
    }
    nodes.push(node, ...nested)
  }
  return nodes
}

/**
 * 计算列表项最终使用的编号标记：
 * - 列表结构未变（或旧页面没有位置元数据）时保留每项原始 marker，维持源码写法；
 * - 检测到新增/删除/重排后，从原起始编号按当前顺序重新生成编号。
 */
function orderedMarkers(items: ListItem[], fallbackOrdered: boolean): Map<ListItem, string> {
  const result = new Map<ListItem, string>()
  let index = 0
  while (index < items.length) {
    const first = items[index]!
    if (!(first.ordered ?? fallbackOrdered) || first.task) {
      index++
      continue
    }
    let end = index
    while (end < items.length) {
      const current = items[end]!
      if (!(current.ordered ?? fallbackOrdered) || current.task) break
      end++
    }
    const run = items.slice(index, end)
    const allLegacy = run.every((item) => item.marker !== undefined && !listItemOrigins.has(item))
    let valid = allLegacy
    if (!allLegacy) {
      valid = true
      let expected = 0
      for (const item of run) {
        const origin = listItemOrigins.get(item)
        if (!item.marker || !origin) {
          valid = false
          break
        }
        if (origin.index === 0) expected = 0
        if (origin.index !== expected) {
          valid = false
          break
        }
        expected++
      }
    }
    if (valid) {
      for (const item of run) if (item.marker) result.set(item, item.marker)
    } else {
      const withOrigin = run.find((item) => listItemOrigins.has(item))
      const firstMarker = run.find((item) => item.marker !== undefined)?.marker
      const markerMatch = firstMarker ? /^(\d+)([.)])$/.exec(firstMarker) : null
      const start = (withOrigin && listItemOrigins.get(withOrigin)!.start) ?? (markerMatch ? Number(markerMatch[1]) : 1)
      const delimiter = markerMatch?.[2] ?? '.'
      run.forEach((item, position) => result.set(item, `${start + position}${delimiter}`))
    }
    index = end
  }
  return result
}

/** 把节点还原为 Markdown 文本。 */
export function nodesToMarkdown(nodes: MdNode[]): string {
  const blocks: string[] = []
  const renderList = (items: ListItem[], ordered: boolean, depth: number): string => {
    const markers = orderedMarkers(items, ordered)
    const rendered = items.map((item) => {
      const indent = ' '.repeat(depth)
      const itemOrdered = item.ordered ?? ordered
      const marker = item.task
        ? item.task.done
          ? '- [x] '
          : '- [ ] '
        : itemOrdered
          ? `${markers.get(item) ?? item.marker ?? '1.'} `
          : '- '
      // 子列表/续行缩进等于父级缩进 + 父级标记宽度；有序标记 `1. ` 宽 3，无序/任务标记宽 2
      const childDepth = depth + (itemOrdered && !item.task ? 3 : 2)
      const continuationIndent = ' '.repeat(childDepth)
      const own = `${indent}${marker}${item.source
        .split('\n')
        .map((line, index) => (index === 0 ? line : line ? `${continuationIndent}${line}` : ''))
        .join('\n')}`
      let block = own
      const itemBlocks = item.blocks ?? []
      let blockIndex = 0
      while (blockIndex < itemBlocks.length) {
        const current = itemBlocks[blockIndex]!
        if (current.kind === 'subitem') {
          const group: ListItem[] = []
          while (blockIndex < itemBlocks.length && itemBlocks[blockIndex]!.kind === 'subitem') {
            group.push((itemBlocks[blockIndex] as Extract<ListItemBlock, { kind: 'subitem' }>).item)
            blockIndex++
          }
          const separator = block === own && !group[0]?.breakBefore ? '\n' : '\n\n'
          block += `${separator}${renderList(group, group[0]?.ordered ?? itemOrdered, childDepth)}`
        } else {
          const nodeIndent = ' '.repeat(childDepth)
          const nodeMd = nodesToMarkdown([current.node])
            .split('\n')
            .map((line) => (line ? `${nodeIndent}${line}` : ''))
            .join('\n')
          block += `\n\n${nodeMd}`
          blockIndex++
        }
      }
      return block
    })
    return rendered.reduce((acc, part, index) => {
      if (index === 0) return part
      return `${acc}${items[index]?.breakBefore ? '\n\n' : '\n'}${part}`
    }, '')
  }

  for (const node of nodes) {
    switch (node.kind) {
      case 'paragraph':
        blocks.push(node.source)
        break
      case 'heading':
        blocks.push(node.children.length ? `${node.source}\n\n${nodesToMarkdown(node.children)}` : node.source)
        break
      case 'code':
        blocks.push(['```' + node.lang, ...node.lines.map((line) => line.source), '```'].join('\n'))
        break
      case 'blockquote': {
        const content: BlockquoteContent[] = node.blocks ?? [
          ...node.paragraphs.map((paragraph) => ({ kind: 'paragraph' as const, paragraph })),
          ...node.children.map((child) => ({ kind: 'node' as const, node: child })),
        ]
        let quoteMarkdown = ''
        content.forEach((block, index) => {
          const markdown = block.kind === 'paragraph' ? block.paragraph.source : nodesToMarkdown([block.node])
          const prefixed = markdown
            .split('\n')
            .map((line) => (line ? `> ${line}` : '>'))
            .join('\n')
          if (index > 0) quoteMarkdown += block.breakBefore ? '\n>\n' : '\n'
          quoteMarkdown += prefixed
        })
        blocks.push(quoteMarkdown)
        break
      }
      case 'toc':
        blocks.push(node.source || '[toc]')
        break
      case 'frontmatter':
        blocks.push(node.source)
        break
      case 'hr':
        blocks.push(node.source || '---')
        break
      case 'list':
        blocks.push(renderList(node.items, node.ordered, 0))
        break
      case 'table': {
        const row = (cells: Inline[]) => `| ${cells.map((cell) => cell.source.replace(/\|/g, '\\|')).join(' | ')} |`
        const lines = node.rows.map(row)
        if (lines.length > 0) lines.splice(1, 0, `| ${node.rows[0].map(() => '---').join(' | ')} |`)
        blocks.push(lines.join('\n'))
        break
      }
      case 'math':
        blocks.push(node.source)
        break
      case 'mermaid':
        blocks.push(['```mermaid', node.source, '```'].join('\n'))
        break
      case 'markmap':
        blocks.push(['```markmap', node.source, '```'].join('\n'))
        break
      case 'image':
        blocks.push(node.source)
        break
    }
  }
  return blocks.join('\n\n')
}

/** 从 OneNote 页面 XML 中提取 `omk-source` 并还原 Markdown。 */
export function parseOneNotePage(xml: string, parse: ParseXml = browserParse): ParsedPage {
  const doc = parse(xml)
  const page = doc.documentElement
  if (page.localName !== 'Page' || doc.getElementsByTagName('parsererror').length > 0) {
    throw new Error('不是有效的 OneNote 页面 XML')
  }
  const warnings: string[] = []
  const outline = doc.getElementsByTagNameNS(ONE_NAMESPACE, 'Outline').item(0)
  const objects: Element[] = []
  if (outline) {
    for (const children of childrenByLocalName(outline, 'OEChildren')) objects.push(...childrenByLocalName(children, 'OE'))
  }
  const nodes = walk(objects, warnings)
  const pageMeta = metasOf(page)
  if (pageMeta['omk-frontmatter']) nodes.unshift({ kind: 'frontmatter', source: pageMeta['omk-frontmatter'] })
  return {
    pageId: page.getAttribute('ID') ?? '',
    name: page.getAttribute('name') ?? '',
    lastModifiedTime: page.getAttribute('lastModifiedTime'),
    pageMeta,
    outlineMeta: outline ? metasOf(outline) : {},
    nodes,
    markdown: nodesToMarkdown(nodes),
    warnings,
  }
}
