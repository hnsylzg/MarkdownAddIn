import type { BlockquoteContent, Inline, ListItem, MdNode } from './types'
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

/** `one:T` 的原始内容：CDATA 取原文，普通节点序列化为 XML。 */
function textHtml(object: Element): string {
  const text = childByLocalName(object, 'T')
  if (!text) return ''
  return Array.from(text.childNodes)
    .map((node) => (node.nodeType === TEXT_NODE || node.nodeType === CDATA_SECTION_NODE ? node.nodeValue ?? '' : serialize(node)))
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

function toInline(oe: Element): Inline {
  return { source: metaValue(oe, 'omk-source') ?? '', html: textHtml(oe) }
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
    const lines = tableCellObjects(oe).map(toInline)
    if (lines.length === 0) warnings.push(`空代码块：${type}`)
    return { pendingChildren, node: { kind: 'code', lang: type.slice('code-'.length), lines } }
  }
  if (type === 'blockquote') {
    // 直接读取单元格下的 OE：段落保留为 Inline，列表/代码块等保留为子节点层级
    const nested = walk(tableCellObjects(oe), warnings)
    const paragraphs: Inline[] = []
    const children: MdNode[] = []
    const blocks: BlockquoteContent[] = []
    for (const node of nested) {
      if (node.kind === 'paragraph') {
        const paragraph = { source: node.source, html: node.html }
        paragraphs.push(paragraph)
        blocks.push({ kind: 'paragraph', paragraph })
      } else {
        children.push(node)
        blocks.push({ kind: 'node', node })
      }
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
    const rows = childrenByLocalName(table, 'Row').map((row) =>
      childrenByLocalName(row, 'Cell').map((cell) => {
        const first = sourceObjects(cell)[0]
        return first ? toInline(first) : { source: '', html: '' }
      }),
    )
    return { pendingChildren, node: { kind: 'table', rows } }
  }

  if (type?.startsWith('heading-')) {
    const level = Number(type.slice('heading-'.length))
    return {
      pendingChildren,
      node: { kind: 'heading', level: Number.isFinite(level) ? level : 1, source: source ?? '', html: textHtml(oe), children: [] },
    }
  }

  if (source !== null) {
    const list = childByLocalName(oe, 'List')
    const tag = childByLocalName(oe, 'Tag')
    if (list || tag) {
      const ordered = list ? childByLocalName(list, 'Number') !== null : false
      const item: ListItem = { source, html: textHtml(oe), ordered, children: [] }
      if (metaValue(oe, 'omk-list-break') === '1') item.breakBefore = true
      // 任务项带 `one:Tag`；位于有序列表中的任务项同时带 `one:List/Number`
      if (tag) item.task = { done: tag.getAttribute('completed') !== 'false' }
      return { pendingChildren, node: { kind: 'list', ordered, items: [item] } }
    }
    return { pendingChildren, node: { kind: 'paragraph', source, text: source, html: textHtml(oe) } }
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
      // 子节点里的全部列表项成为当前项的嵌套子项（有序/无序混排按每项分别记录），其余子块原样保留
      node.items[0].children = nested.filter(isList).flatMap((item) => item.items)
      nodes.push(...nested.filter((item) => !isList(item)))
      const last = nodes[nodes.length - 1]
      if (last && isList(last)) last.items.push(...node.items)
      else nodes.push(node)
      continue
    }
    nodes.push(node, ...nested)
  }
  return nodes
}

/** 把节点还原为 Markdown 文本。 */
export function nodesToMarkdown(nodes: MdNode[]): string {
  const blocks: string[] = []
  const renderList = (items: ListItem[], ordered: boolean, depth: number): string => {
    const rendered = items.map((item) => {
      const indent = ' '.repeat(depth)
      const itemOrdered = item.ordered ?? ordered
      const marker = item.task ? (item.task.done ? '- [x] ' : '- [ ] ') : itemOrdered ? '1. ' : '- '
      const own = `${indent}${marker}${item.source.split('\n').join(`\n${indent}  `)}`
      // 子列表缩进等于父级缩进 + 父级标记宽度；有序标记 `1. ` 宽 3，无序/任务标记宽 2
      const childDepth = depth + (itemOrdered && !item.task ? 3 : 2)
      return item.children.length ? `${own}\n${renderList(item.children, itemOrdered, childDepth)}` : own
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
        const parts = content.map((block) => {
          const markdown = block.kind === 'paragraph' ? block.paragraph.source : nodesToMarkdown([block.node])
          return markdown
            .split('\n')
            .map((line) => (line ? `> ${line}` : '>'))
            .join('\n')
        })
        blocks.push(parts.join('\n'))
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
