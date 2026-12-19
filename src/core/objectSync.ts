/**
 * 原地更新的对象匹配：按 `omk-source` 定位已有 `one:OE` 的 objectID。
 *
 * 规则：
 * 1. 源码完全相同的对象按出现顺序精确匹配；
 * 2. 剩余区间用 LCS 对齐，再按“字符相似度 + 前后邻接是否精确匹配”判断是否为被修改的同一段；
 * 3. 无 omk-source 的结构对象（代码/引用外层、Table/Row/Cell、Image）用块内首个 omk-source
 *    + 角色 + 同键出现序号作为锚点，避免整块增删时按文档顺序错位；
 * 4. 新插入的对象没有匹配项，不生成 objectID，由 OneNote 分配；
 * 5. 已删除对象的 objectID 不会进入新 XML，因而不会残留旧内容。
 */
import type { ListItem, MdNode } from './types'
import { ONE_NAMESPACE } from './types'
import type { ObjectIdSource } from './xmlBuilder'
import { browserParse, metaValue, type ParseXml } from './xmlParser'

/** 参与锚点匹配的无源码结构对象角色。 */
export type StructureRole = 'list' | 'code' | 'blockquote' | 'table' | 'Table' | 'Row' | 'Cell' | 'Image'

/** 结构对象的稳定键：角色 + 块内首个源码 + 同键出现序号（序号用 NUL 分隔避免源码碰撞）。 */
export function structureAnchor(role: StructureRole, source: string, index: number): string {
  return `${role}\u0000${source}\u0000${index}`
}

export interface SourceEntry {
  /** `omk-source/@content`，即原始 Markdown 片段 */
  source: string
  /** 该 OE 的 objectID；新建对象为 null */
  objectId: string | null
}

export interface PageObjectIndex {
  /** 只能按文档顺序匹配的对象（Title 的 OE、Outline 等），按文档顺序 */
  structuralIds: string[]
  /** 带 omk-source 的 OE，按文档顺序 */
  sources: SourceEntry[]
  /** 无源码结构对象的 objectID 队列，键为 structureAnchor() */
  anchored: Map<string, string[]>
}

function objectIdsInDocumentOrder(doc: Document): Array<{ element: Element; id: string }> {
  return Array.from(doc.getElementsByTagName('*'))
    .map((element) => ({ element, id: element.getAttribute('objectID') ?? '' }))
    .filter((entry): entry is { element: Element; id: string } => entry.id !== '')
}

function firstSourceIn(element: Element): string {
  for (const oe of Array.from(element.getElementsByTagNameNS(ONE_NAMESPACE, 'OE'))) {
    const value = metaValue(oe, 'omk-source')
    if (value !== null) return value
  }
  return ''
}

/** Image 没有后代源码，用最近祖先 OE 的 omk-source（Mermaid 源码）作为锚点。 */
function ancestorSource(element: Element): string {
  let parent = element.parentElement
  while (parent) {
    if (parent.localName === 'OE') {
      const value = metaValue(parent, 'omk-source')
      if (value !== null) return value
    }
    parent = parent.parentElement
  }
  return ''
}

function structuralRole(element: Element): StructureRole | null {
  switch (element.localName) {
    case 'Table':
      return 'Table'
    case 'Row':
      return 'Row'
    case 'Cell':
      return 'Cell'
    case 'Image':
      return 'Image'
    case 'OE': {
      if (metaValue(element, 'omk-source') !== null) return null
      const type = metaValue(element, 'omk-type')
      if (type === 'list') return 'list'
      if (type?.startsWith('code-')) return 'code'
      if (type === 'blockquote') return 'blockquote'
      if (Array.from(element.children).some((child) => child.localName === 'Table')) return 'table'
      return null
    }
    default:
      return null
  }
}

/** 读取已有页面 XML，建立 objectID 与 omk-source/结构锚点的映射。 */
export function indexExistingPage(xml: string, parse: ParseXml = browserParse): PageObjectIndex {
  const doc = parse(xml)
  const sources: SourceEntry[] = []
  const sourceIds = new Set<string>()
  for (const oe of Array.from(doc.getElementsByTagNameNS(ONE_NAMESPACE, 'OE'))) {
    const meta = metaValue(oe, 'omk-source')
    if (meta === null) continue
    const objectId = oe.getAttribute('objectID')
    sources.push({ source: meta, objectId })
    if (objectId) sourceIds.add(objectId)
  }

  const anchored = new Map<string, string[]>()
  const anchoredIds = new Set<string>()
  const anchorCounts = new Map<string, number>()
  for (const { element, id } of objectIdsInDocumentOrder(doc)) {
    const role = structuralRole(element)
    if (!role) continue
    const source = role === 'Image' ? ancestorSource(element) : firstSourceIn(element)
    if (!source) continue
    const base = `${role}\u0000${source}`
    const index = anchorCounts.get(base) ?? 0
    anchorCounts.set(base, index + 1)
    const key = structureAnchor(role, source, index)
    const queue = anchored.get(key) ?? []
    queue.push(id)
    anchored.set(key, queue)
    anchoredIds.add(id)
  }

  return {
    structuralIds: objectIdsInDocumentOrder(doc)
      .map((entry) => entry.id)
      .filter((id) => !sourceIds.has(id) && !anchoredIds.has(id)),
    sources,
    anchored,
  }
}

/** 与 builder 输出顺序一致地收集节点中将要写入 omk-source 的文本。 */
export function sourcesFromNodes(nodes: MdNode[]): string[] {
  const result: string[] = []
  const visit = (items: MdNode[]) => {
    for (const node of items) {
      switch (node.kind) {
        case 'paragraph':
          result.push(node.source)
          if (node.children?.length) visit(node.children)
          break
        case 'heading':
          result.push(node.source)
          visit(node.children)
          break
        case 'code':
          for (const line of node.lines) result.push(line.source)
          break
        case 'blockquote':
          if (node.blocks) {
            for (const block of node.blocks) {
              if (block.kind === 'paragraph') result.push(block.paragraph.source)
              else visit([block.node])
            }
          } else {
            for (const paragraph of node.paragraphs) result.push(paragraph.source)
            visit(node.children)
          }
          break
        case 'list': {
          const visitItem = (item: ListItem) => {
            result.push(item.source)
            for (const block of item.blocks ?? []) {
              if (block.kind === 'subitem') visitItem(block.item)
              else visit([block.node])
            }
          }
          for (const item of node.items) visitItem(item)
          break
        }
        case 'table':
          for (const row of node.rows) for (const cell of row) result.push(cell.source)
          break
        case 'math':
        case 'mermaid':
        case 'markmap':
        case 'image':
        case 'toc':
        case 'hr':
          result.push(node.source)
          break
        case 'frontmatter':
          break
      }
    }
  }
  visit(nodes)
  return result
}

/** 最长公共子序列的匹配下标对，用于找出源码未变化的锚点。 */
function exactPairs(oldSources: string[], newSources: string[]): Array<[number, number]> {
  const dp: number[][] = Array.from({ length: oldSources.length + 1 }, () => Array<number>(newSources.length + 1).fill(0))
  for (let i = oldSources.length - 1; i >= 0; i--) {
    for (let j = newSources.length - 1; j >= 0; j--) {
      dp[i][j] = oldSources[i] === newSources[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1])
    }
  }
  const pairs: Array<[number, number]> = []
  let i = 0
  let j = 0
  while (i < oldSources.length && j < newSources.length) {
    if (oldSources[i] === newSources[j]) {
      pairs.push([i, j])
      i++
      j++
    } else if (dp[i + 1][j] >= dp[i][j + 1]) i++
    else j++
  }
  return pairs
}

/** 字符级 LCS 相似度，用来区分“改写过的同一段”和“新插入的段落”。 */
function similarity(a: string, b: string): number {
  if (a === b) return 1
  if (!a.length || !b.length) return 0
  // LCS 对称：把较短的字符串放到列方向，仅保留上一行，避免长段落比较时分配 O(n*m) 内存
  const rows = a.length >= b.length ? a : b
  const cols = a.length >= b.length ? b : a
  let previous = new Uint32Array(cols.length + 1)
  let current = new Uint32Array(cols.length + 1)
  for (let i = 1; i <= rows.length; i++) {
    for (let j = 1; j <= cols.length; j++) {
      current[j] =
        rows[i - 1] === cols[j - 1] ? previous[j - 1]! + 1 : Math.max(previous[j]!, current[j - 1]!)
    }
    const swap = previous
    previous = current
    current = swap
    current.fill(0)
  }
  return previous[cols.length]! / Math.max(a.length, b.length)
}

/**
 * 把旧对象的 ID 对齐到新源码序列；没有匹配的位置返回 null（新插入的对象）。
 * 只有相似度达到阈值才复用，避免把“新插入段”误认成位置相同的“已删除段”。
 */
export function alignSourceIds(oldSources: SourceEntry[], newSources: string[]): Array<string | null> {
  const result: Array<string | null> = new Array(newSources.length).fill(null)
  const pairs = exactPairs(
    oldSources.map((entry) => entry.source),
    newSources,
  )
  const usedOld = new Set<number>()
  const usedNew = new Set<number>()
  for (const [oldIndex, newIndex] of pairs) {
    if (!oldSources[oldIndex].objectId) continue
    result[newIndex] = oldSources[oldIndex].objectId
    usedOld.add(oldIndex)
    usedNew.add(newIndex)
  }

  const boundaries: Array<{ old: number; next: number; exact: boolean }> = [
    { old: -1, next: -1, exact: false },
    ...pairs.map(([oldIndex, newIndex]) => ({ old: oldIndex, next: newIndex, exact: true })),
    { old: oldSources.length, next: newSources.length, exact: false },
  ]

  const tryPair = (oldIndex: number, newIndex: number, threshold: number) => {
    if (usedOld.has(oldIndex) || usedNew.has(newIndex)) return
    const id = oldSources[oldIndex].objectId
    if (!id || similarity(oldSources[oldIndex].source, newSources[newIndex]) < threshold) return
    result[newIndex] = id
    usedOld.add(oldIndex)
    usedNew.add(newIndex)
  }

  for (let k = 0; k < boundaries.length - 1; k++) {
    const before = boundaries[k]
    const after = boundaries[k + 1]
    const oldGap: number[] = []
    for (let index = before.old + 1; index < after.old; index++) oldGap.push(index)
    const newGap: number[] = []
    for (let index = before.next + 1; index < after.next; index++) newGap.push(index)
    if (!oldGap.length || !newGap.length) continue

    // 前锚点存在时从区间开头配对，后锚点存在时从区间末尾配对；相似度阈值兜底防止误配
    const threshold = before.exact && after.exact ? 0.3 : 0.35
    if (before.exact || !after.exact) {
      for (let offset = 0; offset < oldGap.length && offset < newGap.length; offset++) {
        tryPair(oldGap[offset], newGap[offset], threshold)
      }
    }
    if (after.exact) {
      for (let offset = 1; offset <= oldGap.length && offset <= newGap.length; offset++) {
        tryPair(oldGap[oldGap.length - offset], newGap[newGap.length - offset], threshold)
      }
    }
  }
  return result
}

/** 生成 buildPageXml 可直接使用的 objectID 计划。 */
export function createSyncPlan(pageXml: string, nodes: MdNode[], parse: ParseXml = browserParse): ObjectIdSource {
  const index = indexExistingPage(pageXml, parse)
  const newSources = sourcesFromNodes(nodes)
  const aligned = alignSourceIds(index.sources, newSources)
  const bySource = new Map<string, string[]>()
  for (let i = 0; i < newSources.length; i++) {
    const id = aligned[i]
    if (!id) continue
    const queue = bySource.get(newSources[i]) ?? []
    queue.push(id)
    bySource.set(newSources[i], queue)
  }
  return { structural: index.structuralIds, bySource, byAnchor: index.anchored }
}
