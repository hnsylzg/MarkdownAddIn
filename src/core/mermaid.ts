/**
 * Mermaid 源码 → OneNote 可嵌入的位图。
 * 浏览器里把 mermaid 的 SVG 用 canvas 放大导出高分辨率 PNG（无外部依赖）；
 * 没有 DOM 的环境（如 Node 测试）退化为 SVG 的 base64，源码始终保留在 omk-source 中。
 */
import { escapeHtml } from './markdown'
import { renderMarkmap } from './markmap'
import { codeFallbackStyle, DEFAULT_THEME } from './theme'
import type { ListItem, ListItemBlock, MdNode, MermaidImage } from './types'

let initialized = false
let renderCounter = 0

// OneNote 页面正文宽度约 540pt，图片按点（1/72 英寸）保存，避免超出版心
export const MERMAID_MAX_WIDTH_PT = 520
const PX_TO_PT = 0.75
const MAX_CANVAS_SIDE = 4096

function parseAbsoluteLength(value: string | undefined): number | null {
  if (!value) return null
  const trimmed = value.trim()
  // width="100%" 这类百分比不是实际尺寸，必须忽略并回退到 viewBox
  if (trimmed.endsWith('%')) return null
  const match = /^([\d.]+)(?:px)?$/i.exec(trimmed)
  if (!match) return null
  const number = Number(match[1])
  return Number.isFinite(number) && number > 0 ? number : null
}

/**
 * 读取 Mermaid SVG 的自然尺寸（CSS 像素）。
 * Mermaid 输出的 svg 常带 width="100%" 与 style="max-width:...px;"，真实比例在 viewBox 中，
 * 因此优先使用 viewBox，只有在没有有效 viewBox 时才看 width/height 属性。
 */
export function mermaidSvgSize(svg: string): { width: number; height: number } {
  const openTag = /<svg\b[^>]*>/i.exec(svg)?.[0] ?? svg
  const viewBox = /\bviewBox\s*=\s*["']([^"']+)["']/i.exec(openTag)?.[1]
  const viewBoxNumbers = viewBox?.trim().split(/[\s,]+/).map(Number)
  const hasViewBox =
    viewBoxNumbers && viewBoxNumbers.length === 4 &&
    viewBoxNumbers.every(Number.isFinite) &&
    viewBoxNumbers[2] > 0 && viewBoxNumbers[3] > 0
  const attrWidth = parseAbsoluteLength(/\swidth\s*=\s*["']([^"']+)["']/i.exec(openTag)?.[1])
  const attrHeight = parseAbsoluteLength(/\sheight\s*=\s*["']([^"']+)["']/i.exec(openTag)?.[1])
  if (hasViewBox) {
    const width = viewBoxNumbers[2]
    const height = viewBoxNumbers[3]
    return { width: Math.max(1, width), height: Math.max(1, height) }
  }
  const width = attrWidth ?? 640
  const height = attrHeight ?? 360
  return { width: Math.max(1, width), height: Math.max(1, height) }
}

/** SVG 的 CSS 像素尺寸 → OneNote 的 point 尺寸（按版心宽度等比缩放）。 */
export function mermaidDisplaySize(widthPx: number, heightPx: number): { width: number; height: number } {
  const naturalWidth = Math.max(1, widthPx) * PX_TO_PT
  const naturalHeight = Math.max(1, heightPx) * PX_TO_PT
  const scale = Math.min(1, MERMAID_MAX_WIDTH_PT / naturalWidth)
  const round = (value: number) => Math.max(1, Math.round(value * scale * 10) / 10)
  return { width: round(naturalWidth), height: round(naturalHeight) }
}

function utf8ToBase64(text: string): string {
  const bytes = new TextEncoder().encode(text)
  let binary = ''
  for (const byte of bytes) binary += String.fromCharCode(byte)
  return btoa(binary)
}

/**
 * 浏览器将 SVG 作为图片加载时按严格 XML 解析；Mermaid 的 ticket/链接会输出
 * `xlink:href`，但部分图表（如 kanban 的 ticketBaseUrl）根节点缺少 `xmlns:xlink`，
 * 导致图片加载失败、整个图表变成占位图。这里补齐命名空间声明。
 */
export function ensureSvgNamespaces(svg: string): string {
  if (!/\bxlink:/.test(svg)) return svg
  return svg.replace(/<svg\b[^>]*>/, (open) => {
    if (/\bxmlns:xlink\s*=/.test(open)) return open
    return open.replace(/^<svg\b/, '<svg xmlns:xlink="http://www.w3.org/1999/xlink"')
  })
}

/** 渲染单个图表；失败时返回 null，让 builder 写入占位图片但仍保留源码。 */
export async function renderMermaid(source: string): Promise<MermaidImage | null> {
  try {
    const { default: mermaid } = await import('mermaid')
    if (!initialized) {
      mermaid.initialize({
        startOnLoad: false,
        securityLevel: 'strict',
        theme: 'default',
        // 默认的 HTML 标签在离屏渲染时没有挂载节点，会触发 getBoundingClientRect 异常
        flowchart: { htmlLabels: false },
      })
      initialized = true
    }
    const { svg } = await mermaid.render(`markdownaddin-mermaid-${Date.now()}-${renderCounter++}`, source)
    const rasterSvg = ensureSvgNamespaces(svg)
    const natural = mermaidSvgSize(svg)
    const display = mermaidDisplaySize(natural.width, natural.height)
    if (typeof document === 'undefined' || typeof Image === 'undefined') {
      return { format: 'svg', data: utf8ToBase64(rasterSvg), width: display.width, height: display.height }
    }
    const image = new Image()
    await new Promise<void>((resolve, reject) => {
      image.onload = () => resolve()
      image.onerror = () => reject(new Error('Mermaid SVG 加载失败'))
      image.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(rasterSvg)}`
    })
    // 位图按 2 倍像素导出保证清晰度，但 OneNote 中的显示尺寸使用 display（point），
    // 两者分离，否则图片会被放大 2 倍且容易超出版心
    const maxSide = Math.max(natural.width, natural.height)
    const pixelScale = Math.max(0.5, Math.min(2, MAX_CANVAS_SIDE / maxSide))
    const canvas = document.createElement('canvas')
    canvas.width = Math.max(1, Math.round(natural.width * pixelScale))
    canvas.height = Math.max(1, Math.round(natural.height * pixelScale))
    const context = canvas.getContext('2d')
    if (!context) throw new Error('无法创建 canvas 上下文')
    context.drawImage(image, 0, 0, canvas.width, canvas.height)
    const data = canvas.toDataURL('image/png').split(',')[1]
    return data ? { format: 'png', data, width: display.width, height: display.height } : null
  } catch {
    return null
  }
}

/** Markmap 渲染失败时退回普通代码块，保留可读源码。 */
function markmapFallbackNode(source: string): MdNode {
  const fallbackStyle = codeFallbackStyle(DEFAULT_THEME)
  return {
    kind: 'code',
    lang: 'markmap',
    lines: source.split('\n').map((line) => ({
      source: line,
      html: fallbackStyle ? `<span style="${fallbackStyle}">${escapeHtml(line)}</span>` : escapeHtml(line),
    })),
  }
}

/** 递归填充节点树中尚未渲染的 Mermaid / Markmap 图片。 */
export async function renderMermaidNodes(nodes: MdNode[]): Promise<MdNode[]> {
  return Promise.all(
    nodes.map(async (node) => {
      if (node.kind === 'mermaid') {
        return node.image ? node : { ...node, image: await renderMermaid(node.source) }
      }
      if (node.kind === 'markmap') {
        if (node.image) return node
        const image = await renderMarkmap(node.source)
        return image ? { ...node, image } : markmapFallbackNode(node.source)
      }
      if (node.kind === 'list') {
        const renderItem = async (item: ListItem): Promise<ListItem> => {
          if (!item.blocks?.length) return item
          const blocks = await Promise.all(
            item.blocks.map(async (block): Promise<ListItemBlock> => {
              if (block.kind === 'subitem') return { kind: 'subitem', item: await renderItem(block.item) }
              const [rendered] = await renderMermaidNodes([block.node])
              return { kind: 'node', node: rendered! }
            }),
          )
          return { ...item, blocks }
        }
        return { ...node, items: await Promise.all(node.items.map(renderItem)) }
      }
      if (node.kind === 'blockquote') {
        if (node.blocks) {
          const blocks = await Promise.all(
            node.blocks.map(async (block) =>
              block.kind === 'node'
                ? { ...block, node: (await renderMermaidNodes([block.node]))[0]! }
                : block,
            ),
          )
          const children = blocks.flatMap((block) => (block.kind === 'node' ? [block.node] : []))
          return { ...node, blocks, children }
        }
        if (node.children.length) return { ...node, children: await renderMermaidNodes(node.children) }
      }
      if (node.kind === 'heading' && node.children.length) {
        return { ...node, children: await renderMermaidNodes(node.children) }
      }
      return node
    }),
  )
}
