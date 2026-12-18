/**
 * Markmap 思维导图：Markdown 源码 → SVG → OneNote 可嵌入的 PNG。
 * 与 Mermaid 一样懒加载渲染库，源码始终保留在 omk-source 中；
 * 没有 DOM 的环境（Node 测试 / 渲染失败）返回 null，由调用方退回普通代码块。
 */
import type { Transformer } from 'markmap-lib/no-plugins'
import type { EmbeddedImage } from './types'

const MARKMAP_MAX_WIDTH_PT = 520
const MARKMAP_PX_TO_PT = 0.75
const MARKMAP_MAX_CANVAS_SIDE = 4096
const MARKMAP_RENDER_TIMEOUT_MS = 15000
const MARKMAP_IMAGE_TIMEOUT_MS = 10000
const MARKMAP_NODE_MAX_WIDTH_PX = 220
const MARKMAP_SPACING_HORIZONTAL = 48
const MARKMAP_SPACING_VERTICAL = 6
const MARKMAP_PADDING_PX = 8

let transformerPromise: Promise<Transformer> | null = null
let renderQueue: Promise<void> = Promise.resolve()

function getTransformer(): Promise<Transformer> {
  transformerPromise ??= import('markmap-lib/no-plugins').then(({ Transformer }) => {
    const transformer = new Transformer()
    // 关闭原始 HTML，避免不可信 Markdown 通过节点 HTML 注入可执行内容
    transformer.md.set({ html: false })
    return transformer
  })
  return transformerPromise
}

/** SVG 的 CSS 像素尺寸 → OneNote 的 point 尺寸（按版心宽度等比缩放）。 */
export function markmapDisplaySize(widthPx: number, heightPx: number): { width: number; height: number } {
  const naturalWidth = Math.max(1, widthPx) * MARKMAP_PX_TO_PT
  const naturalHeight = Math.max(1, heightPx) * MARKMAP_PX_TO_PT
  const scale = Math.min(1, MARKMAP_MAX_WIDTH_PT / naturalWidth)
  const round = (value: number) => Math.max(1, Math.round(value * scale * 10) / 10)
  return { width: round(naturalWidth), height: round(naturalHeight) }
}

interface SynchronousTransition {
  attr(name: string, value: unknown): SynchronousTransition
  style(name: string, value: unknown): SynchronousTransition
  remove(): SynchronousTransition
}

/**
 * 把 markmap 的 D3 过渡改成同步写入最终属性：
 * 静态导出不需要动画，也能避免隐藏 WebView2 中 rAF/过渡定时器被节流时位置停留在初始状态。
 */
function applyTransitionsSynchronously(mm: object): void {
  const target = mm as {
    transition: (selection: {
      attr(name: string, value: unknown): unknown
      style(name: string, value: unknown): unknown
      remove(): unknown
    }) => SynchronousTransition
  }
  target.transition = (selection) => {
    const chain: SynchronousTransition = {
      attr(name, value) {
        selection.attr(name, value)
        return chain
      },
      style(name, value) {
        selection.style(name, value)
        return chain
      },
      remove() {
        selection.remove()
        return chain
      },
    }
    return chain
  }
}

async function rasterizeMarkmapSvg(
  svgXml: string,
  naturalWidth: number,
  naturalHeight: number,
  display: { width: number; height: number },
): Promise<EmbeddedImage | null> {
  const image = new Image()
  await new Promise<void>((resolve, reject) => {
    const timer = window.setTimeout(() => reject(new Error('Markmap SVG 加载超时')), MARKMAP_IMAGE_TIMEOUT_MS)
    image.onload = () => {
      window.clearTimeout(timer)
      resolve()
    }
    image.onerror = () => {
      window.clearTimeout(timer)
      reject(new Error('Markmap SVG 加载失败'))
    }
    image.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(svgXml)}`
  })
  const maxSide = Math.max(naturalWidth, naturalHeight)
  const pixelScale = Math.max(0.05, Math.min(2, MARKMAP_MAX_CANVAS_SIDE / maxSide))
  const canvas = document.createElement('canvas')
  canvas.width = Math.max(1, Math.round(naturalWidth * pixelScale))
  canvas.height = Math.max(1, Math.round(naturalHeight * pixelScale))
  const context = canvas.getContext('2d')
  if (!context) return null
  context.drawImage(image, 0, 0, canvas.width, canvas.height)
  const data = canvas.toDataURL('image/png').split(',')[1]
  return data ? { format: 'png', data, width: display.width, height: display.height } : null
}

async function renderMarkmapCore(source: string): Promise<EmbeddedImage | null> {
  if (typeof document === 'undefined' || typeof window === 'undefined') return null

  const container = document.createElement('div')
  container.setAttribute('aria-hidden', 'true')
  container.style.cssText =
    'position:fixed;left:-100000px;top:0;width:1200px;height:800px;visibility:hidden;pointer-events:none;'
  const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg')
  svg.setAttribute('xmlns', 'http://www.w3.org/2000/svg')
  svg.style.width = '1200px'
  svg.style.height = '800px'
  container.appendChild(svg)
  document.body.appendChild(container)

  // 隐藏转换页可能节流 requestAnimationFrame；渲染期间改用定时器，避免 markmap 的布局等待卡住
  const previousRaf = window.requestAnimationFrame
  let patchedRaf = false
  let markmap: { destroy(): void } | null = null
  try {
    window.requestAnimationFrame = ((callback: FrameRequestCallback) =>
      window.setTimeout(() => callback(performance.now()), 0) as unknown as number) as typeof window.requestAnimationFrame
    patchedRaf = true

    const [{ Markmap }, transformer] = await Promise.all([import('markmap-view'), getTransformer()])
    const { root } = transformer.transform(source)
    if (!root || (!root.content && (!root.children || root.children.length === 0))) return null

    if (document.fonts?.ready) {
      await Promise.race([document.fonts.ready, new Promise<void>((resolve) => window.setTimeout(resolve, 1000))])
    }

    const mm = new Markmap(svg, {
      autoFit: false,
      duration: 0,
      embedGlobalCSS: true,
      initialExpandLevel: -1,
      maxWidth: MARKMAP_NODE_MAX_WIDTH_PX,
      nodeMinHeight: 16,
      paddingX: 8,
      spacingHorizontal: MARKMAP_SPACING_HORIZONTAL,
      spacingVertical: MARKMAP_SPACING_VERTICAL,
      pan: false,
      zoom: false,
      toggleRecursively: false,
      style: () => '.markmap{--markmap-font:400 15px/21px "Microsoft YaHei","Segoe UI",sans-serif;}',
    })
    applyTransitionsSynchronously(mm)
    markmap = mm
    await mm.setData(root)

    const rect = mm.state.rect
    const padding = MARKMAP_PADDING_PX
    const naturalWidth = Math.max(1, Math.ceil(rect.x2 - rect.x1 + padding * 2))
    const naturalHeight = Math.max(1, Math.ceil(rect.y2 - rect.y1 + padding * 2))
    svg.setAttribute('viewBox', `${rect.x1 - padding} ${rect.y1 - padding} ${naturalWidth} ${naturalHeight}`)
    svg.setAttribute('width', String(naturalWidth))
    svg.setAttribute('height', String(naturalHeight))
    svg.style.width = `${naturalWidth}px`
    svg.style.height = `${naturalHeight}px`

    const svgXml = new XMLSerializer().serializeToString(svg)
    mm.destroy()
    markmap = null
    const display = markmapDisplaySize(naturalWidth, naturalHeight)
    return await rasterizeMarkmapSvg(svgXml, naturalWidth, naturalHeight, display)
  } finally {
    if (markmap) {
      try {
        markmap.destroy()
      } catch {
        // 忽略清理异常
      }
    }
    container.remove()
    if (patchedRaf) window.requestAnimationFrame = previousRaf
  }
}

async function renderMarkmapWithTimeout(source: string): Promise<EmbeddedImage | null> {
  let timer: number | undefined
  try {
    return await Promise.race([
      renderMarkmapCore(source).catch(() => null),
      new Promise<null>((resolve) => {
        timer = window.setTimeout(() => resolve(null), MARKMAP_RENDER_TIMEOUT_MS)
      }),
    ])
  } finally {
    if (timer !== undefined) window.clearTimeout(timer)
  }
}

/** 渲染单个 Markmap；串行执行，避免共享的离屏 DOM 与 requestAnimationFrame 替换互相干扰。 */
export function renderMarkmap(source: string): Promise<EmbeddedImage | null> {
  if (typeof document === 'undefined' || typeof window === 'undefined' || typeof Image === 'undefined') {
    return Promise.resolve(null)
  }
  const result = renderQueue.then(() => renderMarkmapWithTimeout(source))
  renderQueue = result.then(
    () => undefined,
    () => undefined,
  )
  return result
}
