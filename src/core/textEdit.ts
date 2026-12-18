import { bodyStyle, DEFAULT_THEME } from './theme'

/**
 * OneNote 修改回写的基础文本工具：
 * - 从 `one:T` 的内联 HTML 中提取可见纯文本（OneNote 读回会把文本拆成多个带样式的 span，
 *   并保留 `&amp;` / `&lt;` 等实体）；
 * - 统一空白/换行用于比较“是否真的改过”；
 * - 把 OneNote 中编辑后的纯文本转义为安全的 Markdown 行内文本。
 */

const NAMED_ENTITIES: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: ' ',
  copy: '©',
  reg: '®',
  trade: '™',
  hellip: '…',
  mdash: '—',
  ndash: '–',
  middot: '·',
  bull: '•',
}

export function decodeHtmlEntities(text: string): string {
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|[a-zA-Z][a-zA-Z0-9]+);/g, (match, entity: string) => {
    if (entity[0] === '#') {
      const code = entity[1] === 'x' || entity[1] === 'X' ? Number.parseInt(entity.slice(2), 16) : Number.parseInt(entity.slice(1), 10)
      return Number.isFinite(code) ? String.fromCodePoint(code) : match
    }
    return NAMED_ENTITIES[entity.toLowerCase()] ?? match
  })
}

/** 从 OneNote 的 `one:T` 内联 HTML 提取可见纯文本（支持 `<br>` 与实体解码）。 */
export function extractTextFromOneNoteHtml(html: string): string {
  if (!html) return ''
  const text = html
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<\s*br\s*\/?\s*>/gi, '\n')
    .replace(/<one:Br\s*\/?>/gi, '\n')
    .replace(/<[^>]*>/g, '')
  return decodeHtmlEntities(text).replace(/\r\n?/g, '\n')
}

/** 源码模式还原的 OE 使用的内联样式（与 inPlace 的 createSourceOe 保持一致）。 */
export const SOURCE_LINE_STYLE = bodyStyle(DEFAULT_THEME).replace(/\s*\n\s*/g, ' ')

/**
 * 判断 OE 是否是插件还原出来的源码行（而不是用户在 OneNote 中新增的渲染内容）。
 * 新版本通过 `omk-raw-line` 标记；旧版本页面没有标记，退回比对源码模式的内联样式，
 * 并要求不带列表/标签/段距属性，避免把普通列表项误判为源码行。
 */
export function isSourceLineOe(oe: Element): boolean {
  for (const child of Array.from(oe.children)) {
    if (child.localName === 'Meta' && child.getAttribute('name') === 'omk-raw-line') return true
  }
  const style = oe.getAttribute('style')
  if (!style) return false
  const normalize = (value: string) => value.replace(/\s+/g, ' ').trim()
  if (normalize(style) !== normalize(SOURCE_LINE_STYLE)) return false
  if (oe.hasAttribute('spaceBefore') || oe.hasAttribute('spaceAfter') || oe.hasAttribute('spaceBetween')) return false
  return Array.from(oe.children).every((child) => child.localName === 'T' || child.localName === 'Meta')
}

/** 行内文本比较用的归一化：去掉公式占位的零宽字符并折叠换行/多余空白，避免误判。 */
export function normalizeInlineText(text: string): string {
  return text
    .replace(/​/g, '')
    .replace(/ /g, ' ')
    .replace(/\s+/g, ' ')
    .trim()
}

/** 代码行比较用的归一化：保留行首缩进，忽略行尾空白差异。 */
export function normalizeCodeLine(text: string): string {
  return text.replace(/ /g, ' ').replace(/\r\n?/g, '\n').replace(/\s+$/, '')
}

function escapeLine(line: string): string {
  let out = line.replace(/[\\`*_[\]<>~^$]/g, '\\$&')
  out = out.replace(/&(?=(?:#\d+|#x[0-9a-fA-F]+|[a-zA-Z][a-zA-Z0-9]+);)/g, '\\&')
  out = out.replace(/={2,}/g, (run) => run.replace(/=/g, '\\='))
  out = out.replace(/^(\s*)(#{1,6})(?=\s|$)/, '$1\\$2')
  out = out.replace(/^(\s*)([-+])/, '$1\\$2')
  out = out.replace(/^(\s*)=/, '$1\\=')
  out = out.replace(/^(\s*\d+)([.)])(?=\s)/, '$1\\$2')
  return out
}

/**
 * 把 OneNote 中编辑后的可见文本转义为普通 Markdown 行内文本，
 * 防止其中的 `*`、`_`、反引号、`<>`、`$`、`==` 等被再次解析成格式/语法。
 */
export function escapeMarkdownInlineText(text: string): string {
  return text.replace(/\r\n?/g, '\n').split('\n').map(escapeLine).join('\n')
}
