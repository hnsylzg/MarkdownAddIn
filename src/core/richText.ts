/**
 * P3 富文本修改回写：
 * 把 OneNote 读回的 `one:T` 内联 HTML（多个带 style 的 span / a / br）按语义样式解析成
 * Markdown 行内格式。仅用于已经确认文本发生变化、且源码没有不可逆语法（如 <kbd>）的块。
 */
import { DEFAULT_THEME, inlineCodeStyle } from './theme'
import { decodeHtmlEntities, escapeMarkdownInlineText } from './textEdit'

interface InlineFlags {
  bold: boolean
  italic: boolean
  strike: boolean
  underline: boolean
  mark: boolean
  sup: boolean
  sub: boolean
  code: boolean
}

function createFlags(): InlineFlags {
  return { bold: false, italic: false, strike: false, underline: false, mark: false, sup: false, sub: false, code: false }
}

function flagsEqual(a: InlineFlags, b: InlineFlags): boolean {
  return (
    a.bold === b.bold &&
    a.italic === b.italic &&
    a.strike === b.strike &&
    a.underline === b.underline &&
    a.mark === b.mark &&
    a.sup === b.sup &&
    a.sub === b.sub &&
    a.code === b.code
  )
}

interface RichRun {
  text: string
  flags: InlineFlags
  href?: string
  /** 直接输出的 Markdown 片段（例如从 MathML 隐藏源码恢复的行内公式）。 */
  literal?: string
}

interface Frame {
  tag: string
  style?: Record<string, string>
  href?: string
}

function parseStyleDeclarations(style: string): Record<string, string> {
  const result: Record<string, string> = {}
  for (const declaration of style.split(';')) {
    const colon = declaration.indexOf(':')
    if (colon < 0) continue
    const key = declaration.slice(0, colon).trim().toLowerCase()
    if (!key) continue
    result[key] = declaration.slice(colon + 1).trim().toLowerCase()
  }
  return result
}

function parseAttributes(tagText: string): Record<string, string> {
  const attrs: Record<string, string> = {}
  const body = tagText
    .replace(/^<\s*\/?\s*[a-zA-Z][\w:.-]*/, '')
    .replace(/\/?\s*>$/, '')
  const attrRe = /([a-zA-Z_:][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'>]+))/g
  let match: RegExpExecArray | null
  while ((match = attrRe.exec(body))) {
    const name = match[1]!.toLowerCase()
    attrs[name] = decodeHtmlEntities(match[2] ?? match[3] ?? match[4] ?? '')
  }
  return attrs
}

const CODE_STYLE = parseStyleDeclarations(inlineCodeStyle(DEFAULT_THEME))
const CODE_COLOR = (CODE_STYLE.color ?? '').toLowerCase().replace(/\s+/g, '')
const CODE_BACKGROUND = (CODE_STYLE.background ?? CODE_STYLE['background-color'] ?? '').toLowerCase().replace(/\s+/g, '')

function normalizeCssValue(value: string | undefined): string {
  return (value ?? '').toLowerCase().replace(/\s+/g, '')
}

function isInlineCodeStyle(style: Record<string, string>): boolean {
  const color = normalizeCssValue(style.color)
  const background = normalizeCssValue(style.background ?? style['background-color'])
  if (CODE_COLOR && CODE_BACKGROUND && color === CODE_COLOR && background === CODE_BACKGROUND) return true
  // OneNote 读回默认主题的行内代码样式时会保留颜色/背景（字体可能被 CJK 字体替换）
  if (color === '#c7254e' && background === '#f9f2f4') return true
  return /consolas|courier|monaco|menlo/i.test(style['font-family'] ?? '')
}

function flagsFromStyle(style: Record<string, string>, implicitBold: boolean): InlineFlags {
  const flags = createFlags()
  const weight = (style['font-weight'] ?? '').trim()
  if (!implicitBold && (weight === 'bold' || weight === 'bolder' || Number(weight) >= 600)) flags.bold = true
  const fontStyle = (style['font-style'] ?? '').toLowerCase()
  if (fontStyle.includes('italic') || fontStyle.includes('oblique')) flags.italic = true
  const decoration = `${style['text-decoration'] ?? ''} ${style['text-decoration-line'] ?? ''}`
  if (decoration.includes('line-through')) flags.strike = true
  if (decoration.includes('underline')) flags.underline = true
  const vertical = (style['vertical-align'] ?? '').toLowerCase()
  if (vertical.includes('super')) flags.sup = true
  if (vertical.includes('sub')) flags.sub = true
  flags.code = isInlineCodeStyle(style)
  const background = `${style['background'] ?? ''} ${style['background-color'] ?? ''} ${style['mso-highlight'] ?? ''}`
  if (!flags.code && (background.includes('yellow') || background.includes('#ffff00'))) flags.mark = true
  return flags
}

function tagDeclarations(tag: string): Record<string, string> | undefined {
  switch (tag) {
    case 'b':
    case 'strong':
      return { 'font-weight': 'bold' }
    case 'i':
    case 'em':
      return { 'font-style': 'italic' }
    case 's':
    case 'del':
    case 'strike':
      return { 'text-decoration': 'line-through' }
    case 'u':
      return { 'text-decoration': 'underline' }
    case 'mark':
      return { background: 'yellow' }
    case 'sup':
      return { 'vertical-align': 'super' }
    case 'sub':
      return { 'vertical-align': 'sub' }
    case 'code':
    case 'tt':
      return { 'font-family': 'consolas' }
    default:
      return undefined
  }
}

function inlineCode(text: string): string {
  const runs = text.match(/`+/g) ?? []
  const fenceLength = Math.max(1, ...runs.map((run) => run.length + 1))
  const fence = '`'.repeat(fenceLength)
  const needsPadding =
    text.startsWith('`') ||
    text.endsWith('`') ||
    (text.startsWith(' ') && text.endsWith(' ') && text.trim() !== '')
  const padding = needsPadding ? ' ' : ''
  return `${fence}${padding}${text}${padding}${fence}`
}

function linkDestination(href: string): string {
  const value = href.replace(/\r?\n/g, '')
  if (/[\s()<>]/.test(value)) {
    return `<${value.replace(/</g, '%3C').replace(/>/g, '%3E')}>`
  }
  return value
}

function hasAnyFormat(flags: InlineFlags): boolean {
  return (
    flags.bold ||
    flags.italic ||
    flags.strike ||
    flags.underline ||
    flags.mark ||
    flags.sup ||
    flags.sub ||
    flags.code
  )
}

function renderRun(run: RichRun): string {
  if (run.literal !== undefined) return run.literal
  const { text, flags, href } = run
  if (!text) return ''
  if (!hasAnyFormat(flags) && href === undefined) return escapeMarkdownInlineText(text)
  const leading = /^\s*/.exec(text)?.[0] ?? ''
  const rest = text.slice(leading.length)
  const trailing = /\s*$/.exec(rest)?.[0] ?? ''
  const core = rest.slice(0, rest.length - trailing.length)
  if (!core) return text
  let body = flags.code ? inlineCode(core) : escapeMarkdownInlineText(core)
  if (flags.strike) body = `~~${body}~~`
  if (flags.sup) body = `^${body}^`
  if (flags.sub) body = `~${body}~`
  if (flags.mark) body = `==${body}==`
  if (flags.underline) body = `<u>${body}</u>`
  if (flags.bold && flags.italic) body = `***${body}***`
  else if (flags.bold) body = `**${body}**`
  else if (flags.italic) body = `*${body}*`
  if (href !== undefined) body = `[${body}](${linkDestination(href)})`
  return `${leading}${body}${trailing}`
}

export interface RichConvertOptions {
  /** 标题/表头这类 QuickStyle 自带粗体的上下文，避免把隐含粗体反推成 `**`。 */
  implicitBold?: boolean
  /** 源码中的链接目标（按顺序），用于在 OneNote 改写相对/锚点链接时恢复原目标。 */
  sourceLinks?: string[]
  /** 源码中的行内公式（按顺序），用于恢复原公式定界符并保存隐藏 TeX。 */
  sourceMath?: Array<{ tex: string; markup: string }>
}

function decodeBase64Utf8(base64: string): string | null {
  try {
    const binary = atob(base64)
    const bytes = Uint8Array.from(binary, (char) => char.charCodeAt(0))
    return new TextDecoder().decode(bytes)
  } catch {
    return null
  }
}

function preserveSourceHref(sourceHref: string, actualHref: string): boolean {
  if (sourceHref === actualHref) return true
  // OneNote 会把 `#anchor` / 相对链接改写成 http:// 或绝对路径；纯文本编辑时应恢复源码目标
  return !/^[a-zA-Z][a-zA-Z0-9+.-]*:/.test(sourceHref.trim())
}

function findStandaloneOccurrence(text: string, needle: string, from: number): number {
  let index = text.indexOf(needle, from)
  while (index >= 0) {
    const before = index > 0 ? text[index - 1]! : ''
    const after = text[index + needle.length] ?? ''
    if (!/[A-Za-z0-9_]/.test(before) && !/[A-Za-z0-9_]/.test(after)) return index
    index = text.indexOf(needle, index + 1)
  }
  return -1
}

/** 恢复被 OneNote 丢弃的 `<kbd>` 标签；若原始 kbd 文本在转换结果中找不到（例如用户改了它），complete 为 false。 */
export function restoreKbdTags(
  markdown: string,
  kbdTexts: string[],
): { markdown: string; complete: boolean } {
  let result = ''
  let cursor = 0
  for (const text of kbdTexts) {
    if (!text) continue
    const needle = escapeMarkdownInlineText(text)
    const index = findStandaloneOccurrence(markdown, needle, cursor)
    if (index < 0) return { markdown, complete: false }
    result += markdown.slice(cursor, index) + `<kbd>${markdown.slice(index, index + needle.length)}</kbd>`
    cursor = index + needle.length
  }
  result += markdown.slice(cursor)
  return { markdown: result, complete: true }
}

/**
 * 把 OneNote `one:T` HTML 转成 Markdown 行内文本。
 * `implicitBold` 用于标题/表头这类 QuickStyle 自带粗体的上下文，避免把隐含粗体反推成 `**`。
 */
export function convertOneNoteRichHtmlToMarkdown(html: string, options: RichConvertOptions = {}): string {
  const implicitBold = options.implicitBold === true
  const sourceLinks = options.sourceLinks ?? []
  const sourceMath = options.sourceMath ?? []
  let linkIndex = 0
  let mathCursor = 0
  const frames: Frame[] = []
  const runs: RichRun[] = []
  const voidTags = new Set(['br', 'one:br', 'img', 'hr', 'input', 'meta'])
  const tokenRe = /<!--[\s\S]*?-->|<\/?[^>]+>|[^<]+/g

  const pickMathSource = (tex: string): { tex: string; markup: string } | undefined => {
    for (let index = mathCursor; index < sourceMath.length; index++) {
      if (sourceMath[index]!.tex === tex) {
        mathCursor = index + 1
        return sourceMath[index]
      }
    }
    return sourceMath.find((entry) => entry.tex === tex)
  }

  const effectiveStyle = (): Record<string, string> => {
    const merged: Record<string, string> = {}
    for (const frame of frames) if (frame.style) Object.assign(merged, frame.style)
    return merged
  }
  const currentHref = (): string | undefined => {
    for (let index = frames.length - 1; index >= 0; index--) {
      if (frames[index]!.href !== undefined) return frames[index]!.href
    }
    return undefined
  }
  const appendRun = (text: string, style: Record<string, string>, href: string | undefined) => {
    const clean = text.replace(/​/g, '')
    if (!clean) return
    const flags = flagsFromStyle(style, implicitBold)
    const last = runs[runs.length - 1]
    if (last && last.literal === undefined && last.href === href && flagsEqual(last.flags, flags)) {
      last.text += clean
      return
    }
    runs.push({ text: clean, flags, href })
  }

  let match: RegExpExecArray | null
  while ((match = tokenRe.exec(html))) {
    const token = match[0]
    if (token.startsWith('<!--')) {
      // OneNote 会把数学公式包在条件注释里，同时保留 MathML 隐藏的 base64 TeX 源码
      const mathComment = /^<!--\[if mathML\]>([\s\S]*?)<!\[endif\]-->$/i.exec(token)
      if (mathComment) {
        const hidden = /<mtext>\$\$([A-Za-z0-9+/=]+)<\/mtext>/.exec(mathComment[1] ?? '')
        if (hidden) {
          const tex = decodeBase64Utf8(hidden[1]!)
          if (tex !== null) {
            const source = pickMathSource(tex)
            const markup = source?.markup ?? '$'
            runs.push({
              text: '',
              flags: createFlags(),
              literal: `${markup}${source?.tex ?? tex}${markup}`,
            })
          }
        }
      }
      continue
    }
    if (!token.startsWith('<')) {
      appendRun(decodeHtmlEntities(token).replace(/\r\n?/g, '\n'), effectiveStyle(), currentHref())
      continue
    }
    const closing = /^<\s*\//.test(token)
    const tagMatch = /^<\s*\/?\s*([a-zA-Z][\w:.-]*)/.exec(token)
    if (!tagMatch) continue
    const tag = tagMatch[1]!.toLowerCase()
    if (closing) {
      for (let index = frames.length - 1; index >= 0; index--) {
        if (frames[index]!.tag === tag) {
          frames.splice(index)
          break
        }
      }
      continue
    }
    if (tag === 'br' || tag === 'one:br') {
      appendRun('\n', {}, undefined)
      continue
    }
    if (voidTags.has(tag) || /\/\s*>$/.test(token)) continue
    const attrs = parseAttributes(token)
    const style = attrs.style ? parseStyleDeclarations(attrs.style) : {}
    const declared = tagDeclarations(tag)
    if (declared) Object.assign(style, declared)
    let href: string | undefined
    if (tag === 'a') {
      const actualHref = attrs.href
      const sourceHref = sourceLinks[linkIndex++]
      href = actualHref
      if (sourceHref !== undefined && (actualHref === undefined || preserveSourceHref(sourceHref, actualHref))) {
        href = sourceHref
      }
    }
    frames.push({
      tag,
      style: Object.keys(style).length > 0 ? style : undefined,
      href,
    })
  }

  return runs
    .map(renderRun)
    .join('')
    .replace(/^\s+|\s+$/g, '')
}
