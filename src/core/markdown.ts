import MarkdownIt from 'markdown-it'
import type { StateBlock, StateInline, Token } from 'markdown-it'
import { createHighlighterCore, type HighlighterCore } from 'shiki/core'
import { createJavaScriptRegexEngine } from 'shiki/engine/javascript'
import githubDark from 'shiki/themes/github-dark.mjs'
import {
  codeFallbackStyle,
  DEFAULT_THEME,
  htmlMarkStyle,
  inlineCodeStyle,
  inlineTtStyle,
  markStyle,
  mathPadStyle,
  type MarkdownAddInTheme,
} from './theme'
import bash from 'shiki/langs/bash.mjs'
import bat from 'shiki/langs/bat.mjs'
import c from 'shiki/langs/c.mjs'
import cmake from 'shiki/langs/cmake.mjs'
import cpp from 'shiki/langs/cpp.mjs'
import csharp from 'shiki/langs/csharp.mjs'
import css from 'shiki/langs/css.mjs'
import dart from 'shiki/langs/dart.mjs'
import diff from 'shiki/langs/diff.mjs'
import dockerfile from 'shiki/langs/dockerfile.mjs'
import go from 'shiki/langs/go.mjs'
import graphql from 'shiki/langs/graphql.mjs'
import groovy from 'shiki/langs/groovy.mjs'
import htmlLang from 'shiki/langs/html.mjs'
import ini from 'shiki/langs/ini.mjs'
import java from 'shiki/langs/java.mjs'
import javascript from 'shiki/langs/javascript.mjs'
import json from 'shiki/langs/json.mjs'
import jsx from 'shiki/langs/jsx.mjs'
import kotlin from 'shiki/langs/kotlin.mjs'
import latex from 'shiki/langs/latex.mjs'
import lua from 'shiki/langs/lua.mjs'
import makefile from 'shiki/langs/makefile.mjs'
import markdownLang from 'shiki/langs/markdown.mjs'
import nginx from 'shiki/langs/nginx.mjs'
import objectiveC from 'shiki/langs/objective-c.mjs'
import perl from 'shiki/langs/perl.mjs'
import php from 'shiki/langs/php.mjs'
import powershell from 'shiki/langs/powershell.mjs'
import protobuf from 'shiki/langs/protobuf.mjs'
import python from 'shiki/langs/python.mjs'
import r from 'shiki/langs/r.mjs'
import ruby from 'shiki/langs/ruby.mjs'
import rust from 'shiki/langs/rust.mjs'
import scala from 'shiki/langs/scala.mjs'
import sql from 'shiki/langs/sql.mjs'
import svelte from 'shiki/langs/svelte.mjs'
import swift from 'shiki/langs/swift.mjs'
import toml from 'shiki/langs/toml.mjs'
import tsx from 'shiki/langs/tsx.mjs'
import typescript from 'shiki/langs/typescript.mjs'
import vue from 'shiki/langs/vue.mjs'
import xmlLang from 'shiki/langs/xml.mjs'
import yaml from 'shiki/langs/yaml.mjs'
import { mathjax } from 'mathjax-full/js/mathjax.js'
import { TeX } from 'mathjax-full/js/input/tex.js'
import { SerializedMmlVisitor } from 'mathjax-full/js/core/MmlTree/SerializedMmlVisitor.js'
import { liteAdaptor } from 'mathjax-full/js/adaptors/liteAdaptor.js'
import { RegisterHTMLHandler } from 'mathjax-full/js/handlers/html.js'
import 'mathjax-full/js/input/tex/base/BaseConfiguration.js'
import 'mathjax-full/js/input/tex/ams/AmsConfiguration.js'
import 'mathjax-full/js/input/tex/newcommand/NewcommandConfiguration.js'
import 'mathjax-full/js/input/tex/noundefined/NoUndefinedConfiguration.js'
import 'mathjax-full/js/input/tex/configmacros/ConfigMacrosConfiguration.js'
import 'mathjax-full/js/input/tex/mathtools/MathtoolsConfiguration.js'
import 'mathjax-full/js/input/tex/boldsymbol/BoldsymbolConfiguration.js'
import 'mathjax-full/js/input/tex/braket/BraketConfiguration.js'
import 'mathjax-full/js/input/tex/cancel/CancelConfiguration.js'
import 'mathjax-full/js/input/tex/cases/CasesConfiguration.js'
import 'mathjax-full/js/input/tex/color/ColorConfiguration.js'
import 'mathjax-full/js/input/tex/enclose/EncloseConfiguration.js'
import 'mathjax-full/js/input/tex/extpfeil/ExtpfeilConfiguration.js'
import 'mathjax-full/js/input/tex/gensymb/GensymbConfiguration.js'
import 'mathjax-full/js/input/tex/mhchem/MhchemConfiguration.js'
import 'mathjax-full/js/input/tex/physics/PhysicsConfiguration.js'
import 'mathjax-full/js/input/tex/textcomp/TextcompConfiguration.js'
import 'mathjax-full/js/input/tex/textmacros/TextMacrosConfiguration.js'
import 'mathjax-full/js/input/tex/unicode/UnicodeConfiguration.js'
import 'mathjax-full/js/input/tex/verb/VerbConfiguration.js'
import type { MmlNode } from 'mathjax-full/js/core/MmlTree/MmlNode.js'
import type { BlockquoteContent, Inline, ListItem, ListItemBlock, MdNode, TocEntry } from './types'

export const INLINE_CODE_STYLE = inlineCodeStyle(DEFAULT_THEME)
export const INLINE_TT_STYLE = inlineTtStyle(DEFAULT_THEME)

/** 行内 HTML 标签映射为 OneNote 支持的 CSS 样式；`kbd` 与 OneMark 一样只保留内部文本。 */
function htmlTagStyles(theme: MarkdownAddInTheme): Record<string, string> {
  return {
    u: theme.inline.underline,
    s: theme.inline.strikethrough,
    del: theme.inline.strikethrough,
    strike: theme.inline.strikethrough,
    b: theme.inline.strong,
    strong: theme.inline.strong,
    i: theme.inline.em,
    em: theme.inline.em,
    mark: htmlMarkStyle(theme),
    sup: theme.inline.superscript,
    sub: theme.inline.subscript,
    code: inlineCodeStyle(theme),
    kbd: theme.inline.kbd,
    tt: inlineTtStyle(theme),
  }
}
const HTML_TAG_RE = /^<\s*(\/?)\s*([a-zA-Z][a-zA-Z0-9-]*)\b[^>]*>$/

/** 读取 HTML 标签上的指定属性值（支持双引号、单引号和裸值）。 */
function parseHtmlAttr(tagOrAttrs: string, name: string): string | undefined {
  const match = new RegExp(`\\b${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+))`, 'i').exec(tagOrAttrs)
  return match ? (match[1] ?? match[2] ?? match[3] ?? '') : undefined
}

/** 解析 HTML 尺寸属性：只接受数字或 px，百分比等无法换算的值忽略。 */
function parseHtmlPixels(value: string | undefined): number | undefined {
  if (!value) return undefined
  const match = /^\s*(\d+(?:\.\d+)?)\s*(?:px)?\s*$/i.exec(value)
  if (!match) return undefined
  const pixels = Number.parseFloat(match[1] ?? '')
  return Number.isFinite(pixels) && pixels > 0 ? pixels : undefined
}

/** 从 style 属性中读取 width/height 的 px 值。 */
function parseHtmlStylePixels(style: string | undefined, name: string): number | undefined {
  if (!style) return undefined
  const match = new RegExp(`(?:^|;)\\s*${name}\\s*:\\s*([^;]+)`, 'i').exec(style)
  return parseHtmlPixels(match?.[1])
}

const HTML_COLOR_VALUE_RE =
  /^(?:#[0-9a-fA-F]{3,8}|[a-zA-Z]{3,20}|rgba?\(\s*\d{1,3}\s*,\s*\d{1,3}\s*,\s*\d{1,3}\s*(?:,\s*(?:0|1|0?\.\d+)\s*)?\))$/

/**
 * HTML style 属性 → OneNote 支持的内联 CSS 子集。
 * 只映射能可靠写入 `one:T` 的属性；含 url()/expression() 等危险或 OneNote 不支持的声明一律丢弃。
 */
function sanitizeInlineHtmlStyle(raw: string): string {
  const props = new Map<string, string>()
  for (const declaration of raw.split(';')) {
    const colon = declaration.indexOf(':')
    if (colon < 0) continue
    const name = declaration.slice(0, colon).trim().toLowerCase()
    const value = declaration.slice(colon + 1).trim()
    if (!value) continue
    if (name === 'color' && HTML_COLOR_VALUE_RE.test(value)) {
      props.set('color', value)
    } else if ((name === 'background-color' || name === 'background') && HTML_COLOR_VALUE_RE.test(value)) {
      props.set('background', value)
    } else if (name === 'font-weight') {
      const weight = /^(bold|bolder|normal|lighter|[1-9]00)$/i.exec(value)?.[1]?.toLowerCase()
      if (!weight) continue
      const numeric = Number.parseInt(weight, 10)
      if (weight === 'bold' || weight === 'bolder' || (Number.isFinite(numeric) && numeric >= 600)) {
        props.set('font-weight', 'bold')
      }
    } else if (name === 'font-style') {
      if (/^(italic|oblique)$/i.test(value)) props.set('font-style', 'italic')
    } else if (name === 'text-decoration' || name === 'text-decoration-line') {
      const tokens = value
        .toLowerCase()
        .split(/\s+/)
        .filter((token) => token === 'underline' || token === 'line-through')
      if (tokens.length) props.set('text-decoration', tokens.join(' '))
    } else if (name === 'vertical-align') {
      const align = value.toLowerCase()
      if (align === 'super' || align === 'sub') props.set('vertical-align', align)
    }
  }
  return [...props].map(([name, value]) => `${name}:${value}`).join(';')
}

const HTML_ENTITY_MAP: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: '\u00a0',
}

/** 解码 HTML 实体（用于 `<pre>` 代码文本）。 */
function decodeHtmlEntities(text: string): string {
  return text.replace(/&(#x[0-9a-f]+|#\d+|[a-z][a-z0-9]+);/gi, (match, entity: string) => {
    if (entity[0] === '#') {
      const code =
        entity[1] === 'x' || entity[1] === 'X'
          ? Number.parseInt(entity.slice(2), 16)
          : Number.parseInt(entity.slice(1), 10)
      return Number.isFinite(code) ? String.fromCodePoint(code) : match
    }
    return HTML_ENTITY_MAP[entity.toLowerCase()] ?? match
  })
}

interface HtmlTagToken {
  type: 'open' | 'close' | 'text'
  tag: string
  text: string
}

function scanHtmlTokens(html: string): HtmlTagToken[] {
  const tokens: HtmlTagToken[] = []
  const tagRe = /<(\/?)\s*([a-zA-Z][a-zA-Z0-9-]*)\b[^>]*>/g
  let last = 0
  let match: RegExpExecArray | null
  while ((match = tagRe.exec(html))) {
    if (match.index > last) tokens.push({ type: 'text', tag: '', text: html.slice(last, match.index) })
    tokens.push({ type: match[1] === '/' ? 'close' : 'open', tag: match[2]!.toLowerCase(), text: match[0] })
    last = tagRe.lastIndex
  }
  if (last < html.length) tokens.push({ type: 'text', tag: '', text: html.slice(last) })
  return tokens
}

/** 从 `fromIndex` 之后查找与已打开标签配对的关闭标签起点（支持同名嵌套）。 */
function findBalancedHtmlClose(html: string, tag: string, fromIndex: number): number | null {
  const re = new RegExp(`<\\s*(\\/?)\\s*${tag}\\b[^>]*>`, 'gi')
  re.lastIndex = fromIndex
  let depth = 1
  let match: RegExpExecArray | null
  while ((match = re.exec(html))) {
    if (match[1] === '/') {
      depth--
      if (depth === 0) return match.index
    } else {
      depth++
    }
  }
  return null
}

/** 把 `<ul>/<ol>` 内部的 token 流解析为列表项（递归处理 `<li>` 内的嵌套列表）。 */
async function parseHtmlListTokens(
  tokens: HtmlTagToken[],
  ordered: boolean,
  theme: MarkdownAddInTheme,
): Promise<ListItem[]> {
  const items: ListItem[] = []
  let i = 0
  while (i < tokens.length) {
    const token = tokens[i]!
    if (!(token.type === 'open' && token.tag === 'li')) {
      i++
      continue
    }
    i++
    const parts: string[] = []
    const subItems: ListItem[] = []
    while (i < tokens.length) {
      const t = tokens[i]!
      if (t.type === 'close' && t.tag === 'li') {
        i++
        break
      }
      if (t.type === 'open' && (t.tag === 'ul' || t.tag === 'ol')) {
        const nestedTag = t.tag
        let depth = 1
        let j = i + 1
        while (j < tokens.length) {
          const nt = tokens[j]!
          if (nt.type === 'open' && nt.tag === nestedTag) depth++
          else if (nt.type === 'close' && nt.tag === nestedTag) {
            depth--
            if (depth === 0) break
          }
          j++
        }
        const nestedItems = await parseHtmlListTokens(
          tokens.slice(i + 1, Math.min(j, tokens.length)),
          nestedTag === 'ol',
          theme,
        )
        subItems.push(...nestedItems)
        i = Math.min(j + 1, tokens.length)
        continue
      }
      parts.push(t.text)
      i++
    }
    const source = parts.join('').trim()
    const html = await renderInline(markdownInline(source), theme)
    const item: ListItem = { source, html, ordered }
    if (subItems.length > 0) item.blocks = subItems.map((sub) => ({ kind: 'subitem' as const, item: sub }))
    items.push(item)
  }
  return items
}

/** 解析简单 HTML 表格（`tr`/`th`/`td`），不足的列补空单元格。 */
async function parseHtmlTableRows(inner: string, theme: MarkdownAddInTheme): Promise<Inline[][]> {
  const rows: Inline[][] = []
  const rowRe = /<tr\b[^>]*>([\s\S]*?)<\/tr\s*>/gi
  let rowMatch: RegExpExecArray | null
  while ((rowMatch = rowRe.exec(inner))) {
    const cells: Inline[] = []
    const cellRe = /<(th|td)\b[^>]*>([\s\S]*?)<\/\1\s*>/gi
    let cellMatch: RegExpExecArray | null
    while ((cellMatch = cellRe.exec(rowMatch[1] ?? ''))) {
      const source = (cellMatch[2] ?? '').trim()
      cells.push({ source, html: await renderInline(markdownInline(source), theme) })
    }
    if (cells.length > 0) rows.push(cells)
  }
  if (rows.length === 0) return rows
  const columns = Math.max(...rows.map((row) => row.length))
  return rows.map((row) => {
    if (row.length >= columns) return row
    return [...row, ...Array.from({ length: columns - row.length }, () => ({ source: '', html: '' }))]
  })
}

function superscriptRule(state: StateInline, silent: boolean): boolean {
  const start = state.pos
  if (state.src.charCodeAt(start) !== 0x5e /* ^ */) return false
  // 脚注引用 [^1] 中被方括号包裹的 ^ 不是上标起始符
  if (start > 0 && state.src.charCodeAt(start - 1) === 0x5b /* [ */) return false
  const max = state.posMax
  // ^{...} 形式（花括号内可含空格，支持中文上下标）
  if (state.src.charCodeAt(start + 1) === 0x7b /* { */) {
    let close = start + 2
    while (close < max && state.src.charCodeAt(close) !== 0x0a && state.src.charCodeAt(close) !== 0x7d /* } */) close++
    if (close >= max || state.src.charCodeAt(close) !== 0x7d || close === start + 2) return false
    if (silent) {
      state.pos = close + 1
      return true
    }
    state.push('sup_open', 'sup', 1)
    state.pos = start + 2
    state.posMax = close
    state.md.inline.tokenize(state)
    state.pos = close + 1
    state.posMax = max
    state.push('sup_close', 'sup', -1)
    return true
  }
  let pos = start + 1
  if (pos >= max) return false
  while (pos < max) {
    const ch = state.src.charCodeAt(pos)
    if (ch === 0x20 || ch === 0x09 || ch === 0x0a) return false
    if (ch === 0x5e) break
    pos++
  }
  if (pos === start + 1 || pos >= max) return false
  if (silent) {
    state.pos = pos + 1
    return true
  }
  state.push('sup_open', 'sup', 1)
  state.pos = start + 1
  state.posMax = pos
  state.md.inline.tokenize(state)
  state.pos = pos + 1
  state.posMax = max
  state.push('sup_close', 'sup', -1)
  return true
}

function subscriptRule(state: StateInline, silent: boolean): boolean {
  const start = state.pos
  const marker = state.src.charCodeAt(start)
  const max = state.posMax
  // _{...} 形式（花括号内可含空格，支持中文下标）
  if (marker === 0x5f /* _ */ && state.src.charCodeAt(start + 1) === 0x7b /* { */) {
    let close = start + 2
    while (close < max && state.src.charCodeAt(close) !== 0x0a && state.src.charCodeAt(close) !== 0x7d /* } */) close++
    if (close >= max || state.src.charCodeAt(close) !== 0x7d || close === start + 2) return false
    if (silent) {
      state.pos = close + 1
      return true
    }
    state.push('sub_open', 'sub', 1)
    state.pos = start + 2
    state.posMax = close
    state.md.inline.tokenize(state)
    state.pos = close + 1
    state.posMax = max
    state.push('sub_close', 'sub', -1)
    return true
  }
  if (marker !== 0x7e /* ~ */) return false
  if (state.src.charCodeAt(start + 1) === 0x7e) return false // ~~ 交给删除线规则
  let pos = start + 1
  if (pos >= max) return false
  while (pos < max) {
    const ch = state.src.charCodeAt(pos)
    if (ch === 0x20 || ch === 0x09 || ch === 0x0a) return false
    if (ch === 0x7e) break
    pos++
  }
  if (pos === start + 1 || pos >= max) return false
  if (silent) {
    state.pos = pos + 1
    return true
  }
  state.push('sub_open', 'sub', 1)
  state.pos = start + 1
  state.posMax = pos
  state.md.inline.tokenize(state)
  state.pos = pos + 1
  state.posMax = max
  state.push('sub_close', 'sub', -1)
  return true
}

function markRule(state: StateInline, silent: boolean): boolean {
  const start = state.pos
  if (state.src.charCodeAt(start) !== 0x3d /* = */ || state.src.charCodeAt(start + 1) !== 0x3d) return false
  const max = state.posMax
  let pos = start + 2
  while (pos < max - 1) {
    const ch = state.src.charCodeAt(pos)
    if (ch === 0x5c /* \ */) {
      pos += 2
      continue
    }
    if (ch === 0x3d && state.src.charCodeAt(pos + 1) === 0x3d) {
      if (pos === start + 2) return false
      if (silent) {
        state.pos = pos + 2
        return true
      }
      state.push('mark_open', 'mark', 1)
      state.pos = start + 2
      state.posMax = pos
      state.md.inline.tokenize(state)
      state.pos = pos + 2
      state.posMax = max
      state.push('mark_close', 'mark', -1)
      return true
    }
    pos++
  }
  return false
}

function mathInlineRule(state: StateInline, silent: boolean): boolean {
  const start = state.pos
  if (state.src.charCodeAt(start) !== 0x24 /* $ */) return false
  const max = state.posMax
  const display = state.src.charCodeAt(start + 1) === 0x24
  const delimiterLength = display ? 2 : 1
  let pos = start + delimiterLength
  if (pos >= max) return false
  let firstContentPos = pos
  while (firstContentPos < max) {
    const code = state.src.charCodeAt(firstContentPos)
    if (code !== 0x20 && code !== 0x09) break
    firstContentPos++
  }
  const firstContent = state.src.charCodeAt(firstContentPos)
  const opensWithDigit = firstContent >= 0x30 && firstContent <= 0x39
  let close = -1
  while (pos < max) {
    const ch = state.src.charCodeAt(pos)
    if (ch === 0x5c /* \ */) {
      pos += 2
      continue
    }
    if (ch === 0x24 /* $ */) {
      if (display) {
        if (state.src.charCodeAt(pos + 1) === 0x24) {
          close = pos
          break
        }
      } else if (state.src.charCodeAt(pos + 1) !== 0x24) {
        const next = state.src.charCodeAt(pos + 1)
        const afterNext = state.src.charCodeAt(pos + 2)
        const nextStartsNumber =
          (next >= 0x30 && next <= 0x39) ||
          ((next === 0x2e /* . */ || next === 0x2c /* , */) && afterNext >= 0x30 && afterNext <= 0x39)
        // 仅对 `$5 ... $10` / `$5 ... $.50` 这类以数字开头的金额写法保留
        // “结束 $ 后不能紧跟数字（或小数）”的限制；
        // 正常公式（如 $E=mc^2$5）后面紧邻文字/数字时仍应能识别公式。
        if (!nextStartsNumber || !opensWithDigit) {
          close = pos
          break
        }
      }
    }
    if (!display && ch === 0x0a) return false
    pos++
  }
  if (close < 0) return false
  const content = state.src.slice(start + delimiterLength, close)
  if (content.trim().length === 0) return false
  if (silent) {
    state.pos = close + delimiterLength
    return true
  }
  const token = state.push(display ? 'math_inline_display' : 'math_inline', 'math', 0)
  token.content = content
  token.markup = display ? '$$' : '$'
  state.pos = close + delimiterLength
  return true
}

function stripFootnoteIndent(raw: string): string {
  let removed = 0
  let offset = 0
  while (offset < raw.length && removed < 4) {
    const ch = raw[offset]
    if (ch === ' ') {
      removed++
      offset++
    } else if (ch === '\t') {
      removed += 4 - (removed % 4)
      offset++
    } else break
  }
  return raw.slice(offset)
}

/**
 * 脚注定义 `[^1]: 文本` 与 markdown-it 的链接引用定义语法冲突。
 * 在 reference 规则之前接管它，按普通段落输出；markdown-it 已经处理过列表/引用嵌套上下文，
 * 因此缩进列表、引用块等位置都能正确识别，也不会进入代码围栏/缩进代码块。
 * 支持多段脚注：空行后缩进 >=4 空格的续段按标准 Markdown 块解析（段落、列表等），
 * 原始缩进源码通过 token.map 保留，还原时与输入一致。
 */
function footnoteDefinitionRule(state: StateBlock, startLine: number, endLine: number, silent: boolean): boolean {
  if (state.sCount[startLine]! - state.blkIndent >= 4) return false
  const pos = state.bMarks[startLine]! + state.tShift[startLine]!
  const line = state.src.slice(pos, state.eMarks[startLine])
  if (!/^\[\^[^\]\n]+\]:/.test(line)) return false
  if (silent) return true

  const terminatorRules = state.md.block.ruler.getRules('paragraph')
  const oldParentType = state.parentType
  state.parentType = 'paragraph'
  let nextLine = startLine + 1
  let firstEnd = -1
  let continuationStart = -1
  while (nextLine < endLine) {
    if (state.isEmpty(nextLine)) {
      // 多段脚注：空行后仍缩进 >=4 空格的内容属于脚注续段，否则脚注定义到此结束
      let probe = nextLine + 1
      while (probe < endLine && state.isEmpty(probe)) probe++
      if (probe >= endLine || state.sCount[probe]! - state.blkIndent < 4) break
      if (continuationStart < 0) {
        firstEnd = nextLine
        continuationStart = probe
      }
      nextLine = probe
      continue
    }
    if (state.sCount[nextLine]! - state.blkIndent > 3) {
      nextLine++
      continue
    }
    if (state.sCount[nextLine]! < 0) {
      nextLine++
      continue
    }
    let terminate = false
    for (const rule of terminatorRules) {
      if (rule(state, nextLine, endLine, true)) {
        terminate = true
        break
      }
    }
    if (terminate) break
    nextLine++
  }
  state.parentType = oldParentType
  if (firstEnd < 0) firstEnd = nextLine
  state.line = nextLine

  // 第一段：保留 `[^id]:` 前缀，展示内容去掉无空行续行的 4 空格缩进
  const firstLines = state.getLines(startLine, firstEnd, state.blkIndent, false).split('\n')
  const firstContent = firstLines
    .map((raw, index) => (index === 0 ? raw : stripFootnoteIndent(raw)))
    .join('\n')
    .trim()
  const tokenOpen = state.push('paragraph_open', 'p', 1)
  tokenOpen.map = [startLine, firstEnd]
  tokenOpen.meta = { footnoteDefinition: true }
  const tokenInline = state.push('inline', '', 0)
  tokenInline.content = firstContent
  tokenInline.map = [startLine, firstEnd]
  tokenInline.children = []
  state.push('paragraph_close', 'p', -1)

  // 续段：去掉脚注续段缩进后按标准 Markdown 块解析，并把 token.map 映射回原始行号
  if (continuationStart >= 0 && continuationStart < nextLine) {
    const continuationMarkdown = state
      .getLines(continuationStart, nextLine, state.blkIndent, false)
      .split('\n')
      .map(stripFootnoteIndent)
      .join('\n')
    const nestedTokens: Token[] = []
    state.md.block.parse(continuationMarkdown, state.md, state.env, nestedTokens)
    for (const nested of nestedTokens) {
      if (nested.map) nested.map = [nested.map[0] + continuationStart, nested.map[1] + continuationStart]
      if (nested.level === 0) {
        const meta = nested.meta && typeof nested.meta === 'object' ? nested.meta : {}
        nested.meta = { ...meta, footnoteContinuation: true }
      }
      state.tokens.push(nested)
    }
  }
  return true
}

function createMarkdownIt() {
  const md = new MarkdownIt({ html: true, linkify: true })
  md.block.ruler.before('reference', 'footnote_definition', footnoteDefinitionRule)
  md.inline.ruler.before('emphasis', 'math_inline', mathInlineRule)
  md.inline.ruler.before('emphasis', 'sup', superscriptRule)
  md.inline.ruler.before('emphasis', 'sub', subscriptRule)
  md.inline.ruler.before('emphasis', 'mark', markRule)
  return md
}

const ALIASES: Record<string, string> = {
  js: 'javascript',
  mjs: 'javascript',
  ts: 'typescript',
  sh: 'bash',
  shell: 'bash',
  yml: 'yaml',
  md: 'markdown',
  'c++': 'cpp',
  golang: 'go',
}

let highlighterPromise: Promise<HighlighterCore> | null = null

function getHighlighter(): Promise<HighlighterCore> {
  highlighterPromise ??= createHighlighterCore({
    engine: createJavaScriptRegexEngine(),
    themes: [githubDark],
    langs: [
      bash,
      bat,
      c,
      cmake,
      cpp,
      csharp,
      css,
      dart,
      diff,
      dockerfile,
      go,
      graphql,
      groovy,
      htmlLang,
      ini,
      java,
      javascript,
      json,
      jsx,
      kotlin,
      latex,
      lua,
      makefile,
      markdownLang,
      nginx,
      objectiveC,
      perl,
      php,
      powershell,
      protobuf,
      python,
      r,
      ruby,
      rust,
      scala,
      sql,
      svelte,
      swift,
      toml,
      tsx,
      typescript,
      vue,
      xmlLang,
      yaml,
    ],
  })
  return highlighterPromise
}

export function escapeHtml(text: string): string {
  return text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

/** 把 TeX 源码按 sample 的约定编码为 `<mtext>$$<base64></mtext>`（base64 内容不含 `$` 分隔符）。 */
export function mathSourceTag(tex: string): string {
  const bytes = new TextEncoder().encode(tex)
  let binary = ''
  for (const byte of bytes) binary += String.fromCharCode(byte)
  return `$$${btoa(binary)}`
}

const mjAdaptor = liteAdaptor()
RegisterHTMLHandler(mjAdaptor)
const mjTex = new TeX({
  packages: [
    'base',
    'ams',
    'newcommand',
    'noundefined',
    'configmacros',
    'mathtools',
    'boldsymbol',
    'braket',
    'cancel',
    'cases',
    'color',
    'enclose',
    'extpfeil',
    'gensymb',
    'mhchem',
    'physics',
    'textcomp',
    'textmacros',
    'unicode',
    'verb',
  ],
})
const mjDoc = mathjax.document('', { InputJax: mjTex })
const mjVisitor = new SerializedMmlVisitor()

function renderMathMl(tex: string, display: boolean): string {
  const node = mjDoc.convert(tex, { display }) as MmlNode
  return mjVisitor
    .visitTree(node)
    .replace(/\sdata-mjx-[a-z-]+="[^"]*"/g, '')
    .replace(/>\s*\n\s*</g, '><')
    .trim()
}

/**
 * 生成 OneNote 公式片段：条件注释内的 MathML，并在开头隐藏 TeX 源码。
 * 形如 sample 中的 `<!--[if mathML]><math ...>...<![endif]-->`。
 */
export function mathFragment(tex: string, display: boolean, theme: MarkdownAddInTheme = DEFAULT_THEME): string {
  const padStyle = mathPadStyle(theme)
  const pad = padStyle ? `<span style="${padStyle}">\u200B</span>` : `<span>\u200B</span>`
  let math: string
  try {
    math = renderMathMl(tex, display)
  } catch {
    math = `<math xmlns="http://www.w3.org/1998/Math/MathML"><mtext>${escapeHtml(tex)}</mtext></math>`
  }
  // 对齐 sample 的根节点写法：只保留 xmlns，去掉引擎附带的 display 等外层属性
  const withSource = math.replace(
    /^<math\b[^>]*>/,
    () =>
      `<math xmlns="http://www.w3.org/1998/Math/MathML"><mphantom><mpadded height="0" width="0"><mtext>${mathSourceTag(tex)}</mtext></mpadded></mphantom>`,
  )
  return `${pad}<!--[if mathML]>${withSource}<![endif]-->${pad}`
}

function mergeStyles(stack: string[]): string {
  const parts = new Set<string>()
  for (const entry of stack) for (const part of entry.split(';')) if (part) parts.add(part)
  return [...parts].join(';')
}

function renderText(text: string, stack: string[]): string {
  const style = mergeStyles(stack)
  const content = escapeHtml(text)
  return style ? `<span style="${style}">${content}</span>` : content
}

/** 把 markdown-it 的行内 token 渲染为带内联样式的 HTML 片段（对应 `one:T` 的 CDATA 内容）。 */
export async function renderInline(token: Token, theme: MarkdownAddInTheme = DEFAULT_THEME): Promise<string> {
  const tagStyles = htmlTagStyles(theme)
  const stack: string[] = []
  const openTags: string[] = []
  let href: string | null = null
  let out = ''
  for (const child of token.children ?? []) {
    switch (child.type) {
      case 'strong_open':
        stack.push(theme.inline.strong)
        break
      case 'em_open':
        stack.push(theme.inline.em)
        break
      case 's_open':
        stack.push(theme.inline.strikethrough)
        break
      case 'sup_open':
        stack.push(theme.inline.superscript)
        break
      case 'sub_open':
        stack.push(theme.inline.subscript)
        break
      case 'mark_open':
        stack.push(markStyle(theme))
        break
      case 'strong_close':
      case 'em_close':
      case 's_close':
      case 'sup_close':
      case 'sub_close':
      case 'mark_close':
        stack.pop()
        break
      case 'html_inline': {
        const match = HTML_TAG_RE.exec(child.content)
        if (!match) break
        const closing = match[1] === '/'
        const tag = match[2]!.toLowerCase()
        if (tag === 'br') {
          if (!closing) out += '<br/>'
          break
        }
        if (closing) {
          if (openTags.length > 0 && openTags[openTags.length - 1] === tag) {
            openTags.pop()
            stack.pop()
          }
          break
        }
        const known = Object.prototype.hasOwnProperty.call(tagStyles, tag)
        const inlineStyle = sanitizeInlineHtmlStyle(parseHtmlAttr(child.content, 'style') ?? '')
        if (!known && tag !== 'span' && !inlineStyle) break
        const baseStyle = known ? tagStyles[tag] : undefined
        const combined = [baseStyle, inlineStyle]
          .filter((part): part is string => typeof part === 'string' && part.length > 0)
          .join(';')
        if (/\/>$/.test(child.content) || !combined) break
        stack.push(combined)
        openTags.push(tag)
        break
      }
      case 'link_open':
        href = child.attrGet('href') === null ? null : String(child.attrGet('href'))
        out += `<a href="${escapeHtml(href ?? '')}">`
        break
      case 'link_close':
        out += '</a>'
        href = null
        break
      case 'code_inline':
        out += `<span style="${inlineCodeStyle(theme)}">${escapeHtml(child.content)}</span>`
        break
      case 'math_inline':
      case 'math_inline_display':
        out +=
          href === null
            ? mathFragment(child.content, child.type === 'math_inline_display', theme)
            : escapeHtml(child.content) // 链接内部保持简单文本，不嵌套公式
        break
      case 'softbreak':
        out += '\n'
        break
      case 'hardbreak':
        out += '<br/>'
        break
      case 'text':
        out += href === null
          ? renderText(child.content, stack)
          : escapeHtml(child.content) // 链接内部保持简单文本，不嵌套公式
        break
    }
  }
  return out
}

async function highlightLines(code: string, lang: string, theme: MarkdownAddInTheme = DEFAULT_THEME): Promise<string[]> {
  const lines = code.split('\n')
  const shikiTheme = theme.codeHighlight.shikiTheme
  if (!shikiTheme) return lines.map((line) => escapeHtml(line))
  try {
    const highlighter = await getHighlighter()
    const normalizedLang = lang.toLowerCase()
    const resolved = ALIASES[normalizedLang] ?? normalizedLang
    if (!highlighter.getLoadedLanguages().includes(resolved)) throw new Error(`language not loaded: ${lang}`)
    if (!highlighter.getLoadedThemes().includes(shikiTheme)) throw new Error(`theme not loaded: ${shikiTheme}`)
    return highlighter.codeToTokensBase(code, { lang: resolved, theme: shikiTheme }).map((line) =>
      line
        .filter((token) => token.content !== '')
        .map((token) => {
          const style = [`color:${token.color}`]
          const fontStyle = token.fontStyle ?? 0
          if (fontStyle & 1) style.push('font-style:italic')
          if (fontStyle & 2) style.push('font-weight:bold')
          return `<span style="${style.join(';')}">${escapeHtml(token.content)}</span>`
        })
        .join(''),
    )
  } catch {
    const fallbackStyle = codeFallbackStyle(theme)
    if (!fallbackStyle) return lines.map((line) => escapeHtml(line))
    return lines.map((line) => `<span style="${fallbackStyle}">${escapeHtml(line)}</span>`)
  }
}

function isTaskItem(content: string): { done: boolean; text: string } | null {
  const match = /^\[([ xX])\]\s+(.*)$/.exec(content)
  return match ? { done: match[1] !== ' ', text: match[2] } : null
}

interface BlockResult {
  node: MdNode | null
  next: number
}

const headingLevel = (tag: string): number => Number(tag.slice(1))

/** 去掉源码行前面 `depth` 层块引用标记（`>`），用于引用块内子块的 omk-source。 */
function stripBlockquoteMarkers(text: string, depth: number): string {
  if (depth <= 0) return text
  return text
    .split('\n')
    .map((line) => {
      let value = line
      for (let level = 0; level < depth; level++) value = value.replace(/^\s{0,3}>[ \t]?/, '')
      return value
    })
    .join('\n')
}

interface FootnoteContinuationMeta {
  footnoteContinuation?: boolean
  footnoteDefinition?: boolean
}

function isFootnoteContinuationToken(token: Token | undefined): boolean {
  const meta = token?.meta as FootnoteContinuationMeta | null | undefined
  return meta?.footnoteContinuation === true
}

function isFootnoteDefinitionToken(token: Token | undefined): boolean {
  const meta = token?.meta as FootnoteContinuationMeta | null | undefined
  return meta?.footnoteDefinition === true
}

/** 按 token.map 从原始行取回源码（保留脚注续段等原始缩进）。 */
function rawSourceForMap(map: [number, number] | null | undefined, quoteDepth: number): string | undefined {
  if (!map) return undefined
  const raw = state.lines.slice(map[0], map[1]).join('\n').replace(/\s+$/, '')
  return quoteDepth > 0 ? stripBlockquoteMarkers(raw, quoteDepth) : raw
}

async function readBlocks(
  tokens: Token[],
  start: number,
  endType: string,
  theme: MarkdownAddInTheme = DEFAULT_THEME,
  quoteDepth = 0,
  ranges?: Array<{ start: number; end: number } | null>,
): Promise<{ nodes: MdNode[]; next: number }> {
  const nodes: MdNode[] = []
  let footnoteParagraph: Extract<MdNode, { kind: 'paragraph' }> | null = null
  let i = start
  while (i < tokens.length && tokens[i].type !== endType) {
    const token = tokens[i]
    const tokenMap = token?.map
    const result = await readBlock(tokens, i, theme, quoteDepth)
    if (result.node) {
      if (isFootnoteContinuationToken(token) && footnoteParagraph) {
        if (!footnoteParagraph.children) footnoteParagraph.children = []
        footnoteParagraph.children.push(result.node)
        if (ranges && tokenMap && ranges.length > 0) {
          const lastRange = ranges[ranges.length - 1]
          if (lastRange) lastRange.end = Math.max(lastRange.end, tokenMap[1])
        }
      } else {
        nodes.push(result.node)
        ranges?.push(tokenMap ? { start: tokenMap[0], end: tokenMap[1] } : null)
        footnoteParagraph =
          result.node.kind === 'paragraph' && isFootnoteDefinitionToken(token) ? result.node : null
      }
    }
    i = result.next
  }
  return { nodes, next: Math.min(i + 1, tokens.length) }
}

async function readBlock(
  tokens: Token[],
  i: number,
  theme: MarkdownAddInTheme = DEFAULT_THEME,
  quoteDepth = 0,
): Promise<BlockResult> {
  const token = tokens[i]
  const sourceOf = (t: Token) => rawSourceForMap(t.map, quoteDepth) ?? t.content

  switch (token.type) {
    case 'heading_open': {
      const inline = tokens[i + 1]
      return {
        node: {
          kind: 'heading',
          level: headingLevel(token.tag),
          source: sourceOf(token),
          html: await renderInline(inline, theme),
          text: inlinePlainText(inline),
          children: [],
        },
        next: i + 3,
      }
    }
    case 'paragraph_open': {
      const inline = tokens[i + 1]
      const source = sourceOf(token)
      if (/^\s*(?:\[toc\]|\[\[toc\]\])\s*$/i.test(source)) {
        return { node: { kind: 'toc', source: source.trim(), entries: [] }, next: i + 3 }
      }
      const displayMath = /^\s*\$\$([\s\S]*?)\$\$\s*$/.exec(source)
      if (displayMath) {
        const tex = displayMath[1].trim()
        return { node: { kind: 'math', display: true, source, tex, html: mathFragment(tex, true, theme) }, next: i + 3 }
      }
      const children = inline.children ?? []
      if (children.length === 1 && children[0]?.type === 'image') {
        const image = children[0]
        const src = image.attrGet('src')
        const title = image.attrGet('title')
        return {
          node: {
            kind: 'image',
            source,
            src: src === null ? '' : String(src),
            alt: image.content,
            title: title === null ? undefined : String(title),
            image: null,
          },
          next: i + 3,
        }
      }
      return { node: { kind: 'paragraph', source, text: inline.content, html: await renderInline(inline, theme) }, next: i + 3 }
    }
    case 'hr':
      return { node: { kind: 'hr', source: sourceOf(token) }, next: i + 1 }
    case 'fence':
    case 'code_block': {
      const lang = token.info.trim().split(/\s+/)[0] ?? ''
      const code = token.content.replace(/\n$/, '')
      // mermaid / markmap 代码块保留原始源码，图像由前端异步渲染后填入 image 字段
      if (lang.toLowerCase() === 'mermaid') return { node: { kind: 'mermaid', source: code, image: null }, next: i + 1 }
      if (lang.toLowerCase() === 'markmap') return { node: { kind: 'markmap', source: code, image: null }, next: i + 1 }
      const htmlLines = await highlightLines(code, lang, theme)
      const htmlSource = isFootnoteContinuationToken(token) && token.map ? sourceOf(token) : undefined
      return {
        node: {
          kind: 'code',
          lang,
          lines: code.split('\n').map((source, index) => ({ source, html: htmlLines[index] ?? '' })),
          ...(htmlSource !== undefined ? { htmlSource } : {}),
        },
        next: i + 1,
      }
    }
    case 'blockquote_open': {
      const ranges: Array<{ start: number; end: number } | null> = []
      const { nodes, next } = await readBlocks(tokens, i + 1, 'blockquote_close', theme, quoteDepth + 1, ranges)
      // sample 中引用段落的 omk-source 不带 `> ` 前缀；其余块保留层级
      const paragraphs: Inline[] = []
      const children: MdNode[] = []
      const blocks: BlockquoteContent[] = []
      let previousEnd: number | null = null
      for (let index = 0; index < nodes.length; index++) {
        const node = nodes[index]!
        const range = ranges[index] ?? null
        let breakBefore = false
        if (index > 0 && range && previousEnd !== null) {
          for (let lineIndex = previousEnd; lineIndex < range.start; lineIndex++) {
            const raw = state.lines[lineIndex] ?? ''
            if (stripBlockquoteMarkers(raw, quoteDepth + 1).trim() === '') {
              breakBefore = true
              break
            }
          }
        }
        if (range) previousEnd = range.end
        const extra = breakBefore ? { breakBefore: true } : {}
        if (node.kind === 'paragraph') {
          const paragraph = { source: node.text, html: node.html }
          paragraphs.push(paragraph)
          blocks.push({ kind: 'paragraph', paragraph, ...extra })
        } else {
          children.push(node)
          blocks.push({ kind: 'node', node, ...extra })
        }
      }
      const htmlSource = isFootnoteContinuationToken(token) && token.map ? sourceOf(token) : undefined
      return {
        node: {
          kind: 'blockquote',
          paragraphs,
          children,
          blocks,
          ...(htmlSource !== undefined ? { htmlSource } : {}),
        },
        next,
      }
    }
    case 'bullet_list_open':
    case 'ordered_list_open': {
      const { nodes, next } = await readList(tokens, i, token.type === 'ordered_list_open', theme, quoteDepth)
      const map = token.map
      const previousLine = map && map[0] > 0 ? (state.lines[map[0] - 1] ?? '') : ''
      const previousPlain = quoteDepth > 0 ? stripBlockquoteMarkers(previousLine, quoteDepth) : previousLine
      if (nodes.kind === 'list' && nodes.items[0] && map && map[0] > 0 && previousPlain.trim() === '') {
        nodes.items[0].breakBefore = true
      }
      return { node: nodes, next }
    }
    case 'table_open': {
      const rows: Inline[][] = []
      let cell: Inline | null = null
      let j = i + 1
      for (; tokens[j].type !== 'table_close'; j++) {
        const t = tokens[j]
        if (t.type === 'tr_open') rows.push([])
        else if (t.type === 'th_open' || t.type === 'td_open') cell = { source: '', html: '' }
        else if (t.type === 'inline' && cell) cell = { source: t.content, html: await renderInline(t, theme) }
        else if ((t.type === 'th_close' || t.type === 'td_close') && cell) {
          rows[rows.length - 1].push(cell)
          cell = null
        }
      }
      const htmlSource = isFootnoteContinuationToken(token) && token.map ? sourceOf(token) : undefined
      return { node: { kind: 'table', rows, ...(htmlSource !== undefined ? { htmlSource } : {}) }, next: j + 1 }
    }
    case 'html_block': {
      // html 选项开启后块级 HTML 会变成 html_block：解析常见的居中容器（div/p/center）、
      // details 折叠块（OneNote 无折叠语义，降级为加粗摘要 + 正文）、pre/code、
      // 简单 table、ul/ol 列表与块内图片
      const source = sourceOf(token)
      const content = token.content ?? source
      const trimmed = content.trim()

      const details = /^<\s*details\b[^>]*>([\s\S]*?)<\s*\/\s*details\s*>$/i.exec(trimmed)
      if (details) {
        const detailsInner = details[1] ?? ''
        const summaryMatch = /<\s*summary\b[^>]*>([\s\S]*?)<\s*\/\s*summary\s*>/i.exec(detailsInner)
        const summaryText = (summaryMatch?.[1] ?? '').trim()
        const bodyText = (summaryMatch ? detailsInner.replace(summaryMatch[0], '') : detailsInner).trim()
        const fragments: string[] = []
        if (summaryText) {
          const summaryHtml = await renderInline(markdownInline(summaryText), theme)
          const boldStyle = theme.inline.strong
          fragments.push(boldStyle ? `<span style="${boldStyle}">${summaryHtml}</span>` : summaryHtml)
        }
        if (bodyText) fragments.push(await renderInline(markdownInline(bodyText), theme))
        return {
          node: { kind: 'paragraph', source, text: detailsInner.trim(), html: fragments.join('<br/>') },
          next: i + 1,
        }
      }

      const preMatch = /^<\s*pre\b([^>]*)>([\s\S]*?)<\s*\/\s*pre\s*>$/i.exec(trimmed)
      if (preMatch) {
        const preAttrs = preMatch[1] ?? ''
        const preBody = preMatch[2] ?? ''
        const codeMatch = /^<\s*code\b([^>]*)>([\s\S]*?)<\s*\/\s*code\s*>$/i.exec(preBody.trim())
        const codeAttrs = codeMatch?.[1] ?? ''
        const codeBody = codeMatch ? (codeMatch[2] ?? '') : preBody
        let lang = ''
        for (const attrs of [codeAttrs, preAttrs]) {
          const cls = parseHtmlAttr(attrs, 'class') ?? ''
          const langMatch = /\b(?:language|lang)-([a-zA-Z0-9_+-]+)/i.exec(cls)
          if (langMatch) {
            lang = langMatch[1]!.toLowerCase()
            break
          }
        }
        let code = decodeHtmlEntities(codeBody.replace(/\r\n/g, '\n').replace(/\r/g, '\n'))
        code = code.replace(/^\n/, '').replace(/\n$/, '')
        const htmlLines = await highlightLines(code, lang, theme)
        return {
          node: {
            kind: 'code',
            lang,
            lines: code.split('\n').map((line, index) => ({ source: line, html: htmlLines[index] ?? '' })),
            htmlSource: source,
          },
          next: i + 1,
        }
      }

      const tableMatch = /^<\s*table\b[^>]*>([\s\S]*?)<\s*\/\s*table\s*>$/i.exec(trimmed)
      if (tableMatch) {
        const rows = await parseHtmlTableRows(tableMatch[1] ?? '', theme)
        if (rows.length > 0) {
          return { node: { kind: 'table', rows, htmlSource: source }, next: i + 1 }
        }
      }

      const listOpen = /^<\s*(ul|ol)\b[^>]*>/i.exec(trimmed)
      if (listOpen) {
        const listTag = listOpen[1]!.toLowerCase()
        const closeIndex = findBalancedHtmlClose(trimmed, listTag, listOpen[0].length)
        if (closeIndex !== null && /^<\s*\/\s*(?:ul|ol)\s*>\s*$/i.test(trimmed.slice(closeIndex))) {
          const listInner = trimmed.slice(listOpen[0].length, closeIndex)
          const items = await parseHtmlListTokens(scanHtmlTokens(listInner), listTag === 'ol', theme)
          if (items.length > 0) {
            return { node: { kind: 'list', ordered: listTag === 'ol', items, htmlSource: source }, next: i + 1 }
          }
        }
      }

      const wrapper = /^<\s*(div|p|center)\b([^>]*)>([\s\S]*?)<\s*\/\s*\1\s*>$/i.exec(trimmed)
      const wrapperTag = wrapper?.[1]?.toLowerCase()
      const wrapperAttrs = wrapper?.[2] ?? ''
      const centered = wrapper
        ? wrapperTag === 'center' || /\balign\s*=\s*["']?center["']?/i.test(wrapperAttrs) || /text-align\s*:\s*center/i.test(wrapperAttrs)
        : false
      const inner = (wrapper ? wrapper[3] ?? '' : trimmed).trim()
      const markdownImage = parseMarkdownImage(inner)
      if (markdownImage) {
        return {
          node: { kind: 'image', source, ...markdownImage, ...(centered ? { align: 'center' as const } : {}), image: null },
          next: i + 1,
        }
      }
      const htmlImage = /^<\s*img\b([^>]*)\/?\s*>$/i.exec(inner)
      if (htmlImage) {
        const attrs = htmlImage[1] ?? ''
        const src = parseHtmlAttr(attrs, 'src')
        if (src) {
          const style = parseHtmlAttr(attrs, 'style')
          const alignAttr = parseHtmlAttr(attrs, 'align')?.trim().toLowerCase()
          const align =
            alignAttr === 'left' || alignAttr === 'right' || alignAttr === 'center'
              ? alignAttr
              : centered
                ? 'center'
                : undefined
          return {
            node: {
              kind: 'image',
              source,
              src,
              alt: parseHtmlAttr(attrs, 'alt') ?? '',
              title: parseHtmlAttr(attrs, 'title'),
              width: parseHtmlPixels(parseHtmlAttr(attrs, 'width')) ?? parseHtmlStylePixels(style, 'width'),
              height: parseHtmlPixels(parseHtmlAttr(attrs, 'height')) ?? parseHtmlStylePixels(style, 'height'),
              ...(align ? { align } : {}),
              image: null,
            },
            next: i + 1,
          }
        }
      }
      if (inner) {
        const inline = markdownInline(inner)
        return {
          node: {
            kind: 'paragraph',
            source,
            text: inner,
            html: await renderInline(inline, theme),
            ...(centered ? { align: 'center' as const } : {}),
          },
          next: i + 1,
        }
      }
      return { node: { kind: 'paragraph', source, text: '', html: '' }, next: i + 1 }
    }
    default:
      return { node: null, next: i + 1 }
  }
}

/** 去掉列表项附加块源码中共同的缩进前缀，渲染时由列表层级统一缩进。 */
function dedentTrailingBlock(node: MdNode): MdNode {
  if (node.kind !== 'paragraph') return node
  const lines = node.source.split('\n')
  const indents = lines
    .filter((line) => line.trim())
    .map((line) => /^[ \t]*/.exec(line)![0].length)
  if (!indents.length) return node
  const common = Math.min(...indents)
  if (common === 0) return node
  return {
    ...node,
    source: lines.map((line) => line.slice(Math.min(common, /^[ \t]*/.exec(line)![0].length))).join('\n'),
  }
}

async function readList(
  tokens: Token[],
  open: number,
  ordered: boolean,
  theme: MarkdownAddInTheme = DEFAULT_THEME,
  quoteDepth = 0,
): Promise<{ nodes: MdNode; next: number }> {
  const close = ordered ? 'ordered_list_close' : 'bullet_list_close'
  const listToken = tokens[open]
  const htmlSource =
    isFootnoteContinuationToken(listToken) && listToken?.map ? rawSourceForMap(listToken.map, quoteDepth) : undefined
  const items: ListItem[] = []
  let i = open + 1
  while (i < tokens.length && tokens[i].type !== close) {
    if (tokens[i].type !== 'list_item_open') {
      i++
      continue
    }
    const itemMap = tokens[i]!.map
    const previousLine = itemMap && itemMap[0] > 0 ? (state.lines[itemMap[0] - 1] ?? '') : ''
    const previousPlain = quoteDepth > 0 ? stripBlockquoteMarkers(previousLine, quoteDepth) : previousLine
    const itemBreakBefore = !!(itemMap && itemMap[0] > 0 && previousPlain.trim() === '')
    const { nodes, next } = await readBlocks(tokens, i + 1, 'list_item_close', theme, quoteDepth)
    const first = nodes[0]
    const item: ListItem = { source: '', html: '', ordered }
    if (itemBreakBefore) item.breakBefore = true
    if (ordered) {
      const info = tokens[i]!.info
      const markup = tokens[i]!.markup
      item.marker = `${info || '1'}${markup || '.'}`
    }
    // sample 中列表项的 omk-source 不含 `- `、`1. ` 等标记，标记由 one:List 还原
    if (first?.kind === 'paragraph') {
      const task = isTaskItem(first.text)
      const text = task?.text ?? first.text
      item.source = text
      // 任务标记 `[x] ` 不属于渲染内容，去掉后重新解析行内节点
      item.html = task ? await renderInline(markdownInline(text), theme) : first.html
      if (task) item.task = { done: task.done }
    } else if (first?.kind === 'heading') {
      // 列表项以标题开头（`- # 标题`）：去掉原始行里的列表标记，把标题合并进列表项本身
      item.source = first.source.replace(/^[ \t]*(?:[-+*]|\d+[.)])[ \t]+/, '')
      item.html = first.html
      item.headingLevel = first.level
    }
    // 首段之后的子列表项和附加块按源码顺序保存，避免段落与子列表交错时顺序丢失
    const blocks: ListItemBlock[] = []
    for (const node of nodes) {
      if ((first?.kind === 'paragraph' || first?.kind === 'heading') && node === first) continue
      if (node.kind === 'list') {
        for (const subitem of node.items) blocks.push({ kind: 'subitem', item: subitem })
      } else {
        blocks.push({ kind: 'node', node: dedentTrailingBlock(node) })
      }
    }
    if (blocks.length > 0) {
      const paragraphBlocks = blocks.every(
        (block): block is { kind: 'node'; node: Extract<MdNode, { kind: 'paragraph' }> } =>
          block.kind === 'node' && block.node.kind === 'paragraph',
      )
      if (first?.kind === 'paragraph' && paragraphBlocks) {
        // 没有子列表时，把后续段落并入列表项正文：OneNote 中仍属于同一个列表项 OE，左缘与列表项文字对齐
        // 注意：OneNote 会忽略 one:T 里的 <br/> 标签，只把字面换行转换为换行；
        // 这里用单个换行避免 OneNote 里多出一个空行，而 omk-source 仍保留原 Markdown 的空行结构。
        item.source = [item.source, ...blocks.map((block) => block.node.source)].join('\n\n')
        item.html = [item.html, ...blocks.map((block) => block.node.html)].join('\n')
      } else {
        item.blocks = blocks
      }
    }
    items.push(item)
    i = next
  }
  return {
    nodes: { kind: 'list', ordered, items, ...(htmlSource !== undefined ? { htmlSource } : {}) },
    next: Math.min(i + 1, tokens.length),
  }
}

const inlineParser = createMarkdownIt()
function markdownInline(text: string): Token {
  return inlineParser.parseInline(text, {})[0]
}

function parseMarkdownImage(markdown: string): { src: string; alt: string; title?: string } | null {
  const match = /^!\[([^\]]*)\]\(\s*(<[^>]*>|[^\s)]+)(?:\s+["']([^"']*)["'])?\s*\)$/.exec(markdown.trim())
  if (!match) return null
  const rawSrc = match[2] ?? ''
  const src = rawSrc.startsWith('<') && rawSrc.endsWith('>') ? rawSrc.slice(1, -1) : rawSrc
  return { src, alt: match[1] ?? '', title: match[3] }
}

function inlinePlainText(token: Token): string {
  let out = ''
  for (const child of token.children ?? []) {
    switch (child.type) {
      case 'text':
      case 'code_inline':
        out += child.content
        break
      case 'softbreak':
      case 'hardbreak':
        out += '\n'
        break
      case 'math_inline':
        out += `$${child.content}$`
        break
      case 'math_inline_display':
        out += `$$${child.content}$$`
        break
      case 'image':
        out += child.children?.length ? inlinePlainText(child) : child.content
        break
    }
  }
  return out.trim()
}

function collectHeadings(nodes: MdNode[], out: Array<{ level: number; text: string }>): void {
  for (const node of nodes) {
    if (node.kind === 'heading') {
      out.push({ level: node.level, text: node.text ?? node.source.replace(/^#{1,6}\s+/, '').trim() })
      collectHeadings(node.children, out)
    } else if (node.kind === 'blockquote') {
      collectHeadings(node.children, out)
    }
  }
}

function buildTocTree(entries: Array<{ level: number; text: string }>): TocEntry[] {
  const roots: TocEntry[] = []
  const stack: TocEntry[] = []
  for (const entry of entries) {
    const item: TocEntry = { level: entry.level, text: entry.text, children: [] }
    while (stack.length && stack[stack.length - 1]!.level >= entry.level) stack.pop()
    const parent = stack[stack.length - 1]
    if (parent) parent.children.push(item)
    else roots.push(item)
    stack.push(item)
  }
  return roots
}

function applyTocEntries(nodes: MdNode[], entries: TocEntry[]): void {
  for (const node of nodes) {
    if (node.kind === 'toc') node.entries = entries
    else if (node.kind === 'heading' || node.kind === 'blockquote') applyTocEntries(node.children, entries)
  }
}

// readBlock 通过闭包外的 state 取原始行，保证 source 与输入逐字一致
const state = { lines: [] as string[] }

/** Markdown → 节点模型。代码高亮与公式转换是异步的。 */
export async function markdownToNodes(markdown: string, theme: MarkdownAddInTheme = DEFAULT_THEME): Promise<MdNode[]> {
  const normalized = markdown.replace(/\r\n/g, '\n')
  const frontMatterMatch = /^---[ \t]*\n[\s\S]*?\n(?:---|\.\.\.)[ \t]*(?=\n|$)/.exec(normalized)
  const frontMatter = frontMatterMatch?.[0] ?? null
  const body = frontMatter
    ? frontMatterMatch![0].length < normalized.length
      ? normalized.slice(frontMatterMatch![0].length).replace(/^\n/, '')
      : ''
    : normalized
  state.lines = body.split('\n')
  const md = createMarkdownIt()
  const { nodes } = await readBlocks(md.parse(body, {}), 0, '__end__', theme)
  if (frontMatter) nodes.unshift({ kind: 'frontmatter', source: frontMatter })
  const headings: Array<{ level: number; text: string }> = []
  collectHeadings(nodes, headings)
  if (headings.length > 0) applyTocEntries(nodes, buildTocTree(headings))
  return nodes
}

/**
 * OneNote 要求 MathML 包在条件注释里，但浏览器会把整段当成 HTML 注释而不显示公式。
 * 预览时拆掉这层包装，保留 MathML 本身；写入 one:T 的 HTML 不受影响。
 */
export function mathForPreview(html: string): string {
  return html.replace(/<!--\[if mathML\]>([\s\S]*?)<!\[endif\]-->/g, '$1')
}

/** 用于界面预览的简单 HTML。 */
export function nodesToPreviewHtml(nodes: MdNode[]): string {
  const listHtml = (items: ListItem[], fallbackOrdered: boolean): string => {
    const tag = items[0]?.ordered ?? fallbackOrdered ? 'ol' : 'ul'
    return `<${tag}>${items
      .map((item) => {
        let content: string
        if (item.headingLevel) {
          const level = Math.min(6, Math.max(1, item.headingLevel))
          content = `<h${level}>${mathForPreview(item.html)}</h${level}>`
        } else {
          const task = item.task
            ? `<input type="checkbox" disabled${item.task.done ? ' checked' : ''}/> `
            : ''
          content = `${task}${mathForPreview(item.html)}`
        }
        return `<li>${content}${renderItemBlocks(item)}</li>`
      })
      .join('')}</${tag}>`
  }
  const renderItemBlocks = (item: ListItem): string => {
    const blocks = item.blocks ?? []
    let out = ''
    let index = 0
    while (index < blocks.length) {
      const block = blocks[index]!
      if (block.kind === 'subitem') {
        const group: ListItem[] = []
        while (index < blocks.length && blocks[index]!.kind === 'subitem') {
          group.push((blocks[index] as Extract<ListItemBlock, { kind: 'subitem' }>).item)
          index++
        }
        out += listHtml(group, group[0]?.ordered ?? item.ordered ?? false)
      } else {
        out += nodesToPreviewHtml([block.node])
        index++
      }
    }
    return out
  }
  return nodes
    .map((node) => {
      switch (node.kind) {
        case 'paragraph': {
          const children = node.children?.length
            ? `<div class="footnote-children" style="margin-left:2em">${nodesToPreviewHtml(node.children)}</div>`
            : ''
          return `<p${node.align ? ` style="text-align:${node.align}"` : ''}>${mathForPreview(node.html)}</p>${children}`
        }
        case 'heading':
          return `<h${node.level}>${mathForPreview(node.html)}</h${node.level}>`
        case 'code':
          return `<pre data-lang="${escapeHtml(node.lang)}">${node.lines.map((line) => `${line.html}\n`).join('')}</pre>`
        case 'blockquote': {
          const content: BlockquoteContent[] = node.blocks ?? [
            ...node.paragraphs.map((paragraph) => ({ kind: 'paragraph' as const, paragraph })),
            ...node.children.map((child) => ({ kind: 'node' as const, node: child })),
          ]
          return `<blockquote>${content
            .map((block) =>
              block.kind === 'paragraph'
                ? `<p>${mathForPreview(block.paragraph.html)}</p>`
                : nodesToPreviewHtml([block.node]),
            )
            .join('')}</blockquote>`
        }
        case 'toc': {
          const renderEntries = (entries: TocEntry[]): string =>
            `<ul>${entries
              .map(
                (entry) =>
                  `<li><a href="#">${escapeHtml(entry.text)}</a>${entry.children.length ? renderEntries(entry.children) : ''}</li>`,
              )
              .join('')}</ul>`
          return `<nav class="toc">${renderEntries(node.entries)}</nav>`
        }
        case 'frontmatter':
          return ''
        case 'hr':
          return '<hr/>'
        case 'list':
          return listHtml(node.items, node.ordered)
        case 'table':
          return `<table>${node.rows.map((row, index) => `<tr>${row.map((cell) => `<${index === 0 ? 'th' : 'td'}>${mathForPreview(cell.html)}</${index === 0 ? 'th' : 'td'}>`).join('')}</tr>`).join('')}</table>`
        case 'math':
          return node.display
            ? `<div class="math-block">${mathForPreview(mathFragment(node.tex, true))}</div>`
            : `<p>${mathForPreview(mathFragment(node.tex, false))}</p>`
        case 'mermaid':
          return node.image
            ? `<img class="mermaid" src="data:image/${node.image.format};base64,${node.image.data}" width="${node.image.width}" height="${node.image.height}" alt="mermaid"/>`
            : `<pre class="mermaid-pending" data-lang="mermaid">${escapeHtml(node.source)}</pre>`
        case 'markmap':
          return node.image
            ? `<img class="markmap" src="data:image/${node.image.format};base64,${node.image.data}" width="${node.image.width}" height="${node.image.height}" alt="markmap"/>`
            : `<pre class="markmap-pending" data-lang="markmap">${escapeHtml(node.source)}</pre>`
        case 'image':
          return `<img class="markdown-image" src="${escapeHtml(node.src)}" alt="${escapeHtml(node.alt)}"${node.title ? ` title="${escapeHtml(node.title)}"` : ''}${node.width ? ` width="${node.width}"` : ''}${node.height ? ` height="${node.height}"` : ''}${node.align ? ` align="${node.align}"` : ''}/>`
      }
    })
    .join('\n')
}
