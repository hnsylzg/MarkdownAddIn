import MarkdownIt from 'markdown-it'
import type { StateInline, Token } from 'markdown-it'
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
import css from 'shiki/langs/css.mjs'
import htmlLang from 'shiki/langs/html.mjs'
import javascript from 'shiki/langs/javascript.mjs'
import json from 'shiki/langs/json.mjs'
import markdownLang from 'shiki/langs/markdown.mjs'
import python from 'shiki/langs/python.mjs'
import typescript from 'shiki/langs/typescript.mjs'
import xmlLang from 'shiki/langs/xml.mjs'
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
import type { Inline, ListItem, MdNode, TocEntry } from './types'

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

function superscriptRule(state: StateInline, silent: boolean): boolean {
  if (state.src.charCodeAt(state.pos) !== 0x5e /* ^ */) return false
  const start = state.pos
  const max = state.posMax
  let pos = start + 1
  if (pos >= max) return false
  while (pos < max) {
    const ch = state.src.charCodeAt(pos)
    if (ch === 0x20 || ch === 0x09 || ch === 0x0a) return false
    if (ch === 0x5e) break
    pos++
  }
  if (pos === start + 1 || pos >= max) return false
  if (silent) return true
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
  if (state.src.charCodeAt(start) !== 0x7e /* ~ */) return false
  if (state.src.charCodeAt(start + 1) === 0x7e) return false // ~~ 交给删除线规则
  const max = state.posMax
  let pos = start + 1
  if (pos >= max) return false
  while (pos < max) {
    const ch = state.src.charCodeAt(pos)
    if (ch === 0x20 || ch === 0x09 || ch === 0x0a) return false
    if (ch === 0x7e) break
    pos++
  }
  if (pos === start + 1 || pos >= max) return false
  if (silent) return true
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
      if (silent) return true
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
        if (!(next >= 0x30 && next <= 0x39)) {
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
  if (silent) return true
  const token = state.push(display ? 'math_inline_display' : 'math_inline', 'math', 0)
  token.content = content
  token.markup = display ? '$$' : '$'
  state.pos = close + delimiterLength
  return true
}

function createMarkdownIt() {
  const md = new MarkdownIt({ html: true, linkify: true })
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
}

let highlighterPromise: Promise<HighlighterCore> | null = null

function getHighlighter(): Promise<HighlighterCore> {
  highlighterPromise ??= createHighlighterCore({
    engine: createJavaScriptRegexEngine(),
    themes: [githubDark],
    langs: [bash, css, htmlLang, javascript, json, markdownLang, python, typescript, xmlLang],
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
        const htmlStyle = tagStyles[tag]
        if (htmlStyle === undefined) break
        if (closing) stack.pop()
        else if (!/\/>$/.test(child.content)) stack.push(htmlStyle)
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
    const resolved = ALIASES[lang] ?? lang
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

async function readBlocks(
  tokens: Token[],
  start: number,
  endType: string,
  theme: MarkdownAddInTheme = DEFAULT_THEME,
): Promise<{ nodes: MdNode[]; next: number }> {
  const nodes: MdNode[] = []
  let i = start
  while (i < tokens.length && tokens[i].type !== endType) {
    const result = await readBlock(tokens, i, theme)
    if (result.node) nodes.push(result.node)
    i = result.next
  }
  return { nodes, next: Math.min(i + 1, tokens.length) }
}

async function readBlock(tokens: Token[], i: number, theme: MarkdownAddInTheme = DEFAULT_THEME): Promise<BlockResult> {
  const token = tokens[i]
  const sourceOf = (t: Token) =>
    t.map ? state.lines.slice(t.map[0], t.map[1]).join('\n').replace(/\s+$/, '') : t.content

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
      // mermaid 代码块保留原始源码，图像由前端异步渲染后填入 image 字段
      if (lang === 'mermaid') return { node: { kind: 'mermaid', source: code, image: null }, next: i + 1 }
      const htmlLines = await highlightLines(code, lang, theme)
      return {
        node: { kind: 'code', lang, lines: code.split('\n').map((source, index) => ({ source, html: htmlLines[index] ?? '' })) },
        next: i + 1,
      }
    }
    case 'blockquote_open': {
      const { nodes, next } = await readBlocks(tokens, i + 1, 'blockquote_close', theme)
      // sample 中引用段落的 omk-source 不带 `> ` 前缀；其余块保留层级
      const paragraphs = nodes.flatMap((node) => (node.kind === 'paragraph' ? [{ source: node.text, html: node.html }] : []))
      const children = nodes.filter((node) => node.kind !== 'paragraph')
      return { node: { kind: 'blockquote', paragraphs, children }, next }
    }
    case 'bullet_list_open':
    case 'ordered_list_open': {
      const { nodes, next } = await readList(tokens, i, token.type === 'ordered_list_open', theme)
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
      return { node: { kind: 'table', rows }, next: j + 1 }
    }
    case 'html_block': {
      // html 选项开启后块级 HTML 会变成 html_block：解析常见的居中容器（div/p/center）与块内图片
      const source = sourceOf(token)
      const content = token.content ?? source
      const trimmed = content.trim()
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
          node: { kind: 'image', source, ...markdownImage, image: null },
          next: i + 1,
        }
      }
      const htmlImage = /^<\s*img\b([^>]*)\/?\s*>$/i.exec(inner)
      if (htmlImage) {
        const attrs = htmlImage[1] ?? ''
        const attr = (name: string) => {
          const match = new RegExp(`\\b${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)'|([^\\s>]+))`, 'i').exec(attrs)
          return match ? (match[1] ?? match[2] ?? match[3] ?? '') : undefined
        }
        const src = attr('src')
        if (src) {
          return {
            node: { kind: 'image', source, src, alt: attr('alt') ?? '', title: attr('title'), image: null },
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

async function readList(
  tokens: Token[],
  open: number,
  ordered: boolean,
  theme: MarkdownAddInTheme = DEFAULT_THEME,
): Promise<{ nodes: MdNode; next: number }> {
  const close = ordered ? 'ordered_list_close' : 'bullet_list_close'
  const items: ListItem[] = []
  let i = open + 1
  while (i < tokens.length && tokens[i].type !== close) {
    if (tokens[i].type !== 'list_item_open') {
      i++
      continue
    }
    const { nodes, next } = await readBlocks(tokens, i + 1, 'list_item_close', theme)
    const first = nodes[0]
    const item: ListItem = { source: '', html: '', ordered, children: [] }
    // sample 中列表项的 omk-source 不含 `- `、`1. ` 等标记，标记由 one:List 还原
    if (first?.kind === 'paragraph') {
      const task = isTaskItem(first.text)
      const text = task?.text ?? first.text
      item.source = text
      // 任务标记 `[x] ` 不属于渲染内容，去掉后重新解析行内节点
      item.html = task ? await renderInline(markdownInline(text), theme) : first.html
      if (task) item.task = { done: task.done }
    }
    const nested = nodes.find((node) => node.kind === 'list')
    if (nested?.kind === 'list') item.children = nested.items
    items.push(item)
    i = next
  }
  return { nodes: { kind: 'list', ordered, items }, next: Math.min(i + 1, tokens.length) }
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
      .map((item) => `<li>${item.task ? `<input type="checkbox" disabled${item.task.done ? ' checked' : ''}/> ` : ''}${mathForPreview(item.html)}${item.children.length ? listHtml(item.children, item.ordered ?? false) : ''}</li>`)
      .join('')}</${tag}>`
  }
  return nodes
    .map((node) => {
      switch (node.kind) {
        case 'paragraph':
          return `<p${node.align ? ` style="text-align:${node.align}"` : ''}>${mathForPreview(node.html)}</p>`
        case 'heading':
          return `<h${node.level}>${mathForPreview(node.html)}</h${node.level}>`
        case 'code':
          return `<pre data-lang="${escapeHtml(node.lang)}">${node.lines.map((line) => `${line.html}\n`).join('')}</pre>`
        case 'blockquote':
          return `<blockquote>${node.paragraphs.map((p) => `<p>${mathForPreview(p.html)}</p>`).join('')}${nodesToPreviewHtml(node.children)}</blockquote>`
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
        case 'image':
          return `<img class="markdown-image" src="${escapeHtml(node.src)}" alt="${escapeHtml(node.alt)}"${node.title ? ` title="${escapeHtml(node.title)}"` : ''}/>`
      }
    })
    .join('\n')
}
