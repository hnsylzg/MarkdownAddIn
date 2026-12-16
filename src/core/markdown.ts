import MarkdownIt from 'markdown-it'
import type { Token } from 'markdown-it'
import { createHighlighterCore, type HighlighterCore } from 'shiki/core'
import { createJavaScriptRegexEngine } from 'shiki/engine/javascript'
import theme from 'shiki/themes/github-dark.mjs'
import bash from 'shiki/langs/bash.mjs'
import css from 'shiki/langs/css.mjs'
import htmlLang from 'shiki/langs/html.mjs'
import javascript from 'shiki/langs/javascript.mjs'
import json from 'shiki/langs/json.mjs'
import markdownLang from 'shiki/langs/markdown.mjs'
import python from 'shiki/langs/python.mjs'
import typescript from 'shiki/langs/typescript.mjs'
import xmlLang from 'shiki/langs/xml.mjs'
// temml 的 ESM 产物只有默认导出（类型声明与实际打包不一致），因此用默认导入
import temml from 'temml'
import type { Inline, ListItem, MdNode } from './types'

export const INLINE_CODE_STYLE = `font-family:'Consolas';color:#C7254E;font-size:9.9pt;background:#F9F2F4`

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
    themes: [theme],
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

/**
 * 生成 OneNote 公式片段：条件注释内的 MathML，并在开头隐藏 TeX 源码。
 * 形如 sample 中的 `<!--[if mathML]><math ...>...<![endif]-->`。
 */
export function mathFragment(tex: string, display: boolean): string {
  const pad = `<span style="font-family:'Calibri'">\u200B</span>`
  let math: string
  try {
    math = temml.renderToString(tex, { displayMode: display, throwOnError: false }).trim()
  } catch {
    math = `<math xmlns="http://www.w3.org/1998/Math/MathML"><mtext>${escapeHtml(tex)}</mtext></math>`
  }
  // 对齐 sample 的根节点写法：只保留 xmlns，去掉 temml 附带的 class/style/display
  const withSource = math
    .replace(
      /^<math\b[^>]*>/,
      `<math xmlns="http://www.w3.org/1998/Math/MathML"><mphantom><mpadded height="0" width="0"><mtext>${mathSourceTag(tex)}</mtext></mpadded></mphantom>`,
    )
  return `${pad}<!--[if mathML]>${withSource} <![endif]-->${pad}`
}

const MATH_SPLIT = /\$\$([^$]+)\$\$|\$([^$\n]+?)\$(?!\d)/g

function mergeStyles(stack: string[]): string {
  const parts = new Set<string>()
  for (const entry of stack) for (const part of entry.split(';')) if (part) parts.add(part)
  return [...parts].join(';')
}

async function renderText(text: string, stack: string[]): Promise<string> {
  const style = mergeStyles(stack)
  const wrap = (content: string) => (style ? `<span style="${style}">${content}</span>` : content)
  let out = ''
  let last = 0
  for (const match of text.matchAll(MATH_SPLIT)) {
    out += wrap(escapeHtml(text.slice(last, match.index)))
    out += mathFragment((match[1] ?? match[2]) as string, match[1] !== undefined)
    last = (match.index as number) + match[0].length
  }
  out += wrap(escapeHtml(text.slice(last)))
  return out
}

/** 把 markdown-it 的行内 token 渲染为带内联样式的 HTML 片段（对应 `one:T` 的 CDATA 内容）。 */
export async function renderInline(token: Token): Promise<string> {
  const stack: string[] = []
  let href: string | null = null
  let out = ''
  for (const child of token.children ?? []) {
    switch (child.type) {
      case 'strong_open':
        stack.push('font-weight:bold')
        break
      case 'em_open':
        stack.push('font-style:italic')
        break
      case 's_open':
        stack.push('text-decoration:line-through')
        break
      case 'strong_close':
      case 'em_close':
      case 's_close':
        stack.pop()
        break
      case 'link_open':
        href = child.attrGet('href') === null ? null : String(child.attrGet('href'))
        out += `<a href="${escapeHtml(href ?? '')}">`
        break
      case 'link_close':
        out += '</a>'
        href = null
        break
      case 'code_inline':
        out += `<span style="${INLINE_CODE_STYLE}">${escapeHtml(child.content)}</span>`
        break
      case 'softbreak':
        out += '\n'
        break
      case 'hardbreak':
        out += '<br/>'
        break
      case 'text':
        out += href === null
          ? await renderText(child.content, stack)
          : escapeHtml(child.content) // 链接内部保持简单文本，不嵌套公式
        break
    }
  }
  return out
}

async function highlightLines(code: string, lang: string): Promise<string[]> {
  const lines = code.split('\n')
  try {
    const highlighter = await getHighlighter()
    const resolved = ALIASES[lang] ?? lang
    if (!highlighter.getLoadedLanguages().includes(resolved)) throw new Error(`language not loaded: ${lang}`)
    return highlighter.codeToTokensBase(code, { lang: resolved, theme: 'github-dark' }).map((line) =>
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
    return lines.map((line) => `<span style="font-family:'Consolas';color:#C9D1D9">${escapeHtml(line)}</span>`)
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

async function readBlocks(tokens: Token[], start: number, endType: string): Promise<{ nodes: MdNode[]; next: number }> {
  const nodes: MdNode[] = []
  let i = start
  while (i < tokens.length && tokens[i].type !== endType) {
    const result = await readBlock(tokens, i)
    if (result.node) nodes.push(result.node)
    i = result.next
  }
  return { nodes, next: Math.min(i + 1, tokens.length) }
}

async function readBlock(tokens: Token[], i: number): Promise<BlockResult> {
  const token = tokens[i]
  const sourceOf = (t: Token) =>
    t.map ? state.lines.slice(t.map[0], t.map[1]).join('\n').replace(/\s+$/, '') : t.content

  switch (token.type) {
    case 'heading_open': {
      const inline = tokens[i + 1]
      return { node: { kind: 'heading', level: headingLevel(token.tag), source: sourceOf(token), html: await renderInline(inline), children: [] }, next: i + 3 }
    }
    case 'paragraph_open': {
      const inline = tokens[i + 1]
      const source = sourceOf(token)
      const displayMath = /^\s*\$\$([\s\S]*?)\$\$\s*$/.exec(source)
      if (displayMath) {
        const tex = displayMath[1].trim()
        return { node: { kind: 'math', display: true, source, tex, html: mathFragment(tex, true) }, next: i + 3 }
      }
      return { node: { kind: 'paragraph', source, text: inline.content, html: await renderInline(inline) }, next: i + 3 }
    }
    case 'fence':
    case 'code_block': {
      const lang = token.info.trim().split(/\s+/)[0] ?? ''
      const code = token.content.replace(/\n$/, '')
      // mermaid 代码块保留原始源码，图像由前端异步渲染后填入 image 字段
      if (lang === 'mermaid') return { node: { kind: 'mermaid', source: code, image: null }, next: i + 1 }
      const htmlLines = await highlightLines(code, lang)
      return {
        node: { kind: 'code', lang, lines: code.split('\n').map((source, index) => ({ source, html: htmlLines[index] ?? '' })) },
        next: i + 1,
      }
    }
    case 'blockquote_open': {
      const { nodes, next } = await readBlocks(tokens, i + 1, 'blockquote_close')
      // sample 中引用段落的 omk-source 不带 `> ` 前缀；其余块保留层级
      const paragraphs = nodes.flatMap((node) => (node.kind === 'paragraph' ? [{ source: node.text, html: node.html }] : []))
      const children = nodes.filter((node) => node.kind !== 'paragraph')
      return { node: { kind: 'blockquote', paragraphs, children }, next }
    }
    case 'bullet_list_open':
    case 'ordered_list_open': {
      const { nodes, next } = await readList(tokens, i, token.type === 'ordered_list_open')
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
        else if (t.type === 'inline' && cell) cell = { source: t.content, html: await renderInline(t) }
        else if ((t.type === 'th_close' || t.type === 'td_close') && cell) {
          rows[rows.length - 1].push(cell)
          cell = null
        }
      }
      return { node: { kind: 'table', rows }, next: j + 1 }
    }
    default:
      return { node: null, next: i + 1 }
  }
}

async function readList(tokens: Token[], open: number, ordered: boolean): Promise<{ nodes: MdNode; next: number }> {
  const close = ordered ? 'ordered_list_close' : 'bullet_list_close'
  const items: ListItem[] = []
  let i = open + 1
  while (i < tokens.length && tokens[i].type !== close) {
    if (tokens[i].type !== 'list_item_open') {
      i++
      continue
    }
    const { nodes, next } = await readBlocks(tokens, i + 1, 'list_item_close')
    const first = nodes[0]
    const item: ListItem = { source: '', html: '', ordered, children: [] }
    // sample 中列表项的 omk-source 不含 `- `、`1. ` 等标记，标记由 one:List 还原
    if (first?.kind === 'paragraph') {
      const task = isTaskItem(first.text)
      const text = task?.text ?? first.text
      item.source = text
      // 任务标记 `[x] ` 不属于渲染内容，去掉后重新解析行内节点
      item.html = task ? await renderInline(markdownInline(text)) : first.html
      if (task) item.task = { done: task.done }
    }
    const nested = nodes.find((node) => node.kind === 'list')
    if (nested?.kind === 'list') item.children = nested.items
    items.push(item)
    i = next
  }
  return { nodes: { kind: 'list', ordered, items }, next: Math.min(i + 1, tokens.length) }
}

const inlineParser = new MarkdownIt()
function markdownInline(text: string): Token {
  return inlineParser.parseInline(text, {})[0]
}

// readBlock 通过闭包外的 state 取原始行，保证 source 与输入逐字一致
const state = { lines: [] as string[] }

/** Markdown → 节点模型。代码高亮与公式转换是异步的。 */
export async function markdownToNodes(markdown: string): Promise<MdNode[]> {
  state.lines = markdown.replace(/\r\n/g, '\n').split('\n')
  const md = new MarkdownIt({ html: false, linkify: true })
  const { nodes } = await readBlocks(md.parse(markdown, {}), 0, '__end__')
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
          return `<p>${mathForPreview(node.html)}</p>`
        case 'heading':
          return `<h${node.level}>${mathForPreview(node.html)}</h${node.level}>`
        case 'code':
          return `<pre data-lang="${escapeHtml(node.lang)}">${node.lines.map((line) => `${line.html}\n`).join('')}</pre>`
        case 'blockquote':
          return `<blockquote>${node.paragraphs.map((p) => `<p>${mathForPreview(p.html)}</p>`).join('')}${nodesToPreviewHtml(node.children)}</blockquote>`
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
      }
    })
    .join('\n')
}
