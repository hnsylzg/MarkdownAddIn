/**
 * Markdown 节点模型，对应 sample-page.xml 中 MarkdownAddIn 写入 OneNote 的页面结构。
 *
 * 约定：每个最终落到 `<one:OE>` 上的文本都保留自己的 `source`（原始 Markdown 片段），
 * 渲染内容放在 `html`（写入 `<one:T><![CDATA[...]]></one:T>` 的内联 HTML）。
 */

export interface Inline {
  source: string
  html: string
}

export type ListItemBlock =
  | { kind: 'subitem'; item: ListItem }
  | { kind: 'node'; node: MdNode }

export interface ListItem {
  source: string
  html: string
  /** 列表项以标题开头时（如 `- # 标题`）保留标题级别，渲染为带列表标记的标题行。 */
  headingLevel?: number
  /** 本项自身的标记类型；混排的有序/无序/任务列表按项分别记录。 */
  ordered?: boolean
  /** 有序列表项的原始编号标记，如 `2.` / `1)`（用于还原源码）。 */
  marker?: string
  /** 该项是独立列表块的第一项，且源码中前面有空行（用于还原列表间的空行）。 */
  breakBefore?: boolean
  /** 存在时表示任务项，对应 `<one:Tag index="0" completed="..."/>`。 */
  task?: { done: boolean }
  /** 首段之后按源码顺序排列的嵌套子列表项与附加块，对应 `<one:OEChildren>`。 */
  blocks?: ListItemBlock[]
}

/** 引用块内按源码顺序排列的内容块。 */
export type BlockquoteContent =
  | {
      kind: 'paragraph'
      paragraph: Inline
      /** 源码中该块前面是否有空引用行（`>`）。 */
      breakBefore?: boolean
    }
  | {
      kind: 'node'
      node: MdNode
      /** 源码中该块前面是否有空引用行（`>`）。 */
      breakBefore?: boolean
    }

/** `[toc]` 目录条目：按标题层级嵌套。 */
export interface TocEntry {
  level: number
  text: string
  children: TocEntry[]
}

/** 内嵌到 OneNote 的位图；base64 不含 data URL 前缀。 */
export interface EmbeddedImage {
  format: 'png' | 'svg'
  data: string
  width: number
  height: number
}

/** 兼容旧名称（Mermaid 图表位图）。 */
export type MermaidImage = EmbeddedImage

export type MdNode =
  | {
      kind: 'paragraph'
      source: string
      /** 不含列表标记、引用前缀与缩进的行内 Markdown；列表项与引用段落的 `omk-source` 使用它。 */
      text: string
      html: string
      /** 来自 `<div align="center">` 等 HTML 块时的段落对齐方式。 */
      align?: 'left' | 'center' | 'right'
      /** 脚注续段等附属块：在 OneNote 中作为该段落的子块（缩进一级）渲染。 */
      children?: MdNode[]
    }
  | {
      kind: 'heading'
      level: number
      source: string
      html: string
      /** 标题的纯文本内容，供 `[toc]` 目录使用。 */
      text?: string
      /** 可选：把后续内容作为该标题的子节点（OneNote 大纲层级）。 */
      children: MdNode[]
    }
  | { kind: 'code'; lang: string; lines: Inline[]; /** 来自 HTML `<pre>`/`<code>` 时的原始 HTML 块，用于还原源码 */ htmlSource?: string }
  | {
      kind: 'blockquote'
      paragraphs: Inline[]
      /** 引用块内的列表、代码块等子块；段落放在 `paragraphs` 中。 */
      children: MdNode[]
      /** 与源码顺序一致的引用内容块（段落与子块交错时的真实顺序）。 */
      blocks?: BlockquoteContent[]
      /** 来自脚注续段的引用块等场景时保留的原始源码，用于还原 */
      htmlSource?: string
    }
  | {
      kind: 'toc'
      /** 占位符原文（通常是 `[toc]`）。 */
      source: string
      /** 由文档中全部标题生成的目录树。 */
      entries: TocEntry[]
    }
  | {
      kind: 'frontmatter'
      /** 原始 YAML 前置元数据块（含首尾 `---` 分隔符）。 */
      source: string
    }
  | {
      kind: 'hr'
      /** 分隔线源码（如 `---`）。 */
      source: string
    }
  | { kind: 'list'; ordered: boolean; items: ListItem[]; /** 来自 HTML `<ul>`/`<ol>` 时的原始 HTML 块，用于还原源码 */ htmlSource?: string }
  | { kind: 'mermaid'; source: string; image: MermaidImage | null }
  | { kind: 'markmap'; source: string; image: EmbeddedImage | null }
  | {
      kind: 'image'
      /** 原始 Markdown 图片语法或 HTML `<img>` 标签。 */
      source: string
      /** 图片路径（相对 Markdown 文件或绝对路径）。 */
      src: string
      alt: string
      title?: string
      /** HTML `<img width>` / style width 指定的显示宽度（px）。 */
      width?: number
      /** HTML `<img height>` / style height 指定的显示高度（px）。 */
      height?: number
      /** HTML `<img align>` 指定的对齐方式；未指定时按原有居中渲染。 */
      align?: 'left' | 'center' | 'right'
      /** 宿主解析本地图片后填充；未解析时为 null，由 builder 写入占位图。 */
      image: EmbeddedImage | null
    }
  /** `rows[r][c]`；第一行视为表头。 */
  | { kind: 'table'; rows: Inline[][]; /** 来自 HTML `<table>` 时的原始 HTML 块，用于还原源码 */ htmlSource?: string }
  | { kind: 'math'; display: boolean; source: string; tex: string; html: string }

export const ONE_NAMESPACE = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
