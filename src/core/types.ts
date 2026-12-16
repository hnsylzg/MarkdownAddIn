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

export interface ListItem {
  source: string
  html: string
  /** 本项自身的标记类型；混排的有序/无序/任务列表按项分别记录。 */
  ordered?: boolean
  /** 存在时表示任务项，对应 `<one:Tag index="0" completed="..."/>`。 */
  task?: { done: boolean }
  /** 嵌套子项，对应 `<one:OEChildren>`。 */
  children: ListItem[]
}

/** Mermaid 渲染后的位图；base64 不含 data URL 前缀。 */
export interface MermaidImage {
  format: 'png' | 'svg'
  data: string
  width: number
  height: number
}

export type MdNode =
  | {
      kind: 'paragraph'
      source: string
      /** 不含列表标记、引用前缀与缩进的行内 Markdown；列表项与引用段落的 `omk-source` 使用它。 */
      text: string
      html: string
    }
  | {
      kind: 'heading'
      level: number
      source: string
      html: string
      /** 可选：把后续内容作为该标题的子节点（OneNote 大纲层级）。 */
      children: MdNode[]
    }
  | { kind: 'code'; lang: string; lines: Inline[] }
  | {
      kind: 'blockquote'
      paragraphs: Inline[]
      /** 引用块内的列表、代码块等子块；段落放在 `paragraphs` 中。 */
      children: MdNode[]
    }
  | { kind: 'list'; ordered: boolean; items: ListItem[] }
  | { kind: 'mermaid'; source: string; image: MermaidImage | null }
  /** `rows[r][c]`；第一行视为表头。 */
  | { kind: 'table'; rows: Inline[][] }
  | { kind: 'math'; display: boolean; source: string; tex: string; html: string }

export const ONE_NAMESPACE = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
