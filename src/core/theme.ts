/**
 * 主题模型：BASE_THEME 是只依赖 OneNote 默认值与必要结构的最小底层外观；
 * DEFAULT_THEME 是当前外观（外置默认主题），由 BASE_THEME 合并覆盖项得到。
 *
 * 所有写入 OneNote 页面 XML / HTML 的样式值都从解析后的主题对象读取，
 * 不在各渲染函数里散落硬编码。
 */

export interface QuickStyleTheme {
  name: string
  fontColor: string
  highlightColor: string
  font: string
  fontSize: string
  spaceBefore: string
  spaceAfter: string
  bold?: boolean
  italic?: boolean
}

export interface InlineTheme {
  heading: string
  strong: string
  em: string
  strikethrough: string
  underline: string
  superscript: string
  subscript: string
  kbd: string
}

export interface TagDefTheme {
  index: string
  type: string
  symbol: string
  fontColor: string
  highlightColor: string
  name: string
}

export interface FontMetaTheme {
  fontSize: string
  color: string
  lang: string
  font: string
}

export interface PageTheme {
  tagDef: TagDefTheme
  /** 页面级 `omk-font` 元数据；为 null 时不写。 */
  fontMeta: FontMetaTheme | null
  /** 是否输出 `PAGE_STYLE_META` 中那组页面级样式规则（当前外置默认主题为 true，底层为 false）。 */
  emitStyleMeta: boolean
  linkStyle: string
  indents: { levels: string[]; indent: string }
  position: { x: string; y: string; z: string }
  size: { width: string; height: string }
  outlineChildLayout: { listSpacing: string; listAlignment: string }
}

export interface LayoutTheme {
  /** 普通段落 / 表格单元格 / 引用段落使用的 OE 间距。 */
  oe: { spaceBefore: string; spaceAfter: string; spaceBetween: string }
  /** 按标题级别配置；缺省时不写段距属性，交给 OneNote 默认。 */
  heading: Record<number, { before: string; between: string }>
  list: {
    nested: { listSpacing: string; listAlignment: string }
    ordered: { numberSequence: string; numberFormat: string; text: string }
    bullet: string
  }
  code: {
    blockSpacing: { spaceBefore: string; spaceAfter: string }
    lineSpacing: string
    tableLayoutAfter: string
    pageMeta: { spaceBetween: string; spaceAfter: string; spaceBefore: string }
  }
  quote: {
    blockSpacing: { spaceBefore: string; spaceBeforeNested: string; spaceAfter: string }
    tableLayoutAfter: string
    bordersVisible: boolean
    nestedBordersVisible: boolean
    pageMeta: { spaceBetween: string; spaceAfter: string; spaceBefore: string; nestedSpaceBefore: string }
  }
  table: {
    blockSpacing: { spaceBefore: string; spaceAfter: string }
    bordersVisible: boolean
  }
  columns: {
    singleCell: string
    /** 嵌套引用每加深一层缩小的宽度（pt），避免子表格撑宽外层引用。 */
    quoteNestedStep: string
    toc: string
    table: string
  }
  math: {
    blockSpacing: { spaceBefore: string; spaceAfter: string; spaceBetween: string }
  }
  toc: {
    entrySpacing: { spaceBefore: string; spaceAfter: string; spaceBetween: string }
    tableLayoutAfter: string
    meetingContentType: string
    pageMetaBackground: string
  }
  hr: {
    spacing: { spaceBefore: string; spaceAfter: string }
    width: string
    height: string
  }
  image: {
    blockSpacing: { spaceBefore: string; spaceAfter: string }
  }
}

export interface MarkdownAddInTheme {
  id: string
  /**
   * 标题输出方式：
   * - `native`：使用 OneNote 内置 Heading 1–6 的 QuickStyleDef（h1–h6）默认样式；
   * - `quick-style`：使用 h1/h2 QuickStyleDef + 内联标题样式（当前外置默认主题）。
   */
  headingMode: 'native' | 'quick-style'
  font: {
    bodyFamily: string
    bodySize: string
    bodyLineHeight: string
    headingFamily: string
    headingSizes: Record<number, string>
    listMarkerFont: string
    listMarkerSize: string
    codeFamily: string
    inlineCodeSize: string
    tocFamily: string
    mathPadFamily: string
  }
  color: {
    text: string
    codeBackground: string
    codeTextColor: string
    quoteBackground: string
    inlineCodeText: string
    inlineCodeBackground: string
    htmlMarkBackground: string
    markHighlightBackground: string
    markHighlightMso: string
  }
  inline: InlineTheme
  codeHighlight: {
    /** Shiki 主题 id；为空表示不使用语法高亮，按纯文本输出。 */
    shikiTheme: string
  }
  layout: LayoutTheme
  quickStyles: QuickStyleTheme[]
  page: PageTheme
}

export type DeepPartial<T> = T extends (infer U)[]
  ? U[]
  : T extends object
    ? { [K in keyof T]?: DeepPartial<T[K]> }
    : T

const BASE_QUICK_STYLES: QuickStyleTheme[] = [
  // OneNote 新建页默认 PageTitle / Normal(p) 实测值
  { name: 'PageTitle', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri Light', fontSize: '20.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  // OneNote 内置 Heading 1–6 的默认 QuickStyleDef（由 OneNote 中手动应用“标题 1–6”实测读回）
  { name: 'h1', fontColor: '#1E4E79', highlightColor: 'automatic', font: 'Calibri', fontSize: '16.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'h2', fontColor: '#2E75B5', highlightColor: 'automatic', font: 'Calibri', fontSize: '14.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'ul > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'ol > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'ul > .task-list-item > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'blockquote > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'pre > span', fontColor: 'automatic', highlightColor: 'automatic', font: 'Consolas', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'thead > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0', bold: true },
  { name: 'tr:nth-child(odd) > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'tr:nth-child(even) > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: '.math-block', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'h3', fontColor: '#5B9BD5', highlightColor: 'automatic', font: 'Calibri', fontSize: '12.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'h4', fontColor: '#5B9BD5', highlightColor: 'automatic', font: 'Calibri', fontSize: '12.0', spaceBefore: '0.0', spaceAfter: '0.0', italic: true },
  { name: 'h5', fontColor: '#2E75B5', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'h6', fontColor: '#2E75B5', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0', italic: true },
]

const BASE_INLINE: InlineTheme = {
  heading: 'font-weight:bold',
  strong: 'font-weight:bold',
  em: 'font-style:italic',
  strikethrough: 'text-decoration:line-through',
  underline: 'text-decoration:underline',
  superscript: 'vertical-align:super',
  subscript: 'vertical-align:sub',
  kbd: '',
}

/** 最小底层外观：只提供结构/语义必需值，其余尽量交给 OneNote 默认样式。 */
export const BASE_THEME: MarkdownAddInTheme = {
  id: 'base',
  headingMode: 'native',
  font: {
    bodyFamily: '',
    bodySize: '',
    bodyLineHeight: '',
    headingFamily: '',
    headingSizes: {},
    listMarkerFont: 'Calibri',
    listMarkerSize: '11.0',
    codeFamily: 'Consolas',
    inlineCodeSize: '',
    tocFamily: '',
    mathPadFamily: "'Calibri'",
  },
  color: {
    text: 'automatic',
    codeBackground: '',
    codeTextColor: '',
    quoteBackground: '',
    inlineCodeText: '',
    inlineCodeBackground: '',
    htmlMarkBackground: '#ffff00',
    markHighlightBackground: 'yellow',
    markHighlightMso: 'yellow',
  },
  inline: BASE_INLINE,
  codeHighlight: { shikiTheme: '' },
  layout: {
    oe: { spaceBefore: '', spaceAfter: '', spaceBetween: '' },
    heading: {},
    list: {
      nested: { listSpacing: '', listAlignment: '' },
      ordered: { numberSequence: '0', numberFormat: '##.', text: '1.' },
      bullet: '2',
    },
    code: {
      blockSpacing: { spaceBefore: '', spaceAfter: '' },
      lineSpacing: '',
      tableLayoutAfter: '',
      pageMeta: { spaceBetween: '', spaceAfter: '', spaceBefore: '' },
    },
    quote: {
      blockSpacing: { spaceBefore: '', spaceBeforeNested: '', spaceAfter: '' },
      tableLayoutAfter: '',
      bordersVisible: true,
      nestedBordersVisible: true,
      pageMeta: { spaceBetween: '', spaceAfter: '', spaceBefore: '', nestedSpaceBefore: '' },
    },
    table: {
      blockSpacing: { spaceBefore: '', spaceAfter: '' },
      bordersVisible: true,
    },
    columns: { singleCell: '534.0', quoteNestedStep: '20.0', toc: '529.0', table: '120.0' },
    math: { blockSpacing: { spaceBefore: '', spaceAfter: '', spaceBetween: '' } },
    toc: {
      entrySpacing: { spaceBefore: '', spaceAfter: '', spaceBetween: '' },
      tableLayoutAfter: '',
      meetingContentType: '13',
      pageMetaBackground: 'none',
    },
    hr: {
      spacing: { spaceBefore: '', spaceAfter: '' },
      width: '534.0',
      height: '0.800000011920929',
    },
    image: { blockSpacing: { spaceBefore: '', spaceAfter: '' } },
  },
  quickStyles: BASE_QUICK_STYLES,
  page: {
    tagDef: { index: '0', type: '99', symbol: '3', fontColor: 'automatic', highlightColor: 'none', name: 'To Do' },
    fontMeta: null,
    emitStyleMeta: false,
    linkStyle: '',
    indents: { levels: ['1', '2', '3', '4'], indent: '22.0' },
    position: { x: '36.0', y: '122.400001525879', z: '0' },
    size: { width: '540.0', height: '714.166259765625' },
    outlineChildLayout: { listSpacing: '5.0', listAlignment: 'left' },
  },
}

/** 当前外置默认外观的 QuickStyleDef（与底层默认值解耦，保证默认输出不变）。 */
const DEFAULT_QUICK_STYLES: QuickStyleTheme[] = [
  { name: 'PageTitle', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '20.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.200000002980232', spaceAfter: '0.200000002980232' },
  { name: 'h1', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '22.0', spaceBefore: '0.400000005960464', spaceAfter: '0.400000005960464', bold: true },
  { name: 'h2', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '19.0', spaceBefore: '0.400000005960464', spaceAfter: '0.400000005960464', bold: true },
  { name: 'ul > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.200000002980232', spaceAfter: '0.200000002980232' },
  { name: 'ol > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.200000002980232', spaceAfter: '0.200000002980232' },
  { name: 'ul > .task-list-item > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.217391297221184', spaceAfter: '0.217391297221184' },
  { name: 'blockquote > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.200000002980232', spaceAfter: '0.200000002980232' },
  { name: 'pre > span', fontColor: '#C9D1D9', highlightColor: 'automatic', font: 'Consolas', fontSize: '11.0', spaceBefore: '0.0', spaceAfter: '0.0' },
  { name: 'thead > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.200000002980232', spaceAfter: '0.200000002980232', bold: true },
  { name: 'tr:nth-child(odd) > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.200000002980232', spaceAfter: '0.200000002980232' },
  { name: 'tr:nth-child(even) > p', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.200000002980232', spaceAfter: '0.200000002980232' },
  { name: '.math-block', fontColor: 'automatic', highlightColor: 'automatic', font: 'Calibri', fontSize: '11.0', spaceBefore: '0.319999992847443', spaceAfter: '0.319999992847443' },
]

/** 当前外观的覆盖项：完整描述现在程序里写死的视觉外观。 */
export const DEFAULT_THEME_OVERRIDES: DeepPartial<MarkdownAddInTheme> = {
  id: 'default',
  headingMode: 'quick-style',
  font: {
    bodyFamily: "'Microsoft YaHei'",
    bodySize: '11.0pt',
    bodyLineHeight: '16pt',
    headingFamily: "'Microsoft YaHei'",
    headingSizes: { 1: '22.0pt', 2: '19.25pt', 3: '16.5pt', 4: '14.0pt', 5: '12.0pt', 6: '11.0pt' },
    inlineCodeSize: '9.9pt',
    tocFamily: '"Microsoft YaHei"',
  },
  color: {
    codeBackground: '#0D1117',
    codeTextColor: '#C9D1D9',
    quoteBackground: '#E2F5FE',
    inlineCodeText: '#C7254E',
    inlineCodeBackground: '#F9F2F4',
  },
  codeHighlight: { shikiTheme: 'github-dark' },
  layout: {
    oe: { spaceBefore: '5.5', spaceAfter: '5.5', spaceBetween: '16.0' },
    heading: {
      1: { before: '17.60000038146973', between: '22.0' },
      2: { before: '15.39999961853027', between: '19.0' },
      3: { before: '12.100000381469727', between: '16.5' },
      4: { before: '10.399999618530273', between: '14.0' },
      5: { before: '8.800000190734863', between: '12.0' },
      6: { before: '8.800000190734863', between: '11.0' },
    },
    list: { nested: { listSpacing: '5.0', listAlignment: 'left' } },
    code: {
      blockSpacing: { spaceBefore: '8.8', spaceAfter: '8.8' },
      lineSpacing: '14.0',
      tableLayoutAfter: '1280.0',
      pageMeta: { spaceBetween: '16.5', spaceAfter: '8.8', spaceBefore: '8.8' },
    },
    quote: {
      blockSpacing: { spaceBefore: '8.8', spaceBeforeNested: '5.5', spaceAfter: '8.8' },
      tableLayoutAfter: '12.0',
      bordersVisible: false,
      nestedBordersVisible: true,
      pageMeta: { spaceBetween: '16.5', spaceAfter: '8.8', spaceBefore: '8.8', nestedSpaceBefore: '5.5' },
    },
    table: { blockSpacing: { spaceBefore: '8.8', spaceAfter: '8.8' }, bordersVisible: true },
    math: { blockSpacing: { spaceBefore: '8.8', spaceAfter: '8.8', spaceBetween: '16.0' } },
    toc: {
      entrySpacing: { spaceBefore: '7.200000286102295', spaceAfter: '2.0', spaceBetween: '16.0' },
      tableLayoutAfter: '13.0',
      meetingContentType: '13',
      pageMetaBackground: 'none',
    },
    hr: { spacing: { spaceBefore: '22.0', spaceAfter: '22.0' } },
    image: { blockSpacing: { spaceBefore: '8.8', spaceAfter: '8.8' } },
  },
  quickStyles: DEFAULT_QUICK_STYLES,
  page: {
    fontMeta: { fontSize: '11pt', color: 'automatic', lang: '', font: 'Calibri' },
    emitStyleMeta: true,
    linkStyle: '',
  },
}

export function resolveTheme(
  overrides?: DeepPartial<MarkdownAddInTheme>,
  base: MarkdownAddInTheme = BASE_THEME,
): MarkdownAddInTheme {
  if (!overrides) return cloneTheme(base)
  return mergeValue(base, overrides)
}

function isPlainObject(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null && !Array.isArray(value)
}

function mergeValue<T>(base: T, overrides: unknown): T {
  if (Array.isArray(overrides)) return [...overrides] as T
  if (!isPlainObject(base) || !isPlainObject(overrides)) return overrides as T
  const result: Record<string, unknown> = { ...base }
  for (const [key, value] of Object.entries(overrides)) {
    if (value === undefined) continue
    result[key] = mergeValue((base as Record<string, unknown>)[key], value)
  }
  return result as T
}

function cloneTheme(theme: MarkdownAddInTheme): MarkdownAddInTheme {
  return mergeValue(theme, {})
}

/** 当前外置默认主题：由最小底层 + 当前外观覆盖项解析得到。 */
export const DEFAULT_THEME: MarkdownAddInTheme = resolveTheme(DEFAULT_THEME_OVERRIDES)
// export const DEFAULT_THEME: MarkdownAddInTheme = resolveTheme({})

export function findQuickStyle(theme: MarkdownAddInTheme, name: string): QuickStyleTheme | undefined {
  return theme.quickStyles.find((style) => style.name === name)
}

/** 正文样式字符串（写入 one:OE/@style）；主题缺省时返回空串，由调用方省略该属性。 */
export function bodyStyle(theme: MarkdownAddInTheme): string {
  const { bodyLineHeight, bodyFamily, bodySize } = theme.font
  if (!bodyLineHeight && !bodyFamily && !bodySize) return ''
  const parts: string[] = []
  if (bodyLineHeight) parts.push(`line-height:${bodyLineHeight}`)
  if (bodyFamily) parts.push(`font-family:${bodyFamily}`)
  if (bodySize) parts.push(`font-size:${bodySize}`)
  if (bodyLineHeight && bodyFamily && bodySize) return `${parts[0]};${parts[1]};\n${parts[2]}`
  return parts.join(';')
}

/** 标题内联样式字符串；底层主题缺省时返回空串，不写 style 属性。 */
export function headingStyle(theme: MarkdownAddInTheme, level: number): string {
  const family = theme.font.headingFamily
  const size = theme.font.headingSizes[level] ?? theme.font.headingSizes[6] ?? ''
  if (!family && !size) return ''
  const parts: string[] = []
  if (family) parts.push(`font-family:${family}`)
  if (size) parts.push(`font-size:${size}`)
  if (family && size) return `${parts[0]};\n${parts[1]}`
  return parts.join(';')
}

/** 行内代码样式；按当前输出顺序拼接。 */
export function inlineCodeStyle(theme: MarkdownAddInTheme): string {
  const parts: string[] = []
  if (theme.font.codeFamily) parts.push(`font-family:'${theme.font.codeFamily}'`)
  if (theme.color.inlineCodeText) parts.push(`color:${theme.color.inlineCodeText}`)
  if (theme.font.inlineCodeSize) parts.push(`font-size:${theme.font.inlineCodeSize}`)
  if (theme.color.inlineCodeBackground) parts.push(`background:${theme.color.inlineCodeBackground}`)
  return parts.join(';')
}

export function inlineTtStyle(theme: MarkdownAddInTheme): string {
  const parts: string[] = []
  if (theme.font.codeFamily) parts.push(`font-family:'${theme.font.codeFamily}'`)
  if (theme.font.inlineCodeSize) parts.push(`font-size:${theme.font.inlineCodeSize}`)
  return parts.join(';')
}

export function markStyle(theme: MarkdownAddInTheme): string {
  return `background:${theme.color.markHighlightBackground};mso-highlight:${theme.color.markHighlightMso}`
}

export function htmlMarkStyle(theme: MarkdownAddInTheme): string {
  return `background:${theme.color.htmlMarkBackground}`
}

export function mathPadStyle(theme: MarkdownAddInTheme): string {
  return theme.font.mathPadFamily ? `font-family:${theme.font.mathPadFamily}` : ''
}

export function codeFallbackStyle(theme: MarkdownAddInTheme): string {
  const parts: string[] = []
  if (theme.font.codeFamily) parts.push(`font-family:'${theme.font.codeFamily}'`)
  if (theme.color.codeTextColor) parts.push(`color:${theme.color.codeTextColor}`)
  return parts.join(';')
}
