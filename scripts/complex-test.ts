/**
 * 复杂元素与边缘语法测试（不进入打包产物）。
 *   npx tsx scripts/complex-test.ts
 */
import assert from 'node:assert/strict'
import { JSDOM } from 'jsdom'
import { markdownToNodes, nodesToPreviewHtml } from '../src/core/markdown'
import { mermaidDisplaySize, mermaidSvgSize } from '../src/core/mermaid'
import { buildPageXml } from '../src/core/xmlBuilder'
import { parseOneNotePage } from '../src/core/xmlParser'
import type { MdNode } from '../src/core/types'

const dom = new JSDOM('')
const parse = (xml: string): Document => new dom.window.DOMParser().parseFromString(xml, 'application/xml') as unknown as Document
const pageId = '{22222222-2222-4222-8222-222222222222}{1}{B0}'

async function checkRoundTrip(label: string, markdown: string) {
  const nodes: MdNode[] = await markdownToNodes(markdown)
  const xml = buildPageXml(nodes, { pageId, name: 'test' })
  const parsed = parseOneNotePage(xml, parse)
  assert.equal(parsed.warnings.length, 0, `${label}: 出现解析提醒：${parsed.warnings.join('；')}`)
  assert.equal(parsed.markdown, markdown, `${label}: 往返结果不一致\n期望：${JSON.stringify(markdown)}\n实际：${JSON.stringify(parsed.markdown)}`)
  console.log(`${label}: 通过（${nodes.length} 个顶层节点）`)
  return { nodes, xml, parsed }
}

// 1. 多级嵌套列表、任务混排、引用块内嵌列表与行内代码
const nested = `# 标题

- 无序一级
  1. 有序二级
     - 无序三级
  1. 有序二级第二项
- [x] 已完成任务
- 普通项
  - [ ] 嵌套待办

> 引用段落带 \`行内代码\` 与 <标签> & 符号
> - 引用内列表
>   1. 引用内有序子项`
const nestedResult = await checkRoundTrip('嵌套列表/任务/引用', nested)
assert.ok(nestedResult.xml.includes('<one:TagDef index="0" type="99" symbol="3"'), '任务标记应使用 OneNote 原生 To Do 类型（type=99, symbol=3）')
{
  // 顶层列表项必须比普通段落深一层（挂在前面块的 OEChildren 中或列表容器中）；
  // 若与段落同级直接挂在 Outline 下，OneNote 会把列表符号挂在正文列左侧（悬挂）。
  const ns = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
  const directChild = (element: Element, localName: string) =>
    Array.from(element.children).find((child) => child.localName === localName)
  const directOes = (element: Element) =>
    Array.from(element.children).filter((child) => child.localName === 'OE')
  const hasMeta = (element: Element, name: string, content?: string) =>
    Array.from(element.children).some(
      (child) =>
        child.localName === 'Meta' &&
        child.getAttribute('name') === name &&
        (content === undefined || child.getAttribute('content') === content),
    )
  const outlineDepth = (oe: Element): number => {
    let depth = 0
    let node: Element | null = oe.parentElement
    while (node) {
      if (node.localName === 'OEChildren') depth++
      node = node.parentElement
    }
    return depth
  }
  const nestedDoc = parse(nestedResult.xml)
  const nestedRoot = nestedDoc.getElementsByTagNameNS(ns, 'Outline')[0]!.getElementsByTagNameNS(ns, 'OEChildren')[0]!
  const nestedTopOes = directOes(nestedRoot)
  assert.equal(
    nestedTopOes.some((oe) => directChild(oe, 'List') !== undefined),
    false,
    '顶层列表项不应与普通段落同级直接挂在 Outline 下',
  )
  const headingOe = nestedTopOes.find((oe) => hasMeta(oe, 'omk-source', '# 标题'))
  assert.ok(headingOe, '测试前提失败：没有找到标题 OE')
  const nestedListItems = Array.from(nestedDoc.getElementsByTagNameNS(ns, 'OE')).filter((oe) => directChild(oe, 'List') !== undefined)
  assert.ok(nestedListItems.length > 0, '测试前提失败：没有找到列表项')
  assert.ok(
    nestedListItems.every((item) => outlineDepth(item) > outlineDepth(headingOe!)),
    '顶层列表项必须比普通段落至少深一层',
  )

  // 段落后的列表应直接挂在该段落的 OEChildren 里，不额外生成占位容器 OE（否则列表前多出一个空行）
  const plainListXml = buildPageXml(await markdownToNodes('段落甲\n\n- 列表项一\n- 列表项二\n\n段落乙'), { pageId, name: 'test' })
  const plainDoc = parse(plainListXml)
  const plainRoot = plainDoc.getElementsByTagNameNS(ns, 'Outline')[0]!.getElementsByTagNameNS(ns, 'OEChildren')[0]!
  const plainTopOes = directOes(plainRoot)
  assert.equal(
    plainTopOes.filter((oe) => hasMeta(oe, 'omk-type', 'list')).length,
    0,
    '段落后的列表不应生成空的列表容器 OE',
  )
  const plainParagraph = plainTopOes.find((oe) => hasMeta(oe, 'omk-source', '段落甲'))
  assert.ok(plainParagraph, '测试前提失败：没有找到段落甲 OE')
  const plainListChildren = directChild(plainParagraph!, 'OEChildren')
  assert.ok(
    plainListChildren && directOes(plainListChildren).some((oe) => directChild(oe, 'List') !== undefined),
    '段落后的列表项应挂在前一段落的 OEChildren 中',
  )
  assert.equal(parseOneNotePage(plainListXml, parse).markdown, '段落甲\n\n- 列表项一\n- 列表项二\n\n段落乙', '段落与列表往返结果不一致')

  // 页面开头的列表没有前驱块时退回列表容器，仍保持一层缩进
  const leadingXml = buildPageXml(await markdownToNodes('- 开头列表一\n- 开头列表二'), { pageId, name: 'test' })
  const leadingDoc = parse(leadingXml)
  const leadingRoot = leadingDoc.getElementsByTagNameNS(ns, 'Outline')[0]!.getElementsByTagNameNS(ns, 'OEChildren')[0]!
  const leadingContainer = directOes(leadingRoot).find((oe) => hasMeta(oe, 'omk-type', 'list'))
  assert.ok(leadingContainer, '页面开头的列表应包在 omk-type=list 容器 OE 中')
  const leadingChildren = directChild(leadingContainer!, 'OEChildren')
  assert.ok(
    leadingChildren && directOes(leadingChildren).some((oe) => directChild(oe, 'List') !== undefined),
    '开头列表容器内应是列表项',
  )
  assert.equal(parseOneNotePage(leadingXml, parse).markdown, '- 开头列表一\n- 开头列表二', '开头列表的 Markdown 往返不一致')

  // 相邻的无序/有序/任务列表块重建后仍按连续列表合并还原，不额外插入空行
  const mixed = ['- 无序一', '1. 有序一', '- [x] 任务'].join('\n')
  const mixedParsed = parseOneNotePage(buildPageXml(await markdownToNodes(mixed), { pageId, name: 'test' }), parse)
  assert.equal(mixedParsed.markdown, mixed, '相邻列表块重新生成后引入了额外空行')

  // 代码块后的列表挂在代码块 OE 的 OEChildren 中，回读时代码块不能把列表项误当成代码行
  const codeList = ['```python', 'print(1)', '```', '', '- 代码后列表'].join('\n')
  const codeListXml = buildPageXml(await markdownToNodes(codeList), { pageId, name: 'test' })
  assert.equal(parseOneNotePage(codeListXml, parse).markdown, codeList, '代码块后的列表还原结果不一致')
}

// 2. 代码块：缩进、空行、XML 特殊字符与 ]]>
const code = [
  '```ts',
  'const ok = 1 < 2 && 3 > 2',
  '  // 两级缩进',
  '  const xml = "</one:T> & ]]>";',
  '',
  'const end = "<tag attr=\'x\'>"',
  '```',
].join('\n')
const codeCase = await checkRoundTrip('代码块空白与转义', code)
const codeNode = codeCase.nodes[0]
assert.equal(codeNode.kind, 'code')
if (codeNode.kind === 'code') {
  assert.equal(codeNode.lines[1].source, '  // 两级缩进', '缩进必须逐字保留')
  assert.equal(codeNode.lines[3].source, '', '空行必须保留')
  assert.ok(codeNode.lines[2].html.includes('&lt;/one:T&gt;'), '< 和 > 必须转义后再进 CDATA')
  assert.ok(codeCase.xml.includes('&lt;/one:T&gt;'), 'omk-source 属性中的 < 必须转义')
  assert.ok(!codeCase.xml.includes('<one:T></one:T>'), '不能有空的 one:T 干扰结构')
}
assert.ok(nodesToPreviewHtml(codeCase.nodes).includes('&lt;/one:T&gt;'))

// 3. 行内公式、块级公式与公式段落中的 XML 特殊字符
const mathMd = [
  '行内公式 $E = mc^2$ 与 <标签> & 符号',
  '',
  '$$ \\int_0^1 x^2\\,dx = \\frac{1}{3} $$',
  '',
  '公式后的普通段落',
].join('\n')
const mathCase = await checkRoundTrip('行内/块级公式往返', mathMd)
assert.ok(mathCase.xml.includes('name="omk-type" content="latex"'), '块级公式缺少 omk-type=latex')
assert.ok(mathCase.xml.includes('[if mathML]'), '公式 XML 缺少 MathML 条件注释')
assert.ok(mathCase.parsed.nodes.some((node) => node.kind === 'math' && node.display), '块级公式节点未还原')
assert.ok(mathCase.parsed.markdown.includes('$E = mc^2$'), '行内公式源码丢失')

// 4. 四级嵌套列表：无序/有序/任务标记混排
const deepList = [
  '# 深层列表',
  '',
  '- 一级无序',
  '  1. 二级有序',
  '     - 三级无序',
  '       - [x] 四级任务',
  '     - 三级第二项',
  '  1. 二级第二项',
  '- [ ] 一级待办',
].join('\n')
await checkRoundTrip('四级嵌套列表与任务混排', deepList)

// 5. 表格单元格中的 <、>、& 必须逐字还原
const tableMd = [
  '| A < B | C & D |',
  '| --- | --- |',
  '| 1 > 0 | 完成 |',
].join('\n')
const tableCase = await checkRoundTrip('表格特殊字符', tableMd)
assert.ok(tableCase.xml.includes('&lt;'), '表格源码中的 < 未转义进 XML')
assert.ok(tableCase.xml.includes('&amp;'), '表格源码中的 & 未转义进 XML')

// 6. Mermaid：前端渲染的 PNG Base64 写入 one:Image，源码可还原
const mermaidSource = 'graph TD\n  A[开始] --> B{判断}\n  B -->|是| C[结束]'
const mermaidNodes: MdNode[] = [
  {
    kind: 'mermaid',
    source: mermaidSource,
    image: { format: 'png', data: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB', width: 640, height: 360 },
  },
]
assert.equal((await markdownToNodes('```mermaid\n' + mermaidSource + '\n```'))[0]?.kind, 'mermaid')
const mermaidXml = buildPageXml(mermaidNodes, { pageId, name: 'test' })
assert.ok(mermaidXml.includes('name="omk-type" content="mermaid"'), '缺少 omk-type=mermaid')
assert.ok(mermaidXml.includes('<one:Image'), '缺少 one:Image 节点')
assert.ok(mermaidXml.includes('<one:Data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB</one:Data>'), '图片 base64 未写入')
assert.ok(mermaidXml.includes('content="graph TD&#xA;'), 'omk-source 未用字符引用保存多行源码')
const parsedMermaid = parseOneNotePage(mermaidXml, parse)
assert.deepEqual(parsedMermaid.nodes[0], mermaidNodes[0], 'Mermaid 节点读回不一致')
assert.ok(parsedMermaid.markdown.startsWith('```mermaid\n'), '未还原为可二次编辑的 Mermaid 代码块')

// Mermaid SVG 尺寸：width/height 为百分比时取 viewBox，避免所有图表被当成正方形
assert.deepEqual(
  mermaidSvgSize('<svg id="m" width="100%" style="max-width: 296.5px;" viewBox="-8 -8 296.5 222.5" xmlns="http://www.w3.org/2000/svg"></svg>'),
  { width: 296.5, height: 222.5 },
  '百分比 width/height 应回退到 viewBox',
)
assert.deepEqual(
  mermaidSvgSize('<svg width="480px" height="240px" xmlns="http://www.w3.org/2000/svg"></svg>'),
  { width: 480, height: 240 },
  '无 viewBox 时应使用绝对 width/height',
)
// CSS 像素转 OneNote point，并按版心宽度等比缩放
assert.deepEqual(mermaidDisplaySize(480, 240), { width: 360, height: 180 })
assert.deepEqual(mermaidDisplaySize(296.5, 222.5), { width: 222.4, height: 166.9 })
assert.deepEqual(mermaidDisplaySize(1600, 800), { width: 520, height: 260 }, '超宽图表应等比缩到版心宽度')
console.log('Mermaid 图表节点: 通过')

console.log('全部复杂用例通过')
