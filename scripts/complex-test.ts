/**
 * 复杂元素与边缘语法测试（不进入打包产物）。
 *   npx tsx scripts/complex-test.ts
 */
import assert from 'node:assert/strict'
import { JSDOM } from 'jsdom'
import { markdownToNodes, nodesToPreviewHtml } from '../src/core/markdown'
import { ensureSvgNamespaces, mermaidDisplaySize, mermaidSvgSize, renderMermaidNodes } from '../src/core/mermaid'
import { markmapDisplaySize, renderMarkmap } from '../src/core/markmap'
import { BASE_THEME, buildPageXml, QS, TOC_LINK_PLACEHOLDER_PREFIX } from '../src/core/xmlBuilder'

const TOC_PLACEHOLDER = TOC_LINK_PLACEHOLDER_PREFIX
import { parseOneNotePage } from '../src/core/xmlParser'
import type { EmbeddedImage, MdNode } from '../src/core/types'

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

  // 源码中用空行分隔的无序/有序列表，还原时必须保留中间空行
  const separatedLists = [
    '- 无序列表第一项',
    '- 无序列表第二项，稍微长一点，看看换行后的缩进',
    '- 无序列表第三项',
    '',
    '1. 有序列表第一项',
    '1. 有序列表第二项',
    '1. 有序列表第三项',
  ].join('\n')
  const separatedParsed = parseOneNotePage(buildPageXml(await markdownToNodes(separatedLists), { pageId, name: 'test' }), parse)
  assert.equal(separatedParsed.markdown, separatedLists, '空行分隔的列表还原时丢失了空行')
  // 同一个松散列表内，空行分隔的列表项之间也要保留空行
  const looseListMd = '- 第一项\n\n- 第二项'
  assert.equal(
    parseOneNotePage(buildPageXml(await markdownToNodes(looseListMd), { pageId, name: 'test' }), parse).markdown,
    looseListMd,
    '松散列表项之间的空行还原时丢失',
  )

  // 引用块内段落与标题/嵌套引用交错时顺序不能改变，标题源码不能重复带 `> ` 前缀
  const quoteOrderMd = ['> ###### 标题六', '>', '> 段落内容', '>', '> > 嵌套引用', '>', '> ##### 标题五'].join('\n')
  const quoteOrderParsed = parseOneNotePage(buildPageXml(await markdownToNodes(quoteOrderMd), { pageId, name: 'test' }), parse)
  const quoteOrderMarkdown = quoteOrderParsed.markdown
  const order = ['###### 标题六', '段落内容', '嵌套引用', '##### 标题五'].map((text) => quoteOrderMarkdown.indexOf(text))
  assert.ok(order.every((index) => index >= 0), '引用块内容缺失')
  assert.ok(order.every((index, i) => i === 0 || order[i - 1]! < index), '引用块内块顺序错误')
  assert.ok(!quoteOrderMarkdown.includes('> > ######'), '引用内标题源码重复带上了 > 前缀')

  // 引用块内同一列表项下连续的多个子列表（无序 + 有序）不能丢失后面的列表
  const quoteListMd = ['> + 充分等等', '>   + 子项一', '>   + 子项二', '>   1. 有序一', '>   2. 有序二'].join('\n')
  const quoteListParsed = parseOneNotePage(buildPageXml(await markdownToNodes(quoteListMd), { pageId, name: 'test' }), parse)
  for (const text of ['充分等等', '子项一', '子项二', '有序一', '有序二']) {
    assert.ok(quoteListParsed.markdown.includes(text), `引用块内子列表内容丢失：${text}`)
  }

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

// 2.0.1) 列表项内的代码块不能按整页宽度生成：列表项及其子块都有 OEChildren 缩进，
// 表格宽度必须扣除缩进，否则会超出正文列并撑宽页面
{
  const oneNs = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
  const codeTableWidth = (xml: string): string | null => {
    const doc = parse(xml)
    const table = Array.from(doc.getElementsByTagNameNS(oneNs, 'Table')).find((candidate) => {
      const cell = candidate.getElementsByTagNameNS(oneNs, 'Cell')[0]
      return cell?.getAttribute('shadingColor') === '#0D1117'
    })
    return table?.getElementsByTagNameNS(oneNs, 'Column')[0]?.getAttribute('width') ?? null
  }
  const topLevelCodeXml = buildPageXml(await markdownToNodes('```js\nconst answer = 42\n```'), { pageId, name: 'test' })
  assert.equal(codeTableWidth(topLevelCodeXml), '534.0', '顶层代码块应保持整页宽度')
  const listCodeMd = ['- 带普通代码块：', '', '  ```js', '  const answer = 42', '  ```'].join('\n')
  const listCodeXml = buildPageXml(await markdownToNodes(listCodeMd), { pageId, name: 'test' })
  assert.equal(
    codeTableWidth(listCodeXml),
    '490.0',
    '列表项内代码块应扣除两级 OEChildren 缩进（22 × 2），不能撑宽页面',
  )
  const nestedListCodeMd = ['- 外层', '  - 内层', '', '    ```js', '    const answer = 42', '    ```'].join('\n')
  const nestedListCodeXml = buildPageXml(await markdownToNodes(nestedListCodeMd), { pageId, name: 'test' })
  assert.equal(
    codeTableWidth(nestedListCodeXml),
    '468.0',
    '嵌套列表项内代码块应按列表层级继续扣除缩进',
  )
  const quoteListCodeMd = ['> - 引用内列表', '>', '>   ```js', '>   const answer = 42', '>   ```'].join('\n')
  const quoteListCodeXml = buildPageXml(await markdownToNodes(quoteListCodeMd), { pageId, name: 'test' })
  assert.equal(
    codeTableWidth(quoteListCodeXml),
    '470.0',
    '引用内列表的代码块应同时扣除引用内边距和列表缩进',
  )
}

// 2.0.2) 列表项内其它带固定尺寸的块也要扣除 OEChildren 缩进（顶层可用宽度 534pt，两级缩进共扣 44pt）
{
  const oneNs = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
  const testImage: EmbeddedImage = {
    format: 'png',
    data: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB',
    width: 640,
    height: 360,
  }
  const buildListBlockXml = async (markdown: string): Promise<string> =>
    buildPageXml(await markdownToNodes(markdown), { pageId, name: 'test' })
  const setListItemBlockImage = (nodes: MdNode[], image: EmbeddedImage): void => {
    const list = nodes[0]
    assert.equal(list?.kind, 'list', '测试前提：节点应为列表')
    if (list?.kind !== 'list') return
    const block = list.items[0]?.blocks?.[0]
    assert.ok(block?.kind === 'node', '测试前提：列表项首个附加块应为节点')
    if (block?.kind !== 'node') return
    const child = block.node
    assert.ok(
      child.kind === 'image' || child.kind === 'mermaid' || child.kind === 'markmap',
      `测试前提：附加块应为图片/图表，实际为 ${child.kind}`,
    )
    if (child.kind === 'image' || child.kind === 'mermaid' || child.kind === 'markmap') child.image = image
  }
  const blockSize = (xml: string, type: string): [string | null, string | null] => {
    const doc = parse(xml)
    const oe = Array.from(doc.getElementsByTagNameNS(oneNs, 'OE')).find((candidate) =>
      Array.from(candidate.children).some(
        (child) =>
          child.localName === 'Meta' &&
          child.getAttribute('name') === 'omk-type' &&
          child.getAttribute('content') === type,
      ),
    )
    assert.ok(oe, `测试前提：没有找到 omk-type=${type} 的 OE`)
    const size = oe?.getElementsByTagNameNS(oneNs, 'Size')[0]
    return [size?.getAttribute('width') ?? null, size?.getAttribute('height') ?? null]
  }

  // 表格：5 列基础总宽 600pt 超出列表内可用宽度 490pt，应均分为 98pt/列
  const listTableXml = await buildListBlockXml(
    ['- 列表内表格：', '', '  | A | B | C | D | E |', '  | - | - | - | - | - |', '  | 1 | 2 | 3 | 4 | 5 |'].join('\n'),
  )
  const listTableColumns = Array.from(parse(listTableXml).getElementsByTagNameNS(oneNs, 'Column'))
  assert.equal(listTableColumns.length, 5, '测试前提：应生成 5 列表格')
  assert.ok(
    listTableColumns.every((column) => column.getAttribute('width') === '98.0'),
    '列表项内表格列宽应缩到列表内可用宽度（98.0 × 5 = 490）',
  )

  // 引用块：单格表格列宽应为 490pt
  const listQuoteXml = await buildListBlockXml('- 列表内引用：\n\n  > 引用内容')
  const listQuoteTable = parse(listQuoteXml).getElementsByTagNameNS(oneNs, 'Table')[0]
  assert.equal(
    listQuoteTable?.getElementsByTagNameNS(oneNs, 'Column')[0]?.getAttribute('width'),
    '490.0',
    '列表项内引用表格应扣除列表缩进',
  )

  // 目录：表格基础宽度 529pt，扣除 44pt 后应为 485pt
  const listTocXml = await buildListBlockXml('- 列表内目录：\n\n  [toc]')
  const listTocTable = parse(listTocXml).getElementsByTagNameNS(oneNs, 'Table')[0]
  assert.equal(
    listTocTable?.getElementsByTagNameNS(oneNs, 'Column')[0]?.getAttribute('width'),
    '485.0',
    '列表项内目录表格应扣除列表缩进',
  )

  // 分隔线：图片宽度应由 534pt 缩到 490pt
  const listHrXml = await buildListBlockXml('- 列表内分隔线：\n\n  ---')
  assert.deepEqual(blockSize(listHrXml, 'hr'), ['490.0', '0.800000011920929'], '列表项内分隔线应扣除列表缩进')

  // 图片：640×360 应等比缩到 490×275.6
  const listImageNodes = await markdownToNodes('- 列表内图片：\n\n  ![大图](assets/logo.png)')
  setListItemBlockImage(listImageNodes, testImage)
  const listImageXml = buildPageXml(listImageNodes, { pageId, name: 'test' })
  assert.deepEqual(blockSize(listImageXml, 'image'), ['490', '275.6'], '列表项内图片应等比缩到列表内可用宽度')

  // Mermaid：520×260 应等比缩到 490×245
  const listMermaidNodes = await markdownToNodes('- 列表内图表：\n\n  ```mermaid\n  graph TD\n  A-->B\n  ```')
  setListItemBlockImage(listMermaidNodes, { ...testImage, width: 520, height: 260 })
  const listMermaidXml = buildPageXml(listMermaidNodes, { pageId, name: 'test' })
  assert.deepEqual(blockSize(listMermaidXml, 'mermaid'), ['490', '245'], '列表项内 Mermaid 应等比缩到列表内可用宽度')

  // Markmap：520×260 应等比缩到 490×245
  const listMarkmapNodes = await markdownToNodes('- 列表内导图：\n\n  ```markmap\n  # 根\n  ```')
  setListItemBlockImage(listMarkmapNodes, { ...testImage, width: 520, height: 260 })
  const listMarkmapXml = buildPageXml(listMarkmapNodes, { pageId, name: 'test' })
  assert.deepEqual(blockSize(listMarkmapXml, 'markmap'), ['490', '245'], '列表项内 Markmap 应等比缩到列表内可用宽度')
}

// 2.1) 常见编程语言的语法高亮（未加载语言会退回单色纯文本）
const commonSyntaxSamples: Array<[string, string]> = [
  ['yaml', 'name: markdown-addin\nenabled: true\nitems:\n  - one\n  - two'],
  ['toml', 'name = "markdown-addin"\nversion = "1.0"\n[section]\nenabled = true'],
  ['ini', '[section]\nname=markdown-addin\nenabled=true'],
  ['diff', '--- a/file.txt\n+++ b/file.txt\n@@ -1 +1 @@\n-old line\n+new line'],
  ['c', '#include <stdio.h>\nint main(void) { printf("hello %d\\n", 1); return 0; }'],
  ['cpp', '#include <iostream>\nclass Demo { public: int value() const { return 42; } };'],
  ['csharp', 'public class Demo { public int Value => 42; }'],
  ['java', 'public class Demo { public static void main(String[] args) { System.out.println("hi"); } }'],
  ['kotlin', 'fun main() { val answer: Int = 42; println("answer=$answer") }'],
  ['go', 'package main\nimport "fmt"\nfunc main() { fmt.Println("hi") }'],
  ['rust', 'fn main() { let answer: i32 = 42; println!("answer={answer}"); }'],
  ['ruby', 'def hello(name)\n  puts "hello #{name}"\nend'],
  ['php', '<?php function hello(string $name): string { return "hello $name"; }'],
  ['sql', 'SELECT id, name FROM users WHERE active = 1 ORDER BY id DESC;'],
  ['lua', 'local function hello(name)\n  print("hello " .. name)\nend'],
  ['dart', 'void main() { final int answer = 42; print("answer=$answer"); }'],
  ['swift', 'func hello(name: String) -> String { return "hello \\(name)" }'],
  ['scala', 'object Demo { def main(args: Array[String]): Unit = println("hi") }'],
  ['r', 'hello <- function(name) { paste("hello", name) }'],
  ['powershell', '$name = "MarkdownAddIn"\nGet-ChildItem -Path . | Where-Object { $_.Name -like "*.md" }'],
  ['bat', '@echo off\nset NAME=MarkdownAddIn\nif "%NAME%"=="MarkdownAddIn" echo ok'],
  ['dockerfile', 'FROM node:20-alpine\nWORKDIR /app\nRUN npm install && npm run build'],
  ['makefile', 'build:\n\tgo build -o app .\n\ntest:\n\tgo test ./...'],
  ['cmake', 'cmake_minimum_required(VERSION 3.20)\nproject(demo)\nadd_executable(demo main.cpp)'],
  ['jsx', 'const App = () => <div className="app">Hello {name}</div>;'],
  ['tsx', 'const App = (props: { name: string }) => <div className="app">{props.name}</div>;'],
  ['vue', '<template><div :class="active">{{ message }}</div></template>\n<script>export default { data: () => ({ active: true }) }</script>'],
  ['svelte', '<script>let name = "world";</script>\n<h1>Hello {name}</h1>'],
  ['graphql', 'query GetUser($id: ID!) { user(id: $id) { id name email } }'],
  ['protobuf', 'syntax = "proto3";\nmessage User { string name = 1; int32 age = 2; }'],
  ['latex', '\\documentclass{article}\n\\begin{document}\n\\section{Title}\nHello \\textbf{world}\n\\end{document}'],
  ['nginx', 'server {\n  listen 80;\n  location / {\n    proxy_pass http://backend;\n  }\n}'],
  ['objc', '#import <Foundation/Foundation.h>\n@interface Demo : NSObject\n- (void)hello;\n@end'],
  ['perl', 'my $name = "world";\nprint "hello $name\\n";'],
  ['groovy', 'class Demo { static void main(String[] args) { println "hello" } }'],
]
for (const [lang, sample] of commonSyntaxSamples) {
  const [highlighted] = await markdownToNodes(['```' + lang, sample, '```'].join('\n'))
  assert.equal(highlighted?.kind, 'code', `${lang}: 代码块节点类型不正确`)
  if (highlighted?.kind !== 'code') continue
  const colors = new Set(highlighted.lines.flatMap((line) => line.html.match(/color:#[0-9a-fA-F]{6}/g) ?? []))
  assert.ok(colors.size >= 2, `${lang}: 未进行语法高亮（颜色种类：${colors.size}）`)
}
// 常见别名应映射到对应语言
const aliasSamples: Array<[string, string]> = [
  ['yml', commonSyntaxSamples[0]![1]],
  ['c++', commonSyntaxSamples[5]![1]],
  ['c#', commonSyntaxSamples[6]![1]],
  ['cs', commonSyntaxSamples[6]![1]],
  ['ps1', commonSyntaxSamples[19]![1]],
  ['pwsh', commonSyntaxSamples[19]![1]],
  ['golang', commonSyntaxSamples[9]![1]],
  ['rs', commonSyntaxSamples[10]![1]],
  ['kt', commonSyntaxSamples[8]![1]],
  ['sh', 'name="value"\necho "hello $name" # comment'],
  ['md', '# Title\n\n**bold** and `code`'],
]
for (const [alias, sample] of aliasSamples) {
  const [highlighted] = await markdownToNodes(['```' + alias, sample, '```'].join('\n'))
  assert.equal(highlighted?.kind, 'code', `${alias}: 别名代码块节点类型不正确`)
  if (highlighted?.kind !== 'code') continue
  const colors = new Set(highlighted.lines.flatMap((line) => line.html.match(/color:#[0-9a-fA-F]{6}/g) ?? []))
  assert.ok(colors.size >= 2, `${alias}: 别名未进行语法高亮（颜色种类：${colors.size}）`)
}
// 代码围栏语言名大小写不敏感（Shiki 语言 id 为小写），同时保留原始围栏语言用于还原
const upperLangMd = ['```Python', '# 示例', 'def hello():', '    print("hi")', '```'].join('\n')
const upperLangNodes = await markdownToNodes(upperLangMd)
assert.equal(upperLangNodes[0]?.kind, 'code', '大写语言名代码块应正常解析')
if (upperLangNodes[0]?.kind === 'code') {
  assert.equal(upperLangNodes[0].lang, 'Python', '原始围栏语言名应保留')
  const upperColors = new Set(
    upperLangNodes[0].lines.flatMap((line) => line.html.match(/color:#[0-9a-fA-F]{6}/g) ?? []),
  )
  assert.ok(upperColors.size >= 2, '大写语言名（如 Python）也应启用语法高亮')
}
assert.equal(
  parseOneNotePage(buildPageXml(upperLangNodes, { pageId, name: 'test' }), parse).markdown,
  upperLangMd,
  '大写语言名代码块往返应保留原围栏语言',
)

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
assert.ok(!mathCase.xml.includes('</math> <![endif]'), '公式结尾不应多出多余空格')

// 行内公式应保留原始 TeX（反斜杠转义不被 markdown-it 提前吞掉），隐藏源码保留 $$ 前缀
const escapedMathNodes = await markdownToNodes('H$\\_2$O 与 $\\LaTeX$')
const escapedMathHtml = escapedMathNodes[0]?.kind === 'paragraph' ? escapedMathNodes[0].html : ''
assert.ok(escapedMathHtml.includes('<mtext>$$XF8y</mtext>'), 'H$\\_2$O 的公式源码应保留 \\_2 与 $$ 前缀')
assert.ok(escapedMathHtml.includes('<mtext>$$XExhVGVY</mtext>'), '$\\LaTeX$ 的隐藏源码应保留 $$ 前缀')
assert.ok(!escapedMathHtml.includes('<msub><mrow></mrow><mn>2</mn></msub>'), 'H$\\_2$O 不应被错误解析为无底数下标')
assert.ok(
  escapedMathHtml.includes('<mi mathvariant="normal">_</mi><mn>2</mn>'),
  'H$\\_2$O 应输出 MathJax 风格 MathML',
)
assert.ok(
  escapedMathHtml.includes('<mi>L</mi>') && escapedMathHtml.includes('<mspace width="-.325em"></mspace>'),
  '$\\LaTeX$ 应输出与 OneMark 相同的 MathJax 风格 MathML',
)
// 公式内容中的 * 不应被 Markdown 强调语法拆开
const starMathNodes = await markdownToNodes('A $a*b*c$ B')
const starMathHtml = starMathNodes[0]?.kind === 'paragraph' ? starMathNodes[0].html : ''
assert.ok(!starMathHtml.includes('<em>'), '公式内容中的 * 不应被当成强调语法')
assert.ok(starMathHtml.includes('[if mathML]'), '包含 * 的行内公式仍应正常生成 MathML')

// 行内公式前后紧邻文字（包括数字）时仍应识别为公式
const adjacentMathNodes = await markdownToNodes('前$E=mc^2$5后')
const adjacentMathHtml = adjacentMathNodes[0]?.kind === 'paragraph' ? adjacentMathNodes[0].html : ''
assert.ok(adjacentMathHtml.includes('前') && adjacentMathHtml.includes('mathML') && adjacentMathHtml.endsWith('5后'), '公式后紧邻数字时不应破坏公式解析')
const adjacentMathPairNodes = await markdownToNodes('1$\\LaTeX$11,H$\\_2$1O')
const adjacentMathPairHtml = adjacentMathPairNodes[0]?.kind === 'paragraph' ? adjacentMathPairNodes[0].html : ''
assert.equal(adjacentMathPairHtml.match(/\[if mathML\]/g)?.length, 2, '前后插入文字/数字后的两个行内公式都应解析')
for (const currency of ['价格 $5 和 $10', '$ 5 和 $10', '$5 和 $.50']) {
  const currencyNodes = await markdownToNodes(currency)
  const currencyHtml = currencyNodes[0]?.kind === 'paragraph' ? currencyNodes[0].html : ''
  assert.ok(!currencyHtml.includes('mathML'), `${currency} 金额写法不应被误识别为行内公式`)
}

// 硬换行：预览保留 <br/>，写入 OneNote 的 one:T 必须转换为字面换行（OneNote 忽略 <br> 标签）
{
  const findMetaOe = (xml: string, source: string) =>
    Array.from(parse(xml).getElementsByTagName('*')).find(
      (el) =>
        el.localName === 'OE' &&
        Array.from(el.children).some(
          (child) => child.localName === 'Meta' && child.getAttribute('name') === 'omk-source' && child.getAttribute('content') === source,
        ),
    )
  const textOf = (oe: Element | undefined) =>
    Array.from(oe?.children ?? []).find((child) => child.localName === 'T')?.textContent ?? ''
  const markdown = ['第一行  ', '第二行'].join('\n')
  const nodes = await markdownToNodes(markdown)
  assert.ok(nodesToPreviewHtml(nodes).includes('<br/>'), '预览 HTML 应保留硬换行标签')
  const xml = buildPageXml(nodes, { pageId, name: 'test' })
  assert.equal(textOf(findMetaOe(xml, markdown)), '第一行\n第二行', '写入 OneNote 的硬换行应转换为字面换行，不能保留会被忽略的 <br/>')
  const inlineBrXml = buildPageXml(await markdownToNodes('甲<br>乙'), { pageId, name: 'test' })
  assert.equal(textOf(findMetaOe(inlineBrXml, '甲<br>乙')), '甲\n乙', '行内 HTML <br> 同样应转换为字面换行')
}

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

// 6. 引用 / 嵌套引用：容器结构与 OneMark 导出的 sample_zh 对齐
const quoteMd = [
  '> 块引用："这是一段引文。"',
  '> > 嵌套块引',
  '> > > 用："这是引文中的引文。"',
].join('\n')
const quoteCase = await checkRoundTrip('引用与嵌套引用', quoteMd)
const quoteBlankMd = [
  '> 引用第一段文字。',
  '>',
  '> 引用第二段文字。',
  '>',
  '> [^q]: 引用内的脚注定义',
  '>',
  '> > 引用里的嵌套引用',
].join('\n')
await checkRoundTrip('引用块空行与脚注', quoteBlankMd)
const quoteCodeBlankMd = [
  '> 引用里的 Mermaid：',
  '>',
  '> ```mermaid',
  '> graph LR',
  '>   A --> B',
  '> ```',
].join('\n')
await checkRoundTrip('引用块代码空行', quoteCodeBlankMd)
const interleavedListMd = [
  '- 第一段说明',
  '',
  '  子列表之前的第二段',
  '',
  '  - 第一个子列表项',
  '',
  '  两个子列表之间的段落',
  '',
  '  - 第二个子列表项',
  '',
  '  最后的段落',
].join('\n')
await checkRoundTrip('列表项内段落与子列表顺序', interleavedListMd)
// 列表项以块级元素开头：heading 合并进列表项，blockquote/code 作为块子节点并正确还原
const blockListMd = ['- # 一级标题测试', '- > 二级标题：列表与引用', '- ```', '  dsadsadsadsadsa', '', '  ```'].join('\n')
const blockListNodes = await markdownToNodes(blockListMd)
assert.equal(blockListNodes.length, 1, '块级内容的列表应解析为一个 list 节点')
assert.equal(blockListNodes[0]?.kind, 'list')
if (blockListNodes[0]?.kind === 'list') {
  const items = blockListNodes[0].items
  assert.equal(items.length, 3, '列表项数量应为 3')
  assert.equal(items[0]?.source, '# 一级标题测试', '标题列表项源码应去掉列表标记')
  assert.equal(items[0]?.headingLevel, 1, '标题列表项应保留标题级别')
  assert.equal(items[0]?.blocks?.length ?? 0, 0, '标题应合并进列表项而不是作为子块')
  const secondBlock = items[1]?.blocks?.[0]
  assert.equal(secondBlock?.kind === 'node' ? secondBlock.node.kind : '', 'blockquote', '引用块列表项应保留块子节点')
  const thirdBlock = items[2]?.blocks?.[0]
  assert.equal(thirdBlock?.kind === 'node' ? thirdBlock.node.kind : '', 'code', '代码块列表项应保留代码子节点')
}
const blockListCase = await checkRoundTrip('列表项以块级元素开头', blockListMd)
const blockListDoc = parse(blockListCase.xml)
const blockListOes = Array.from(blockListDoc.getElementsByTagName('*')).filter(
  (el) =>
    el.localName === 'OE' &&
    Array.from(el.children).some((child) => child.localName === 'T' && (child.textContent ?? '').includes('一级标题测试')),
)
assert.equal(blockListOes.length, 1, '标题列表项应只渲染一个 OE')
assert.ok(
  Array.from(blockListOes[0]!.children).some((child) => child.localName === 'List'),
  '标题列表项应保留列表标记',
)
assert.equal(blockListOes[0]!.getAttribute('quickStyleIndex'), '2', '标题列表项应使用 h1 快速样式')
assert.ok(
  !Array.from(blockListOes[0]!.children).some((child) => child.localName === 'OEChildren'),
  '标题列表项不应再挂重复的标题子块',
)
const blockListPreview = nodesToPreviewHtml(blockListNodes)
assert.ok(blockListPreview.includes('<li><h1>一级标题测试</h1></li>'), '预览中标题列表项应保留 h1 标记')
assert.ok(blockListPreview.includes('<li><blockquote>'), '预览中引用块列表项应保留 blockquote')
assert.ok(blockListPreview.includes('<pre data-lang="">'), '预览中代码块列表项应保留 pre')
await checkRoundTrip('列表项以图片开头', '- ![alt](a.png)')
await checkRoundTrip('列表项以表格开头', '- | a | b |\n  | --- | --- |\n  | 1 | 2 |')
{
  const quoteNs = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
  const quoteDoc = parse(quoteCase.xml)
  const quoteMetas = Array.from(quoteDoc.getElementsByTagNameNS(quoteNs, 'Meta'))
  const nestedQuoteRule = quoteMetas.find((m) => m.getAttribute('name') === '[omk-style-table].omk blockquote > blockquote')
  assert.equal(
    nestedQuoteRule?.getAttribute('content'),
    'block-background:#e2f5fe;spaceBetween:16.5;spaceAfter:8.8;spaceBefore:5.5',
    '嵌套引用缺少页面级样式 Meta（或被写错）',
  )
  const quoteTables = Array.from(quoteDoc.getElementsByTagNameNS(quoteNs, 'Table')).filter((table) =>
    Array.from(table.getElementsByTagNameNS(quoteNs, 'Cell')).some((cell) => cell.getAttribute('shadingColor') === '#E2F5FE'),
  )
  assert.equal(quoteTables.length, 3, '三层引用应生成三个带背景色的单格表格')
  assert.equal(quoteTables[0]!.getAttribute('bordersVisible'), 'false', '第一层引用表格应隐藏边框')
  assert.equal(quoteTables[1]!.getAttribute('bordersVisible'), 'true', '第二层嵌套引用表格应显示边框')
  assert.equal(quoteTables[2]!.getAttribute('bordersVisible'), 'true', '第三层嵌套引用表格应显示边框')
  const quoteWidths = quoteTables.map((table) =>
    Number(table.getElementsByTagNameNS(quoteNs, 'Column')[0]!.getAttribute('width')),
  )
  assert.ok(
    quoteWidths[0]! > quoteWidths[1]! && quoteWidths[1]! > quoteWidths[2]!,
    '嵌套引用表格宽度应逐层缩小，避免撑宽外层引用',
  )
  // 引用内的代码块同样不能使用顶层宽度，否则会撑宽引用块
  const quoteCodeMd = ['> 引用里的代码：', '>', '> ```ts', '> const x = 1', '> ```'].join('\n')
  const quoteCodeDoc = parse(buildPageXml(await markdownToNodes(quoteCodeMd), { pageId, name: 'test' }))
  const quoteCodeTables = Array.from(quoteCodeDoc.getElementsByTagNameNS(quoteNs, 'Table')).filter((table) => {
    const firstRow = table.getElementsByTagNameNS(quoteNs, 'Row')[0]
    const firstCell = firstRow && Array.from(firstRow.children).find((child) => child.localName === 'Cell')
    return firstCell?.getAttribute('shadingColor') === '#0D1117'
  })
  assert.equal(quoteCodeTables.length, 1, '引用内代码块应生成一个单格表格')
  assert.equal(
    quoteCodeTables[0]!.getElementsByTagNameNS(quoteNs, 'Column')[0]!.getAttribute('width'),
    '514.0',
    '引用内代码块应使用引用深度对应的宽度',
  )
  assert.equal(quoteTables[0]!.parentElement!.getAttribute('spaceBefore'), '8.8', '第一层引用外层 OE 段前间距应为 8.8')
  assert.equal(quoteTables[0]!.parentElement!.getAttribute('spaceAfter'), '8.8', '第一层引用外层 OE 段后间距应为 8.8')
  for (const nestedTable of quoteTables.slice(1)) {
    assert.equal(nestedTable.parentElement!.getAttribute('spaceBefore'), '5.5', '嵌套引用外层 OE 段前间距应为 5.5')
    assert.equal(nestedTable.parentElement!.getAttribute('spaceAfter'), '8.8', '嵌套引用外层 OE 段后间距应为 8.8')
  }
  const quoteParagraphs = Array.from(quoteDoc.getElementsByTagNameNS(quoteNs, 'OE')).filter((oe) => {
    const container = oe.parentElement
    const cell = container?.parentElement
    return (
      container?.localName === 'OEChildren' &&
      cell?.localName === 'Cell' &&
      cell.getAttribute('shadingColor') === '#E2F5FE' &&
      oe.hasAttribute('quickStyleIndex')
    )
  })
  assert.equal(quoteParagraphs.length, 3, '三层引用应各有一个段落 OE')
  for (const paragraph of quoteParagraphs) {
    assert.equal(paragraph.getAttribute('spaceBefore'), '5.5', '引用段落段前间距应为 5.5')
    assert.equal(paragraph.getAttribute('spaceAfter'), '5.5', '引用段落段后间距应为 5.5')
    assert.equal(paragraph.getAttribute('spaceBetween'), '16.0', '引用段落行距应为 16pt')
  }
}

// 7. 行内扩展语法：上标/下标/高亮/行内 HTML 标签
const inlineMd = 'x^2^,x~2~,<u>下划线</u>,~~删除线~~,==高亮==,[链接](#),<kbd>ctrl</kbd>,<tt>等宽</tt>'
const inlineCase = await checkRoundTrip('行内扩展语法', inlineMd)
const inlineHtml = inlineCase.nodes[0]?.kind === 'paragraph' ? inlineCase.nodes[0].html : ''
assert.ok(inlineHtml.includes('<span style="vertical-align:super">2</span>'), '^...^ 应渲染为上标')
assert.ok(inlineHtml.includes('<span style="vertical-align:sub">2</span>'), '~...~ 应渲染为下标')
assert.ok(inlineHtml.includes('<span style="text-decoration:underline">下划线</span>'), '<u> 应渲染为下划线')
assert.ok(inlineHtml.includes('<span style="text-decoration:line-through">删除线</span>'), '~~...~~ 应渲染为删除线')
assert.ok(inlineHtml.includes('<span style="background:yellow;mso-highlight:yellow">高亮</span>'), '==...== 应渲染为高亮')
assert.ok(inlineHtml.includes('<a href="#">链接</a>'), '链接应保留')
assert.ok(
  inlineHtml.includes(`<span style="font-family:'Consolas';font-size:9.9pt">等宽</span>`),
  '<tt> 应渲染为等宽字体样式',
)
assert.ok(
  inlineHtml.includes('<a href="#">链接</a>,ctrl,<span'),
  '<kbd> 应与 OneMark 一样只保留内部文本，不附加专有样式',
)
assert.ok(
  !inlineHtml.includes('&lt;kbd&gt;') && !inlineHtml.includes('&lt;u&gt;') && !inlineHtml.includes('&lt;tt&gt;'),
  '受支持的行内 HTML 标签不应以转义文本出现',
)
assert.ok(!inlineHtml.includes('x^2^') && !inlineHtml.includes('==高亮=='), '扩展语法标记不应原样留在输出中')
const htmlTagsNodes = await markdownToNodes('<mark>标记</mark> <sup>上</sup> <sub>下</sub> <strong>粗</strong> <em>斜</em>')
const htmlTags = htmlTagsNodes[0]?.kind === 'paragraph' ? htmlTagsNodes[0].html : ''
assert.ok(htmlTags.includes('<span style="background:#ffff00">标记</span>'), 'HTML mark 标签应带高亮背景')
assert.ok(htmlTags.includes('<span style="vertical-align:super">上</span>'), 'HTML sup 标签应渲染为上标')
assert.ok(htmlTags.includes('<span style="vertical-align:sub">下</span>'), 'HTML sub 标签应渲染为下标')
assert.ok(htmlTags.includes('<span style="font-weight:bold">粗</span>'), 'HTML strong 标签应渲染为粗体')
assert.ok(htmlTags.includes('<span style="font-style:italic">斜</span>'), 'HTML em 标签应渲染为斜体')
// 回归：方括号内的 ^ / ~ / == / $ 等自定义行内规则在 silent 扫描时必须推进 state.pos（脚注样式引用会触发）
const footnoteLikeNodes = await markdownToNodes('脚注引用[^1]，以及另一个脚注[^2]。')
assert.equal(footnoteLikeNodes[0]?.kind, 'paragraph', '脚注样式方括号应正常解析为段落')
const footnoteLikeHtml = footnoteLikeNodes[0]?.kind === 'paragraph' ? footnoteLikeNodes[0].html : ''
assert.ok(footnoteLikeHtml.includes('[^1]') && footnoteLikeHtml.includes('[^2]'), '脚注样式引用不应被当成上标吞掉')
assert.ok(!footnoteLikeHtml.includes('vertical-align:super'), '脚注样式引用不应生成上标')
const braceScriptNodes = await markdownToNodes('^{上标}、_{下标}')
const braceScriptHtml = braceScriptNodes[0]?.kind === 'paragraph' ? braceScriptNodes[0].html : ''
assert.ok(braceScriptHtml.includes('<span style="vertical-align:super">上标</span>'), '^{...} 应渲染为上标')
assert.ok(braceScriptHtml.includes('<span style="vertical-align:sub">下标</span>'), '_{...} 应渲染为下标')
// 脚注定义 `[^1]: ...` 不能被 markdown-it 当成链接引用定义吞掉
const footnoteDefMd = '这是一个脚注引用的示例[^1]。\n\n[^1]: 这是脚注文本。'
const footnoteDefCase = await checkRoundTrip('脚注定义保留', footnoteDefMd)
assert.ok(footnoteDefCase.xml.includes('这是脚注文本。'), '脚注定义文字不应丢失')
assert.ok(footnoteDefCase.xml.includes('[^1]: 这是脚注文本。'), '脚注定义源码应保留在渲染内容中')
// 多段脚注：空行 + 4 空格缩进的续段属于脚注定义，不应被解析成代码块
const multiFootnoteMd = [
  '这是一个脚注引用的示例[^1]。',
  '',
  '[^1]: 脚注第一段。',
  '',
  '    多段脚注的第二段（缩进 4 空格续写）。',
].join('\n')
const multiFootnoteNodes = await markdownToNodes(multiFootnoteMd)
assert.equal(multiFootnoteNodes.length, 2, '脚注续段应挂在脚注第一段节点下，不额外产生顶层代码块节点')
assert.ok(multiFootnoteNodes.every((node) => node.kind !== 'code'), '多段脚注的续段不应解析为代码块')
const multiFootnoteDef = multiFootnoteNodes[1]
assert.equal(
  multiFootnoteDef?.kind === 'paragraph' ? multiFootnoteDef.source : '',
  '[^1]: 脚注第一段。',
  '多段脚注第一段源码应保留脚注前缀',
)
const multiFootnoteSecond =
  multiFootnoteDef?.kind === 'paragraph' ? multiFootnoteDef.children?.[0] : undefined
assert.equal(
  multiFootnoteSecond?.kind === 'paragraph' ? multiFootnoteSecond.source : '',
  '    多段脚注的第二段（缩进 4 空格续写）。',
  '多段脚注续段源码应保留空行后的 4 空格缩进',
)
assert.ok(
  multiFootnoteSecond?.kind === 'paragraph' && multiFootnoteSecond.html === '多段脚注的第二段（缩进 4 空格续写）。',
  '多段脚注续段正文应去掉 4 空格缩进后渲染',
)
const multiFootnoteCase = await checkRoundTrip('多段脚注定义保留', multiFootnoteMd)
assert.ok(!multiFootnoteCase.xml.includes('content="code'), '多段脚注不应写入代码块类型 Meta')
assert.ok(multiFootnoteCase.xml.includes('多段脚注的第二段'), '多段脚注续段不应丢失')
const multiFootnotePreview = nodesToPreviewHtml(multiFootnoteNodes)
assert.ok(
  multiFootnotePreview.includes('footnote-children') && multiFootnotePreview.includes('多段脚注的第二段'),
  '多段脚注续段在预览中应缩进显示',
)
const footnoteThenParaMd = ['[^1]: 脚注第一段。', '', '    脚注第二段。', '', '脚注之后的普通段落。'].join('\n')
const footnoteThenParaNodes = await markdownToNodes(footnoteThenParaMd)
assert.equal(footnoteThenParaNodes.length, 2, '脚注后的非缩进段落应结束脚注定义并成为独立顶层段落')
assert.equal(
  footnoteThenParaNodes[1]?.kind === 'paragraph' ? footnoteThenParaNodes[1].source : '',
  '脚注之后的普通段落。',
)
await checkRoundTrip('多段脚注后的普通段落', footnoteThenParaMd)
// 脚注内联格式与续段列表：第一段保持行内格式，续段列表渲染为真正的列表并缩进在脚注下
const richFootnoteMd = [
  '[^fmt]: 脚注里可以有 **加粗**、*斜体*、`行内代码`、[链接](https://example.com) 与列表：',
  '',
  '    - 脚注里的列表项',
  '    - 第二项',
].join('\n')
const richFootnoteNodes = await markdownToNodes(richFootnoteMd)
assert.equal(richFootnoteNodes.length, 1, '脚注续段列表应挂在脚注第一段节点下')
assert.equal(richFootnoteNodes[0]?.kind, 'paragraph', '脚注第一段应为 paragraph')
const richFootnoteList =
  richFootnoteNodes[0]?.kind === 'paragraph' ? richFootnoteNodes[0].children?.[0] : undefined
assert.equal(richFootnoteList?.kind, 'list', '脚注续段列表应为 list 节点')
if (richFootnoteNodes[0]?.kind === 'paragraph') {
  assert.ok(richFootnoteNodes[0].html.includes('font-weight:bold'), '脚注第一段应保留加粗')
  assert.ok(richFootnoteNodes[0].html.includes('font-style:italic'), '脚注第一段应保留斜体')
  assert.ok(richFootnoteNodes[0].html.includes('行内代码'), '脚注第一段应保留行内代码')
  assert.ok(richFootnoteNodes[0].html.includes('<a href="https://example.com">链接</a>'), '脚注第一段应保留链接')
}
if (richFootnoteList?.kind === 'list') {
  assert.deepEqual(
    richFootnoteList.items.map((item) => item.source),
    ['脚注里的列表项', '第二项'],
    '脚注续段列表项内容应正确解析',
  )
  assert.equal(
    richFootnoteList.htmlSource,
    '    - 脚注里的列表项\n    - 第二项',
    '脚注续段列表原文应保留 4 空格缩进',
  )
}
const richFootnoteCase = await checkRoundTrip('脚注内联格式与续段列表', richFootnoteMd)
assert.ok(richFootnoteCase.xml.includes('• 脚注里的列表项'), '脚注续段列表应带缩进项目符号')
assert.ok(
  !richFootnoteCase.xml.includes('<one:List>'),
  '脚注续段列表不应使用会悬挂到左缘的原生列表项',
)
assert.ok(
  !richFootnoteCase.xml.includes('name="omk-type" content="list"'),
  '脚注续段列表不应生成额外的列表容器 OE（会在 OneNote 里多出空行）',
)
const richFootnotePreview = nodesToPreviewHtml(richFootnoteNodes)
assert.ok(richFootnotePreview.includes('<ul>') && richFootnotePreview.includes('<li>'), '脚注续段列表预览应为列表')
assert.ok(richFootnotePreview.includes('font-weight:bold'), '脚注第一段预览应保留格式')
assert.ok(richFootnotePreview.includes('footnote-children'), '脚注续段预览应缩进显示')
// 列表项内缩进的脚注定义同样不能被当成链接引用定义吞掉
const indentedFootnoteMd = [
  '- 无序列表项',
  '',
  '  - 子项（缩进2空格）[^1]',
  '',
  '  [^1]: 二基础语法样例附效果对比',
  '',
  '- **注脚**：',
  '  需要解释的术语[^2]',
  '',
  '  [^2]: 这里是注释内容',
].join('\n')
const indentedFootnoteNodes = await markdownToNodes(indentedFootnoteMd)
const indentedFootnoteLists = indentedFootnoteNodes.filter(
  (node): node is Extract<MdNode, { kind: 'list' }> => node.kind === 'list',
)
const firstFootnoteItem = indentedFootnoteLists[0]?.items[0]
assert.ok(
  firstFootnoteItem?.blocks?.some(
    (block) => block.kind === 'node' && block.node.kind === 'paragraph' && block.node.source.includes('[^1]: 二基础语法样例附效果对比'),
  ),
  '列表项内缩进的脚注定义应挂在列表项 blocks 中，跟随列表缩进',
)
const noteFootnoteItem = indentedFootnoteLists
  .flatMap((list) => list.items)
  .find((item) => item.source.startsWith('**注脚**'))
assert.ok(
  noteFootnoteItem && !noteFootnoteItem.blocks?.length && noteFootnoteItem.source.includes('[^2]: 这里是注释内容'),
  '无子列表的列表项内脚注定义应并入同一列表项正文，保持与列表项文字左对齐',
)
const indentedFootnoteHtml = nodesToPreviewHtml(indentedFootnoteNodes)
assert.ok(indentedFootnoteHtml.includes('二基础语法样例附效果对比'), '列表内缩进的脚注定义不应丢失（[^1]）')
assert.ok(indentedFootnoteHtml.includes('这里是注释内容'), '列表内缩进的脚注定义不应丢失（[^2]）')
assert.ok(indentedFootnoteHtml.includes('[^1]') && indentedFootnoteHtml.includes('[^2]'), '脚注引用应保持字面文本')
assert.ok(!indentedFootnoteHtml.includes('>^1</a>') && !indentedFootnoteHtml.includes('>^2</a>'), '脚注引用不应被当成链接')
const indentedFootnoteXml = buildPageXml(indentedFootnoteNodes, { pageId, name: 'test' })
assert.ok(indentedFootnoteXml.includes('二基础语法样例附效果对比'), '脚注定义 [^1] 应写入页面')
assert.ok(indentedFootnoteXml.includes('这里是注释内容'), '脚注定义 [^2] 应写入页面')
const indentedFootnoteParsed = parseOneNotePage(indentedFootnoteXml, parse)
assert.ok(indentedFootnoteParsed.markdown.includes('  [^1]: 二基础语法样例附效果对比'), '脚注定义 [^1] 源码应可还原')
assert.ok(indentedFootnoteParsed.markdown.includes('  [^2]: 这里是注释内容'), '脚注定义 [^2] 源码应可还原')
await checkRoundTrip('有序列表内脚注缩进', '1. 第一项\n\n   [^o]: 有序列表脚注')
await checkRoundTrip('有序列表编号保留', '1. 第一项\n2. 第二项\n3. 第三项')
await checkRoundTrip('有序列表括号编号保留', '1) 第一项\n2) 第二项')

// 8. [toc] 目录：按标题层级嵌套并生成 OneNote 页内链接占位
const tocMd = [
  '[toc]',
  '',
  '# 一级标题',
  '',
  '## 二级标题',
  '',
  '### 三级标题',
  '',
  '## 另一个二级标题',
].join('\n')
const tocNodes = await markdownToNodes(tocMd)
assert.equal(tocNodes[0]?.kind, 'toc', '[toc] 应解析为目录节点')
if (tocNodes[0]?.kind === 'toc') {
  const entries = tocNodes[0].entries
  assert.equal(entries.length, 1, '目录应只有一个根标题')
  assert.equal(entries[0]!.level, 1)
  assert.equal(entries[0]!.text, '一级标题')
  assert.equal(entries[0]!.children.length, 2, '一级标题下应有两个二级标题')
  assert.equal(entries[0]!.children[0]!.text, '二级标题')
  assert.equal(entries[0]!.children[0]!.children[0]!.text, '三级标题', '三级标题应嵌套在二级标题下')
  assert.equal(entries[0]!.children[1]!.text, '另一个二级标题')
}
const tocCase = await checkRoundTrip('目录', tocMd)
const tocDoc = parse(tocCase.xml)
{
  const ns = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
  const tocWrapper = Array.from(tocDoc.getElementsByTagNameNS(ns, 'OE')).find((oe) =>
    Array.from(oe.children).some((child) => child.localName === 'Meta' && child.getAttribute('name') === 'omk-type' && child.getAttribute('content') === 'toc'),
  )
  assert.ok(tocWrapper, '目录应生成带 omk-type=toc 的外层 OE')
  assert.equal(tocWrapper!.getAttribute('alignment'), 'left')
  assert.equal(tocWrapper!.getAttribute('spaceBefore'), null, '目录外层 OE 不应带段前间距')
  const table = Array.from(tocWrapper!.children).find((child) => child.localName === 'Table')
  assert.ok(table, '目录应使用单格表格容器')
  assert.equal(table!.getAttribute('bordersVisible'), 'false')
  const column = table!.getElementsByTagNameNS(ns, 'Column')[0]!
  assert.equal(column.getAttribute('width'), '529.0')
  assert.equal(column.getAttribute('isLocked'), null, '目录列宽不应锁定，以便移动端适配屏幕宽度')
  const layout = table!.getElementsByTagNameNS(ns, 'ChildOELayout')[0]!
  assert.equal(layout.getAttribute('spaceAfter'), '13.0')
  assert.equal(layout.getAttribute('listSpacing'), '5.0')
  const tocRow = table!.getElementsByTagNameNS(ns, 'Row')[0]!
  assert.equal(tocRow.getAttribute('meetingContentType'), '13', '目录表格行应带 meetingContentType=13（与 OneMark 一致）')
  const entryOes = Array.from(table!.getElementsByTagNameNS(ns, 'OE'))
  assert.equal(entryOes.length, 4, '目录应有四个标题条目')
  for (let index = 0; index < entryOes.length; index++) {
    const oe = entryOes[index]!
    assert.equal(oe.getAttribute('spaceBefore'), '7.200000286102295')
    assert.equal(oe.getAttribute('spaceAfter'), '2.0')
    assert.equal(oe.getAttribute('spaceBetween'), '16.0')
    assert.equal(oe.getAttribute('quickStyleIndex'), String(QS.ul))
    const metas = Array.from(oe.children).filter((child) => child.localName === 'Meta')
    assert.equal(metas.length, 1, '目录条目只应带 omk-source 一个 Meta（与 OneMark 一致）')
    assert.equal(metas[0]!.getAttribute('name'), 'omk-source')
    assert.equal(metas[0]!.getAttribute('content'), `[${['一级标题', '二级标题', '三级标题', '另一个二级标题'][index]}](${TOC_PLACEHOLDER}${index})`)
    const text = Array.from(oe.children).find((child) => child.localName === 'T')?.textContent ?? ''
    assert.ok(text.includes(`href="${TOC_PLACEHOLDER}${index}"`), '目录条目应带占位链接')
    assert.ok(
      text.includes(`<span style='font-family:"Microsoft YaHei"' lang=x-none>`),
      '目录条目文字应带 OneMark 相同的 YaHei + lang=x-none 样式',
    )
  }
  const firstEntry = entryOes[0]!
  const nestedOes = Array.from(firstEntry.getElementsByTagNameNS(ns, 'OE'))
  assert.equal(nestedOes.length, 3, '一级标题下应嵌套二级和三级标题')
  assert.ok(tocCase.xml.includes('<one:Meta name="[omk-style-table].omk .toc" content="block-background:none"/>'), '页面样式 Meta 应包含 .toc 规则')
}
const tocPreview = nodesToPreviewHtml(tocNodes)
assert.ok(tocPreview.includes('<nav class="toc">'), '预览应渲染目录容器')
assert.ok(tocPreview.includes('>一级标题</a>') && tocPreview.includes('>三级标题</a>'), '预览应包含各级标题链接')
const tocInlineNodes = await markdownToNodes('[toc]\n\n## Hello **World**')
assert.equal(
  tocInlineNodes[0]?.kind === 'toc' ? tocInlineNodes[0].entries[0]?.text : '',
  'Hello World',
  '目录标题文本应去掉行内 Markdown 标记',
)
// YAML 前置元数据作为页面元信息隐藏：不进正文标题和目录，但导出/还原时原样保留
const frontMatterMd = ['---', 'title: Demo 文档', 'author: tester', '---', '', '[toc]', '', '# 正文标题'].join('\n')
const frontMatterNodes = await markdownToNodes(frontMatterMd)
assert.equal(frontMatterNodes[0]?.kind, 'frontmatter', 'YAML 前置元数据应单独识别')
assert.ok(
  !frontMatterNodes.some(
    (node) =>
      node.kind === 'heading' &&
      ((node.text ?? '').includes('title:') || node.source.includes('title:')),
  ),
  'YAML 前置元数据不应被解析成 setext 标题',
)
assert.equal(
  frontMatterNodes.find((node) => node.kind === 'toc')?.kind === 'toc'
    ? (frontMatterNodes.find((node) => node.kind === 'toc') as Extract<MdNode, { kind: 'toc' }>).entries.length
    : -1,
  1,
  'YAML 前置元数据不应进入目录',
)
const frontMatterCase = await checkRoundTrip('YAML 前置元数据', frontMatterMd)
assert.ok(
  frontMatterCase.xml.includes('<one:Meta name="omk-frontmatter" content="---&#xA;title: Demo 文档&#xA;author: tester&#xA;---"/>'),
  '页面级 Meta 应保存 YAML 前置元数据原文',
)
const frontMatterPreview = nodesToPreviewHtml(frontMatterNodes)
assert.ok(!frontMatterPreview.includes('title: Demo'), '预览应隐藏 YAML 前置元数据')

// 9. 水平分隔线：与 OneMark 一样渲染为居中细线图片
const hrMd = ['段落一', '', '---', '', '段落二'].join('\n')
const hrNodes = await markdownToNodes(hrMd)
assert.equal(hrNodes[1]?.kind, 'hr', '--- 应解析为水平分隔线节点')
const hrCase = await checkRoundTrip('水平分隔线', hrMd)
assert.ok(hrCase.xml.includes('<one:Meta name="omk-type" content="hr"/>'), '分隔线应带 omk-type=hr')
assert.ok(hrCase.xml.includes('alignment="center" spaceBefore="22.0" spaceAfter="22.0"'), '分隔线应居中并保留段前段后 22pt')
assert.ok(hrCase.xml.includes('<one:Size width="534.0" height="0.800000011920929"/>'), '分隔线图片应使用指定尺寸且不设 isSetByUser，避免手机端偏移')
assert.ok(hrCase.xml.includes('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1Pe'), '分隔线应使用内嵌 PNG')
assert.ok(nodesToPreviewHtml(hrNodes).includes('<hr/>'), '预览应显示分隔线')

// 10. 本地图片：生成占位 Image 与源路径 Meta，导出时可还原源码
const imageMd = '![图片说明](assets/logo.png "示例图")'
const imageNodes = await markdownToNodes(imageMd)
assert.equal(imageNodes[0]?.kind, 'image', '独立图片段落应解析为 image 节点')
if (imageNodes[0]?.kind === 'image') {
  assert.equal(imageNodes[0].src, 'assets/logo.png')
  assert.equal(imageNodes[0].alt, '图片说明')
  assert.equal(imageNodes[0].title, '示例图')
}
const imageCase = await checkRoundTrip('本地图片', imageMd)
assert.ok(imageCase.xml.includes('<one:Meta name="omk-type" content="image"/>'), '图片缺少 omk-type=image')
assert.ok(imageCase.xml.includes('<one:Meta name="omk-source" content="![图片说明](assets/logo.png &quot;示例图&quot;)"/>'), '图片缺少 omk-source')
assert.ok(imageCase.xml.includes('<one:Meta name="markdownaddin-image-src" content="assets/logo.png"/>'), '图片缺少待解析的图片路径 Meta')
assert.ok(imageCase.xml.includes('<one:Image'), '图片缺少 one:Image 占位')
assert.ok(nodesToPreviewHtml(imageNodes).includes('src="assets/logo.png"'), '预览应输出图片 src')

// 11. 居中 HTML 块（常见于图片标题）
const centeredMd = ['<div align="center">', '图 3.3.1-1、vim 数种模式的相互关系', '</div>'].join('\n')
const centeredNodes = await markdownToNodes(centeredMd)
assert.equal(centeredNodes[0]?.kind, 'paragraph', '居中 div 文字应解析为段落')
if (centeredNodes[0]?.kind === 'paragraph') {
  assert.equal(centeredNodes[0].align, 'center', '居中 div 段落应标记居中')
  assert.equal(centeredNodes[0].text, '图 3.3.1-1、vim 数种模式的相互关系')
  assert.ok(centeredNodes[0].html.includes('图 3.3.1-1'), '居中 div 内容应被渲染')
  assert.ok(!centeredNodes[0].html.includes('&lt;div'), '居中 div 标签不应作为文本显示')
}
const centeredCase = await checkRoundTrip('居中 HTML 块', centeredMd)
assert.ok(centeredCase.xml.includes('<one:OE objectID=') || centeredCase.xml.includes('<one:OE '), '页面应包含居中段落 OE')
assert.ok(centeredCase.xml.includes('alignment="center"'), '居中 div 段落应写入 alignment="center"')
const centeredPreview = nodesToPreviewHtml(centeredNodes)
assert.ok(centeredPreview.includes('text-align:center') && centeredPreview.includes('图 3.3.1-1'), '预览应居中显示标题文字')
const divImageMd = ['<div align="center">', '![图](assets/logo.png)', '</div>'].join('\n')
const divImageNodes = await markdownToNodes(divImageMd)
assert.equal(divImageNodes[0]?.kind, 'image', '居中 div 内的 Markdown 图片应解析为 image 节点')
if (divImageNodes[0]?.kind === 'image') {
  assert.equal(divImageNodes[0].src, 'assets/logo.png')
  assert.equal(divImageNodes[0].alt, '图')
}
const divImageCase = await checkRoundTrip('居中 div 图片', divImageMd)
assert.ok(divImageCase.xml.includes('markdownaddin-image-src'), '居中 div 图片应写入待解析路径 Meta')

// 11.1 HTML <img> 的尺寸与对齐属性
const htmlImgMd = '<img src="assets/logo.png" alt="示例图" width="400" height="200" align="right">'
const htmlImgNodes = await markdownToNodes(htmlImgMd)
assert.equal(htmlImgNodes[0]?.kind, 'image', 'HTML img 应解析为 image 节点')
if (htmlImgNodes[0]?.kind === 'image') {
  assert.equal(htmlImgNodes[0].src, 'assets/logo.png')
  assert.equal(htmlImgNodes[0].alt, '示例图')
  assert.equal(htmlImgNodes[0].width, 400, 'HTML img width 应保留为像素宽度')
  assert.equal(htmlImgNodes[0].height, 200, 'HTML img height 应保留为像素高度')
  assert.equal(htmlImgNodes[0].align, 'right', 'HTML img align 应保留')
}
const htmlImgCase = await checkRoundTrip('HTML img 尺寸与对齐', htmlImgMd)
assert.ok(htmlImgCase.xml.includes('<one:Meta name="markdownaddin-image-width" content="400"/>'), '缺少 HTML img 宽度 Meta')
assert.ok(htmlImgCase.xml.includes('<one:Meta name="markdownaddin-image-height" content="200"/>'), '缺少 HTML img 高度 Meta')
assert.ok(htmlImgCase.xml.includes('alignment="right"'), 'HTML img align 应写入 OE alignment')
assert.ok(
  htmlImgCase.xml.includes('<one:Size width="300" height="150" isSetByUser="true"/>'),
  'HTML img 占位尺寸应按 px→pt(0.75) 换算',
)
const htmlImgPreview = nodesToPreviewHtml(htmlImgNodes)
assert.ok(
  htmlImgPreview.includes('width="400"') && htmlImgPreview.includes('height="200"') && htmlImgPreview.includes('align="right"'),
  '预览应保留 HTML img 的尺寸与对齐属性',
)
const htmlImgStyleMd = '<img src="assets/logo.png" style="width:200px;height:100px" align="left">'
const htmlImgStyleNodes = await markdownToNodes(htmlImgStyleMd)
assert.equal(htmlImgStyleNodes[0]?.kind, 'image', '带 style 尺寸的 HTML img 应解析为 image 节点')
if (htmlImgStyleNodes[0]?.kind === 'image') {
  assert.equal(htmlImgStyleNodes[0].width, 200, 'HTML img style width 应解析为像素宽度')
  assert.equal(htmlImgStyleNodes[0].height, 100, 'HTML img style height 应解析为像素高度')
  assert.equal(htmlImgStyleNodes[0].align, 'left', 'HTML img align=left 应保留')
}

// 11.2 HTML span style：只映射 OneNote 支持的内联 CSS，危险值丢弃
const spanStyleMd =
  '前 <span style="color:red;background-color:#f0f0f0;font-weight:700;font-style:italic;text-decoration:underline;vertical-align:super">彩色</span> 后'
const spanStyleCase = await checkRoundTrip('HTML span 内联样式', spanStyleMd)
const spanStyleHtml = spanStyleCase.nodes[0]?.kind === 'paragraph' ? spanStyleCase.nodes[0].html : ''
assert.ok(
  spanStyleHtml.includes(
    '<span style="color:red;background:#f0f0f0;font-weight:bold;font-style:italic;text-decoration:underline;vertical-align:super">彩色</span>',
  ),
  'span style 应映射为受支持的内联样式',
)
const unsafeSpanNodes = await markdownToNodes('<span style="background:url(javascript:alert(1));color:expression(alert(2))">安全</span>')
const unsafeSpanHtml = unsafeSpanNodes[0]?.kind === 'paragraph' ? unsafeSpanNodes[0].html : ''
assert.ok(unsafeSpanHtml.includes('安全'), '危险 span style 仍应保留文字')
assert.ok(!unsafeSpanHtml.includes('style=') && !unsafeSpanHtml.includes('javascript'), '危险 span style 不应进入渲染 HTML')

// 11.3 HTML details：降级为加粗 summary + 正文（OneNote 无折叠语义）
const detailsMd = ['<details>', '  <summary>点击展开</summary>', '  折叠内容在这里，默认隐藏。', '</details>'].join('\n')
const detailsNodes = await markdownToNodes(detailsMd)
assert.equal(detailsNodes[0]?.kind, 'paragraph', 'details 块应降级为段落')
if (detailsNodes[0]?.kind === 'paragraph') {
  assert.ok(detailsNodes[0].html.includes('<span style="font-weight:bold">点击展开</span>'), 'details summary 应加粗显示')
  assert.ok(detailsNodes[0].html.includes('<br/>'), 'details summary 与正文之间应有换行')
  assert.ok(detailsNodes[0].html.includes('折叠内容在这里，默认隐藏。'), 'details 正文应直接显示')
}
await checkRoundTrip('details 降级', detailsMd)
const detailsPreview = nodesToPreviewHtml(detailsNodes)
assert.ok(
  detailsPreview.includes('<span style="font-weight:bold">点击展开</span>') && detailsPreview.includes('<br/>'),
  '预览应保留 details 的加粗 summary 与换行',
)

// 11.4 HTML <pre><code> → 代码块节点
const preMd = ['<pre><code>const a = 1;', 'console.log(a);</code></pre>'].join('\n')
const preNodes = await markdownToNodes(preMd)
assert.equal(preNodes[0]?.kind, 'code', 'HTML pre/code 应解析为 code 节点')
if (preNodes[0]?.kind === 'code') {
  assert.equal(preNodes[0].lang, '', '无 class 的 pre 语言为空')
  assert.deepEqual(preNodes[0].lines.map((line) => line.source), ['const a = 1;', 'console.log(a);'], 'pre 内容应按行保留')
}
const preCase = await checkRoundTrip('HTML pre 代码块', preMd)
assert.ok(preCase.xml.includes('<one:Meta name="omk-type" content="code-"/>'), 'HTML pre 应写入 code 类型 Meta')
assert.ok(preCase.xml.includes('<one:Meta name="omk-html-source"'), 'HTML pre 原文应保存为 html-source Meta')
assert.ok(preCase.xml.includes('<one:Table'), 'HTML pre 应渲染为代码块表格容器')
const preLangNodes = await markdownToNodes('<pre><code class="language-js">const x = 1;</code></pre>')
assert.equal(preLangNodes[0]?.kind === 'code' ? preLangNodes[0].lang : '', 'js', 'code 的 language-* class 应识别语言')
assert.ok(nodesToPreviewHtml(preNodes).includes('const a = 1;'), '预览应显示 pre 代码内容')

// 11.5 HTML <table> → 表格节点
const htmlTableMd = [
  '<table>',
  '  <thead><tr><th>姓名</th><th>年龄</th></tr></thead>',
  '  <tbody>',
  '    <tr><td>张三</td><td>20</td></tr>',
  '    <tr><td>李四</td><td>25</td></tr>',
  '  </tbody>',
  '</table>',
].join('\n')
const htmlTableNodes = await markdownToNodes(htmlTableMd)
assert.equal(htmlTableNodes[0]?.kind, 'table', 'HTML table 应解析为 table 节点')
if (htmlTableNodes[0]?.kind === 'table') {
  assert.equal(htmlTableNodes[0].rows.length, 3, 'HTML 表格应读取全部 tr')
  assert.deepEqual(
    htmlTableNodes[0].rows.map((row) => row.map((cell) => cell.source)),
    [
      ['姓名', '年龄'],
      ['张三', '20'],
      ['李四', '25'],
    ],
    'HTML 表格单元格内容应按行列解析',
  )
}
const htmlTableCase = await checkRoundTrip('HTML table 表格', htmlTableMd)
assert.ok(htmlTableCase.xml.includes('<one:Table'), 'HTML 表格应生成 one:Table')
assert.ok(htmlTableCase.xml.includes('<one:Meta name="omk-html-source"'), 'HTML 表格原文应保存')
assert.ok(nodesToPreviewHtml(htmlTableNodes).includes('<table>'), '预览应输出表格')

// 11.6 HTML <ul>/<ol> → 列表节点（含嵌套）
const htmlListMd = ['<ul>', '  <li>项目一</li>', '  <li>项目二</li>', '</ul>'].join('\n')
const htmlListNodes = await markdownToNodes(htmlListMd)
assert.equal(htmlListNodes[0]?.kind, 'list', 'HTML ul 应解析为 list 节点')
if (htmlListNodes[0]?.kind === 'list') {
  assert.equal(htmlListNodes[0].ordered, false)
  assert.deepEqual(htmlListNodes[0].items.map((item) => item.source), ['项目一', '项目二'])
}
const htmlListCase = await checkRoundTrip('HTML ul 列表', htmlListMd)
assert.ok(htmlListCase.xml.includes('<one:List>'), 'HTML 列表应写入 one:List')
assert.ok(htmlListCase.xml.includes('omk-html-source'), 'HTML 列表原文应保存')
const nestedHtmlListMd = ['<ol>', '  <li>第一<ul><li>子项</li></ul></li>', '  <li>第二</li>', '</ol>'].join('\n')
const nestedHtmlListNodes = await markdownToNodes(nestedHtmlListMd)
assert.equal(nestedHtmlListNodes[0]?.kind, 'list', '嵌套 HTML ol 应解析为 list 节点')
if (nestedHtmlListNodes[0]?.kind === 'list') {
  assert.equal(nestedHtmlListNodes[0].ordered, true)
  assert.equal(nestedHtmlListNodes[0].items[0]?.blocks?.[0]?.kind, 'subitem', '嵌套 ul 应作为子列表项')
}
await checkRoundTrip('HTML 嵌套列表', nestedHtmlListMd)
assert.ok(nodesToPreviewHtml(htmlListNodes).includes('<ul>'), '预览应输出列表')
const twoHtmlListsMd = ['<ul>', '  <li>无序一</li>', '</ul>', '', '<ol>', '  <li>有序一</li>', '</ol>'].join('\n')
const twoHtmlListNodes = await markdownToNodes(twoHtmlListsMd)
assert.equal(twoHtmlListNodes.length, 2, '空行分隔的两个 HTML 列表应保持两个 list 节点')
await checkRoundTrip('相邻 HTML 列表', twoHtmlListsMd)
const mixedHtmlListMd = ['<ul>', '  <li>HTML 项</li>', '</ul>', '', '- Markdown 项'].join('\n')
await checkRoundTrip('HTML 与 Markdown 列表相邻', mixedHtmlListMd)

// 12. Mermaid：前端渲染的 PNG Base64 写入 one:Image，源码可还原
const mermaidSource = 'graph TD\n  A[开始] --> B{判断}\n  B -->|是| C[结束]'
const mermaidNodes: MdNode[] = [
  {
    kind: 'mermaid',
    source: mermaidSource,
    image: { format: 'png', data: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB', width: 640, height: 360 },
  },
]
assert.equal((await markdownToNodes('```mermaid\n' + mermaidSource + '\n```'))[0]?.kind, 'mermaid')
assert.equal((await markdownToNodes('```Mermaid\n' + mermaidSource + '\n```'))[0]?.kind, 'mermaid', '大写 Mermaid 围栏应识别为 mermaid')
// 列表项内的 markmap/mermaid 也应被渲染管线递归处理
const listDiagramNodes = await markdownToNodes('- 带图表：\n\n  ```markmap\n  # 根\n  ```')
const listDiagramRendered = await renderMermaidNodes(listDiagramNodes)
const listDiagramItem = listDiagramRendered[0]?.kind === 'list' ? listDiagramRendered[0].items[0] : null
assert.equal(
  listDiagramItem?.blocks?.[0]?.kind === 'node' ? listDiagramItem.blocks[0].node.kind : null,
  'code',
  '列表项内的 markmap 应递归执行渲染/回退逻辑',
)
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
// kanban/ticket 图表会输出 xlink:href，但根 svg 可能缺少 xmlns:xlink，导致 SVG 图片加载失败
assert.equal(
  ensureSvgNamespaces('<svg width="100%"><a xlink:href="https://example.com"></a></svg>'),
  '<svg xmlns:xlink="http://www.w3.org/1999/xlink" width="100%"><a xlink:href="https://example.com"></a></svg>',
  '缺少 xmlns:xlink 的 Mermaid SVG 应补齐命名空间',
)
const svgWithoutXlink = '<svg id="m"><g></g></svg>'
assert.equal(ensureSvgNamespaces(svgWithoutXlink), svgWithoutXlink, '无 xlink 的 SVG 不应改动')
const svgWithXlink = '<svg xmlns:xlink="http://www.w3.org/1999/xlink"><a xlink:href="x"></a></svg>'
assert.equal(ensureSvgNamespaces(svgWithXlink), svgWithXlink, '已有 xmlns:xlink 的 SVG 不应重复添加')
console.log('Mermaid 图表节点: 通过')

// 12.1 Markmap：源码保留在代码块中，渲染后的 PNG Base64 写入 one:Image，可还原为 ```markmap
const markmapSource = ['# 中心主题', '## 分支一', '- 要点 A', '- 要点 B', '## 分支二'].join('\n')
const markmapFence = '```markmap\n' + markmapSource + '\n```'
const markmapParsedNodes = await markdownToNodes(markmapFence)
assert.equal(markmapParsedNodes[0]?.kind, 'markmap', 'markmap 代码块应解析为 markmap 节点')
if (markmapParsedNodes[0]?.kind === 'markmap') {
  assert.equal(markmapParsedNodes[0].source, markmapSource, 'markmap 源码应完整保留')
  assert.equal(markmapParsedNodes[0].image, null, '未渲染前 markmap 图片应为空')
}
assert.ok(
  nodesToPreviewHtml(markmapParsedNodes).includes('class="markmap-pending" data-lang="markmap"'),
  '未渲染的 markmap 预览应保留源码占位',
)
const markmapNodes: MdNode[] = [
  {
    kind: 'markmap',
    source: markmapSource,
    image: { format: 'png', data: 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB', width: 640, height: 360 },
  },
]
const markmapXml = buildPageXml(markmapNodes, { pageId, name: 'test' })
assert.ok(markmapXml.includes('name="omk-type" content="markmap"'), '缺少 omk-type=markmap')
assert.ok(markmapXml.includes('<one:Image'), 'markmap 缺少 one:Image 节点')
assert.ok(markmapXml.includes('<one:Data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB</one:Data>'), 'markmap 图片 base64 未写入')
assert.ok(markmapXml.includes('content="# 中心主题&#xA;'), 'markmap omk-source 未用字符引用保存多行源码')
const parsedMarkmap = parseOneNotePage(markmapXml, parse)
assert.deepEqual(parsedMarkmap.nodes[0], markmapNodes[0], 'Markmap 节点读回不一致')
assert.ok(parsedMarkmap.markdown.startsWith('```markmap\n'), '未还原为可二次编辑的 markmap 代码块')
assert.ok(
  nodesToPreviewHtml(markmapNodes).includes('class="markmap"'),
  '已渲染的 markmap 预览应输出图片',
)
await checkRoundTrip('Markmap 思维导图', markmapFence)
assert.deepEqual(markmapDisplaySize(480, 240), { width: 360, height: 180 })
assert.deepEqual(markmapDisplaySize(1600, 800), { width: 520, height: 260 }, '超宽思维导图应等比缩到版心宽度')
// 无 DOM 环境无法运行 markmap-view：渲染应返回 null，并退回可见的代码块而不是空白占位
assert.equal(await renderMarkmap(markmapSource), null, '无 DOM 环境 markmap 渲染应返回 null')
const markmapFallbackNodes = await renderMermaidNodes(markmapParsedNodes)
assert.equal(markmapFallbackNodes[0]?.kind, 'code', 'markmap 渲染失败应退回普通代码块')
if (markmapFallbackNodes[0]?.kind === 'code') {
  assert.equal(markmapFallbackNodes[0].lang, 'markmap', 'markmap 回退代码块语言应保持 markmap')
  assert.deepEqual(
    markmapFallbackNodes[0].lines.map((line) => line.source),
    markmapSource.split('\n'),
    'markmap 回退代码块应保留完整源码',
  )
}
// 引用块内的 markmap 图片需要按引用可用宽度缩小，不能撑宽引用表格
const markmapQuoteNodes: MdNode[] = [
  {
    kind: 'blockquote',
    paragraphs: [],
    children: markmapNodes,
    blocks: [{ kind: 'node', node: markmapNodes[0]! }],
  },
]
const markmapQuoteXml = buildPageXml(markmapQuoteNodes, { pageId, name: 'test' })
assert.match(markmapQuoteXml, /<one:Size width="514" height="289\.1"/, '引用内 markmap 应按引用宽度缩放')
console.log('Markmap 图表节点: 通过')

// 13. 底层最小主题：不依赖当前外置外观，所有组件仍能生成合法 XML 并往返还原
const baseMd = [
  '# 标题',
  '',
  '正文 **粗体** *斜体* `行内代码` ==高亮== <mark>标签高亮</mark>',
  '',
  '- 列表项',
  '  - 嵌套项',
  '- [x] 任务',
  '1. 有序项',
  '',
  '> 引用段落',
  '> > 嵌套引用',
  '',
  '```ts',
  'const value = 1',
  '```',
  '',
  '| A | B |',
  '| --- | --- |',
  '| 1 | 2 |',
  '',
  '[toc]',
  '',
  '行内公式 $x^2$ 与块级公式：',
  '',
  '$$ a+b $$',
  '',
  '---',
  '',
  '![图片](assets/a.png)',
].join('\n')
const baseNodes = await markdownToNodes(baseMd, BASE_THEME)
const baseXml = buildPageXml(baseNodes, { pageId, name: 'base-test', theme: BASE_THEME })
const baseParsed = parseOneNotePage(baseXml, parse)
assert.equal(baseParsed.warnings.length, 0, `底层主题出现解析提醒：${baseParsed.warnings.join('；')}`)
assert.equal(baseParsed.markdown, baseMd, '底层主题 Markdown 往返结果不一致')
assert.ok(baseXml.includes('name="omk-theme" content="base"'), '底层主题应写入 omk-theme=base')
assert.ok(!baseXml.includes('#0D1117') && !baseXml.includes('#E2F5FE') && !baseXml.includes('#C9D1D9'), '底层主题不应包含当前外观的定制颜色')
assert.ok(!baseXml.includes('Microsoft YaHei'), '底层主题不应包含当前外观的定制字体')
assert.ok(!baseXml.includes('style=""'), '底层主题不应输出空 style 属性')
assert.ok(baseXml.includes('name="PageTitle" fontColor="automatic" highlightColor="automatic" font="Calibri Light" fontSize="20.0"'), '底层 PageTitle 应使用 OneNote 默认值')
assert.ok(baseXml.includes('name="p" fontColor="automatic" highlightColor="automatic" font="Calibri" fontSize="11.0" spaceBefore="0.0" spaceAfter="0.0"'), '底层 p 应使用 OneNote 默认段距 0')
assert.ok(baseXml.includes('name="h1" fontColor="#1E4E79" highlightColor="automatic" font="Calibri" fontSize="16.0"'), '底层 h1 应使用 OneNote 内置默认值')
assert.ok(baseXml.includes('name="h4" fontColor="#5B9BD5" highlightColor="automatic" font="Calibri" fontSize="12.0" italic="true"'), '底层 h4 应使用 OneNote 内置默认值')
assert.ok(baseXml.includes('<one:TagDef '), '底层主题仍需保留任务标记定义')
assert.ok(baseXml.includes('<one:List>') && baseXml.includes('<one:Tag '), '底层主题仍需保留列表与任务结构')
assert.ok(baseXml.includes('[if mathML]'), '底层主题仍需保留公式 MathML 结构')
assert.ok(baseXml.includes(TOC_PLACEHOLDER), '底层主题仍需保留目录链接占位')
console.log('底层主题最小外观: 通过')

// omk-font 的 JSON 只能经过一次 XML 属性转义，其他读取该元数据的插件（如 OneMark）会直接按 JSON 解析
{
  const fontXml = buildPageXml(await markdownToNodes('x'), { pageId, name: 'font-meta-test' })
  assert.ok(fontXml.includes('name="omk-font" content="{&quot;fontSize&quot;'), 'omk-font 在 XML 中应使用单次 &quot; 转义')
  assert.ok(!fontXml.includes('&amp;quot;'), 'omk-font 不应被二次转义成 &amp;quot;')
  const fontDoc = parse(fontXml)
  const meta = Array.from(fontDoc.getElementsByTagName('*')).find(
    (el) => el.localName === 'Meta' && el.getAttribute('name') === 'omk-font',
  )
  assert.equal(JSON.parse(meta?.getAttribute('content') ?? '{}').fontSize, '11pt', 'omk-font 解析后的 content 应是合法 JSON')
}

console.log('全部复杂用例通过')
