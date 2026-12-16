/**
 * 往返验证脚本（不进入打包产物）。
 *
 *   npx tsx scripts/roundtrip.ts                 解析 sample-page.xml → Markdown → 重新生成 XML → 再解析，比较是否稳定
 *   npx tsx scripts/roundtrip.ts --write         另外把带/不带 objectID 的两种页面 XML 写到 tmp/，供回写实验使用
 *   npx tsx scripts/roundtrip.ts --xml <path>    只解析指定页面 XML（例如 tmp/writeback-noids.xml），报告还原结果
 */
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { JSDOM } from 'jsdom'
import { buildPageXml, collectObjectIds } from '../src/core/xmlBuilder'
import { markdownToNodes } from '../src/core/markdown'
import { parseOneNotePage } from '../src/core/xmlParser'
import type { MdNode } from '../src/core/types'

const root = fileURLToPath(new URL('..', import.meta.url)).replace(/[\\/]$/, '')
const dom = new JSDOM('')
const parse = (xml: string): Document => new dom.window.DOMParser().parseFromString(xml, 'application/xml') as unknown as Document

function assertWellFormed(label: string, xml: string): void {
  const error = parse(xml).getElementsByTagName('parsererror').item(0)
  if (error) throw new Error(`${label} 不是良构 XML：${error.textContent}`)
}

function report(label: string, xml: string) {
  assertWellFormed(label, xml)
  const page = parseOneNotePage(xml, parse)
  console.log(`=== ${label} ===`)
  console.log(`页面：${page.name}  ID：${page.pageId}`)
  console.log(`节点：${page.nodes.map((node) => node.kind).join(', ')}`)
  console.log(`提醒：${page.warnings.length ? page.warnings.join('；') : '（无）'}`)
  console.log('--- 还原的 Markdown ---')
  console.log(page.markdown)
  return page
}

const args = process.argv.slice(2)
const xmlArg = args.indexOf('--xml')
if (xmlArg !== -1) {
  report(args[xmlArg + 1], readFileSync(args[xmlArg + 1], 'utf8'))
  process.exit(0)
}

const sampleXml = readFileSync(`${root}/sample-page.xml`, 'utf8')
const sample = report('sample-page.xml', sampleXml)
console.log('\n=== sample 页面级 Meta ===')
for (const [name, content] of Object.entries(sample.pageMeta)) console.log(`${name} = ${content.slice(0, 70)}`)
console.log(`\n=== sample Outline Meta ===\n${JSON.stringify(sample.outlineMeta)}`)

// 稳定性：还原出的 Markdown → 节点 → XML → 再还原
const nodes: MdNode[] = await markdownToNodes(sample.markdown)
const rebuilt = buildPageXml(nodes, { pageId: sample.pageId, name: sample.name, lang: 'zh-CN' })
const second = report('重新生成的页面', rebuilt)
console.log('\n=== 稳定性 ===')
console.log(`第一次还原 ${sample.markdown.length} 字符，重新生成后再还原 ${second.markdown.length} 字符`)
if (sample.markdown === second.markdown) console.log('一致：Markdown → XML → Markdown 无损')
else {
  console.log('不一致，差异（- 第一次 / + 第二次）：')
  const a = sample.markdown.split('\n')
  const b = second.markdown.split('\n')
  for (let i = 0; i < Math.max(a.length, b.length); i++) {
    if (a[i] !== b[i]) console.log(`  行 ${i + 1}\n    - ${JSON.stringify(a[i])}\n    + ${JSON.stringify(b[i])}`)
  }
  throw new Error('往返结果不一致：Markdown → XML → Markdown 不再是无损转换')
}

if (args.includes('--write')) {
  mkdirSync(`${root}/tmp`, { recursive: true })
  const options = { pageId: '{00000000-0000-0000-0000-000000000000}{1}{B0}', name: 'MarkdownAddIn React 回写测试', lang: 'zh-CN' }
  const withIds = buildPageXml(nodes, { ...options, objectIds: ['{00000000-0000-0000-0000-000000000000}{1}{B0}'] })
  const withoutIds = buildPageXml(nodes, options)
  assertWellFormed('带 objectID 的页面', withIds)
  assertWellFormed('不带 objectID 的页面', withoutIds)
  writeFileSync(`${root}/tmp/test-page-ids.xml`, withIds, 'utf8')
  writeFileSync(`${root}/tmp/test-page-noids.xml`, withoutIds, 'utf8')
  console.log(`\n已写出 tmp/test-page-ids.xml（${withIds.length} 字符）与 tmp/test-page-noids.xml（${withoutIds.length} 字符）`)

  // 原地更新变体：复用最近一次 OneNote 读回页面里的 objectID
  const readback = `${root}/tmp/writeback-noids.xml`
  if (existsSync(readback)) {
    const existing = readFileSync(readback, 'utf8')
    const ids = collectObjectIds(existing)
    const pageId = /<one:Page\b[^>]*\bID="([^"]*)"/.exec(existing)?.[1] ?? ''
    const reused = buildPageXml(nodes, { ...options, pageId, objectIds: ids })
    assertWellFormed('复用 objectID 的页面', reused)
    writeFileSync(`${root}/tmp/test-page-reuse.xml`, reused, 'utf8')
    writeFileSync(`${root}/tmp/writeback-reuse.page`, pageId, 'utf8')
    console.log(`已写出 tmp/test-page-reuse.xml（复用 ${ids.length} 个 ID，目标页面 ${pageId}）`)
  }
}
