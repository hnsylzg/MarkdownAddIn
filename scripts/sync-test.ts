/**
 * 原地更新的对象匹配测试（不进入打包产物）。
 *   npx tsx scripts/sync-test.ts
 *
 * 用脚本模拟 OneNote 读回：为 builder 生成的每个对象补上 objectID，
 * 再验证更新 XML 中：精确匹配/改写行沿用 ID、新插入行无 ID、已删除行的 ID 完全消失。
 */
import assert from 'node:assert/strict'
import { JSDOM } from 'jsdom'
import { markdownToNodes } from '../src/core/markdown'
import { buildPageXml } from '../src/core/xmlBuilder'
import { createSyncPlan, indexExistingPage, sourcesFromNodes, structureAnchor, type SourceEntry } from '../src/core/objectSync'
import { parseOneNotePage } from '../src/core/xmlParser'
import type { MdNode } from '../src/core/types'

const dom = new JSDOM('')
const parse = (xml: string): Document => new dom.window.DOMParser().parseFromString(xml, 'application/xml') as unknown as Document
const pageId = '{11111111-1111-4111-8111-111111111111}{1}{B0}'
const pageName = '同步测试页'

/** 模拟 OneNote 的读回结果：给所有对象补上稳定、可识别的 objectID。 */
function simulateOneNoteIds(xml: string): string {
  let counter = 0
  return xml.replace(/<one:(OE|Outline|Table|Row|Cell)\b([^>]*?)(\/?)>/g, (_match, tag: string, attrs: string, slash: string) => {
    if (/\bobjectID=/.test(attrs)) return `<one:${tag}${attrs}${slash}>`
    const id = `{00000000-0000-0000-0000-000000000001}{${counter++}}{B0}`
    return `<one:${tag}${attrs} objectID="${id}"${slash}>`
  })
}

function idBySource(entries: SourceEntry[]): Map<string, string | null> {
  const map = new Map<string, string | null>()
  for (const entry of entries) if (!map.has(entry.source)) map.set(entry.source, entry.objectId)
  return map
}

interface Expectation {
  /** 更新后 XML 里的 omk-source；removed 时是旧页面里的源码 */
  source: string
  /** 被改写的行对应的旧源码；未改写时省略 */
  oldSource?: string
  kind: 'reused' | 'new' | 'removed'
}

async function checkCase(label: string, before: string, after: string, expectations: Expectation[]) {
  const beforeNodes: MdNode[] = await markdownToNodes(before)
  const afterNodes: MdNode[] = await markdownToNodes(after)
  const originalXml = simulateOneNoteIds(buildPageXml(beforeNodes, { pageId, name: pageName }))
  const oldIndex = indexExistingPage(originalXml, parse)
  const oldIds = idBySource(oldIndex.sources)

  assert.deepEqual(oldIndex.sources.map((entry) => entry.source), sourcesFromNodes(beforeNodes), `${label}: 测试前提失败，读回源码顺序与节点顺序不一致`)

  const plan = createSyncPlan(originalXml, afterNodes, parse)
  const updatedXml = buildPageXml(afterNodes, { pageId, name: pageName, objectIds: plan })
  const newIndex = indexExistingPage(updatedXml, parse)
  const newIds = idBySource(newIndex.sources)
  const updatedIdAttrs = new Set(updatedXml.match(/\bobjectID="[^"]*"/g) ?? [])
  const detail: string[] = []

  for (const { source, oldSource, kind } of expectations) {
    const oldId = oldIds.get(oldSource ?? source)
    const newId = newIds.get(source) ?? null
    if (kind === 'removed') {
      assert.ok(oldId, `${label}: 测试前提失败，旧页面里没有「${source}」`)
      assert.ok(!updatedIdAttrs.has(`objectID="${oldId}"`), `${label}: 已删除的「${source}」的 objectID 仍在更新 XML 中`)
      assert.equal(newIds.has(source), false, `${label}: 已删除的「${source}」仍出现在源码映射中`)
    } else {
      assert.equal(newIds.has(source), true, `${label}: 「${source}」没有写入更新 XML`)
      if (kind === 'new') {
        assert.equal(newId, null, `${label}: 新插入的「${source}」不应带 objectID`)
      } else {
        assert.ok(oldId, `${label}: 测试前提失败，旧页面里没有「${oldSource ?? source}」`)
        assert.equal(newId, oldId, `${label}: 「${source}」应沿用「${oldSource ?? source}」的 objectID`)
        assert.ok(updatedIdAttrs.has(`objectID="${oldId}"`), `${label}: 「${source}」的 objectID 未出现在更新 XML 中`)
      }
    }
    detail.push(`${source}=${kind}`)
  }

  assert.deepEqual(newIndex.structuralIds.slice(0, 2), oldIndex.structuralIds.slice(0, 2), `${label}: 标题/大纲的 objectID 未保留`)
  assert.deepEqual(newIndex.sources.map((entry) => entry.source), sourcesFromNodes(afterNodes), `${label}: 更新 XML 的源码顺序不正确`)

  const restored = parseOneNotePage(updatedXml, parse)
  assert.equal(restored.markdown, after, `${label}: 更新 XML 还原出的 Markdown 与预期不一致`)

  console.log(`${label}: 通过（${detail.join('，')}）`)
}

const firstMd = ['# 标题', '第一段原文', '第二段原文', '第三段原文', '第四段原文'].join('\n\n')
const firstUpdated = ['# 标题', '第一段原文', '第二段修改后', '新插入的段落', '第四段原文'].join('\n\n')
await checkCase('案例一：修改一行 + 中间插入 + 删除一行', firstMd, firstUpdated, [
  { source: '# 标题', kind: 'reused' },
  { source: '第一段原文', kind: 'reused' },
  { source: '第二段修改后', oldSource: '第二段原文', kind: 'reused' },
  { source: '新插入的段落', kind: 'new' },
  { source: '第三段原文', kind: 'removed' },
  { source: '第四段原文', kind: 'reused' },
])

const secondMd = ['# 标题', '第一段', '- 列表项一\n- 列表项二', '```js\nconst a = 1\n```', '结尾段'].join('\n\n')
const secondUpdated = ['# 标题', '第一段', '- 列表项一改写\n- 新列表项\n- 列表项二', '```js\nconst a = 2\n```', '结尾段'].join('\n\n')
await checkCase('案例二：列表项改写/新增 + 代码行改写', secondMd, secondUpdated, [
  { source: '列表项一改写', oldSource: '列表项一', kind: 'reused' },
  { source: '新列表项', kind: 'new' },
  { source: '列表项二', kind: 'reused' },
  { source: 'const a = 2', oldSource: 'const a = 1', kind: 'reused' },
])

// 案例三：整块替换代码块时，引用块/表格的结构 ID 不应按文档顺序漂移
const driftBefore = ['# 标题', '段落 P', '```js\nconst a = 1\n```', '> 引用原文', '| A | B |\n| --- | --- |\n| 1 | 2 |'].join('\n\n')
const driftAfter = ['# 标题', '段落 P', '```py\nnew = 2\n```', '> 引用原文', '| A | B |\n| --- | --- |\n| 1 | 2 |'].join('\n\n')
const driftBeforeNodes = await markdownToNodes(driftBefore)
const driftAfterNodes = await markdownToNodes(driftAfter)
const driftOldXml = simulateOneNoteIds(buildPageXml(driftBeforeNodes, { pageId, name: pageName }))
const driftOldIndex = indexExistingPage(driftOldXml, parse)
const driftPlan = createSyncPlan(driftOldXml, driftAfterNodes, parse)
const driftUpdatedXml = buildPageXml(driftAfterNodes, { pageId, name: pageName, objectIds: driftPlan })
const driftNewIndex = indexExistingPage(driftUpdatedXml, parse)

const preservedAnchors = [
  structureAnchor('blockquote', '引用原文', 0),
  structureAnchor('Table', '引用原文', 0),
  structureAnchor('Row', '引用原文', 0),
  structureAnchor('Cell', '引用原文', 0),
  structureAnchor('table', 'A', 0),
  structureAnchor('Table', 'A', 0),
  structureAnchor('Row', 'A', 0),
  structureAnchor('Cell', 'A', 0),
  structureAnchor('Cell', 'B', 0),
  structureAnchor('Row', '1', 0),
  structureAnchor('Cell', '1', 0),
  structureAnchor('Cell', '2', 0),
]
for (const key of preservedAnchors) {
  const oldIds = driftOldIndex.anchored.get(key) ?? []
  assert.ok(oldIds.length > 0, `结构漂移测试前提失败：旧页面缺少锚点 ${JSON.stringify(key)}`)
  assert.deepEqual(driftNewIndex.anchored.get(key), oldIds, `结构锚点 ${JSON.stringify(key)} 的 objectID 发生了漂移`)
}
const replacedCodeAnchors = [
  structureAnchor('code', 'const a = 1', 0),
  structureAnchor('Table', 'const a = 1', 0),
  structureAnchor('Row', 'const a = 1', 0),
  structureAnchor('Cell', 'const a = 1', 0),
]
for (const key of replacedCodeAnchors) {
  for (const id of driftOldIndex.anchored.get(key) ?? []) {
    assert.ok(!driftUpdatedXml.includes(`objectID="${id}"`), `被替换代码块的 objectID ${id} 仍残留在更新 XML 中`)
  }
}
assert.equal(parseOneNotePage(driftUpdatedXml, parse).markdown, driftAfter, '结构漂移用例还原结果不一致')
console.log('案例三：整块替换代码块 + 稳定引用/表格结构 ID: 通过（12 个结构锚点保留，旧块 ID 已清除）')

// 案例四：页面开头列表的容器（omk-type=list）作为结构对象锚定，列表修改时复用 objectID
const listBeforeNodes = await markdownToNodes('- 列表项一\n- 列表项二')
const listAfterNodes = await markdownToNodes('- 列表项一\n- 列表项二改写')
const listOldXml = simulateOneNoteIds(buildPageXml(listBeforeNodes, { pageId, name: pageName }))
const listOldIndex = indexExistingPage(listOldXml, parse)
const listAnchor = structureAnchor('list', '列表项一', 0)
const listOldIds = listOldIndex.anchored.get(listAnchor) ?? []
assert.ok(listOldIds.length > 0, '测试前提失败：旧页面缺少开头列表容器锚点')
const listPlan = createSyncPlan(listOldXml, listAfterNodes, parse)
const listUpdatedXml = buildPageXml(listAfterNodes, { pageId, name: pageName, objectIds: listPlan })
assert.ok(listUpdatedXml.includes(`objectID="${listOldIds[0]}"`), '开头列表容器没有沿用旧 objectID')
// 删除整个列表后，旧容器 objectID 不应残留
const listRemovedNodes = await markdownToNodes('结尾段')
const listRemovedXml = buildPageXml(listRemovedNodes, { pageId, name: pageName, objectIds: createSyncPlan(listOldXml, listRemovedNodes, parse) })
assert.ok(!listRemovedXml.includes(`objectID="${listOldIds[0]}"`), '已删除列表的容器 objectID 仍在更新 XML 中')
console.log('案例四：开头列表容器锚定与复用: 通过')

console.log('全部同步用例通过')
