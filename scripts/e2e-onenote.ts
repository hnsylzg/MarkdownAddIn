/**
 * 真实 OneNote 端到端增量回写实测。
 *   npx tsx scripts/e2e-onenote.ts
 *
 * 流程与 Ctrl+Enter / Ctrl+, 的前端逻辑一致：
 * 创建独立测试页 → 初始写入 → 修改/插入/删除/改代码块与公式 → 复用 objectID 原地更新
 * → 读回还原 Markdown → 校验 ID 复用与无旧节点残留 → 删除测试页。
 */
import assert from 'node:assert/strict'
import { execFile } from 'node:child_process'
import { promisify } from 'node:util'
import fs from 'node:fs/promises'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { JSDOM } from 'jsdom'
import { markdownToNodes } from '../src/core/markdown'
import { buildPageXml } from '../src/core/xmlBuilder'
import { createSyncPlan, indexExistingPage, sourcesFromNodes } from '../src/core/objectSync'
import { parseOneNotePage, nodesToMarkdown, type ParseXml } from '../src/core/xmlParser'

const execFileAsync = promisify(execFile)
const root = fileURLToPath(new URL('..', import.meta.url))
const tmp = path.join(root, 'tmp')
const helper = path.join(root, 'scripts', 'onenote-com-helper.ps1')
const marker = path.join(tmp, 'e2e-lifecycle.page')
const pageName = 'OneMark 端到端增量回写测试'

const parse: ParseXml = (xml) =>
  new JSDOM(xml, { contentType: 'application/xml' }).window.document as unknown as Document

async function com(command: string, args: string[] = []): Promise<string> {
  const { stdout, stderr } = await execFileAsync(
    'powershell.exe',
    ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', helper, '-Command', command, ...args],
    { cwd: root, encoding: 'utf8', timeout: 60_000 },
  )
  if (stderr.trim()) process.stderr.write(stderr)
  return stdout.trim()
}

async function writeTmp(name: string, content: string): Promise<string> {
  const file = path.join(tmp, name)
  await fs.writeFile(file, content, 'utf8')
  return file
}

function sourceIds(xml: string): Map<string, string[]> {
  const map = new Map<string, string[]>()
  for (const entry of indexExistingPage(xml, parse).sources) {
    if (!entry.objectId) continue
    const list = map.get(entry.source) ?? []
    list.push(entry.objectId)
    map.set(entry.source, list)
  }
  return map
}

const initialMarkdown = `# OneMark 端到端测试

第一段：原始内容 A。

第二段：将要被修改的段落 B。

第三段：将被删除的段落 C。

- 列表项一
- 列表项二

\`\`\`python
a = 1
b = 2
\`\`\`

$$ x^2 + y^2 = z^2 $$
`

const editedMarkdown = `# OneMark 端到端测试

第一段：原始内容 A。

第二段：已修改内容 B2。

新插入的段落 D。

- 列表项一
- 列表项二

\`\`\`python
a = 100
b = 2
\`\`\`

$$ x^2 + y^2 = r^2 $$
`

let pageId = ''
try {
  pageId = await com('create')
  assert.ok(pageId, 'OneNote 没有返回测试页 ID')
  await fs.writeFile(marker, pageId, 'utf8')
  console.log(`已创建独立测试页：${pageId}`)

  // 1) 初始写入（与首次 Ctrl+Enter 相同：新页不带 objectID）
  const nodes0 = await markdownToNodes(initialMarkdown)
  const initialXml = buildPageXml(nodes0, { pageId, name: pageName, lang: 'zh-CN' })
  const initialFile = await writeTmp('e2e-initial.xml', initialXml)
  console.log(await com('write', ['-InputFile', initialFile]))

  const readback0File = path.join(tmp, 'e2e-readback-0.xml')
  await com('read', ['-PageId', pageId, '-OutputFile', readback0File])
  const readback0 = await fs.readFile(readback0File, 'utf8')
  assert.equal(parseOneNotePage(readback0, parse).markdown, nodesToMarkdown(nodes0), '初始写入后还原不一致')
  console.log(`初始写入成功：${readback0.length} 字符，${indexExistingPage(readback0, parse).sources.length} 个源码对象`)

  // 2) 增量编辑：修改段落、中间插入、删除一段、改代码块与公式
  const nodes1 = await markdownToNodes(editedMarkdown)
  const plan = createSyncPlan(readback0, nodes1, parse)
  // buildPageXml 会消费 bySource 的队列，先保存计划中的 ID 再做断言
  const plannedIds = [...plan.bySource.values()].flat()
  assert.ok(plannedIds.length > 0, '增量更新没有复用任何 objectID')
  const updatedXml = buildPageXml(nodes1, { pageId, name: pageName, lang: 'zh-CN', objectIds: plan })
  const updatedFile = await writeTmp('e2e-updated.xml', updatedXml)
  console.log(await com('write', ['-InputFile', updatedFile]))

  const readback1File = path.join(tmp, 'e2e-readback-1.xml')
  await com('read', ['-PageId', pageId, '-OutputFile', readback1File])
  const readback1 = await fs.readFile(readback1File, 'utf8')

  // 3) Ctrl+, 等价的读回还原
  const restored = parseOneNotePage(readback1, parse).markdown
  assert.equal(restored, nodesToMarkdown(nodes1), '增量更新后 Ctrl+, 还原结果与编辑后源码不一致')

  // 4) ID 复用与无残留校验
  const before = sourceIds(readback0)
  const after = sourceIds(readback1)
  const unchanged = [
    '第一段：原始内容 A。',
    '列表项一',
    '列表项二',
  ]
  for (const source of unchanged) {
    assert.ok(before.get(source)?.length, `初始页面里缺少源码「${source}」`)
    assert.deepEqual(after.get(source), before.get(source), `未变化的源码「${source}」没有复用 objectID`)
  }
  const expectedSources = sourcesFromNodes(nodes1)
  const actualSources = indexExistingPage(readback1, parse).sources.map((entry) => entry.source)
  assert.deepEqual(actualSources, expectedSources, '读回后的源码对象序列与编辑后源码不一致')

  const staleSources = ['第二段：将要被修改的段落 B。', '第三段：将被删除的段落 C。']
  for (const source of staleSources) {
    assert.ok(!readback1.includes(source), `旧节点残留：${source}`)
  }
  const allIds = new Set(indexExistingPage(readback1, parse).sources.map((entry) => entry.objectId))
  for (const id of plannedIds) assert.ok(allIds.has(id), `计划复用的 objectID 未出现在读回页面：${id}`)

  console.log(
    `增量回写通过：复用 ${plannedIds.length} 个 objectID，源码对象 ${before.size} → ${actualSources.length}，旧节点已清除`,
  )
  console.log('Ctrl+, 读回还原通过：Markdown 与编辑后源码逐字一致')

  // 5) 错误路径：不存在的页面必须抛出明确错误，而不是静默失败
  const missingId = '{00000000-0000-0000-0000-000000000000}{1}{B0}'
  await assert.rejects(
    () => com('read', ['-PageId', missingId, '-OutputFile', path.join(tmp, 'e2e-missing.xml')]),
    /OneNote|页面|COM|HRESULT|GetPageContent/i,
  )
  console.log('异常路径通过：读取不存在页面返回明确错误')
} finally {
  if (pageId) {
    try {
      console.log(await com('delete', ['-PageId', pageId]))
      console.log(`测试页已清理：${pageId}`)
    } catch (error) {
      console.error(`清理测试页失败，请手动删除 ${pageId}：${(error as Error).message}`)
      process.exitCode = 1
    }
    await fs.rm(marker, { force: true })
  }
}
