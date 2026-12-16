import { useEffect, useMemo, useRef, useState } from 'react'
import CodeMirror from '@uiw/react-codemirror'
import { markdown } from '@codemirror/lang-markdown'
import samplePageXml from '../sample-page.xml?raw'
import { markdownToNodes, nodesToPreviewHtml } from './core/markdown'
import { buildPageXml } from './core/xmlBuilder'
import { createSyncPlan } from './core/objectSync'
import { renderMermaidNodes } from './core/mermaid'
import { parseOneNotePage } from './core/xmlParser'
import { createDefaultHost, type OneNoteHost, type OneNotePage } from './host/onenoteHost'
import { handleAppShortcut } from './core/shortcuts'
import type { MdNode } from './core/types'

const SAMPLE_MARKDOWN = `Markdown

# 一级标题测试

这是一段包含**加粗**、*斜体*、\`行内代码\`以及[超链接](https://example.com)的普通测试段落。

## 二级标题：列表与引用

- 无序列表第一项
- 无序列表第二项
  - 嵌套子项
1. 有序列表第一项
2. 有序列表第二项
- [x] 已完成任务
- [ ] 待办任务

> 这是一段引用块测试，用来观察 OneNote XML 中引用边框与内边距的生成结构。

### 三级标题：代码块与表格

\`\`\`python
def hello_markdownaddin(name: str) -> str:
    # 测试语法高亮与单格表格容器
    return f"Hello, {name}!"
\`\`\`

| **元素类型** | **预期 XML 节点** | **备注** |
| --- | --- | --- |
| 代码块 | \`one:Table\` | 带背景色与等宽字体 |
| 元数据 | \`one:Meta\` | 保存原始 Markdown |

#### 四级标题：数学公式与图表

行内公式测试：$E = mc^2$

块级公式测试：

$$ \\int_{0}^{\\infty} e^{-x^2} dx = \\frac{\\sqrt{\\pi}}{2} $$
`

const PAGE_NAME = 'Markdown 回写测试'

type Tab = 'xml' | 'preview' | 'restored'

function tryParsePage(xml: string) {
  try {
    return parseOneNotePage(xml)
  } catch {
    return null
  }
}

function useDebounced<T>(value: T, delay: number): T {
  const [debounced, setDebounced] = useState(value)
  useEffect(() => {
    const timer = setTimeout(() => setDebounced(value), delay)
    return () => clearTimeout(timer)
  }, [value, delay])
  return debounced
}

export default function App() {
  const [source, setSource] = useState(SAMPLE_MARKDOWN)
  const [nodes, setNodes] = useState<MdNode[]>([])
  const [xml, setXml] = useState('')
  const [tab, setTab] = useState<Tab>('xml')
  const [restored, setRestored] = useState('')
  const [pageId, setPageId] = useState('')
  const [activePageName, setActivePageName] = useState('')
  const [syncedSource, setSyncedSource] = useState('')
  const [syncState, setSyncState] = useState<'ready' | 'syncing' | 'synced' | 'error'>('ready')
  const [log, setLog] = useState<string[]>([])
  const [busy, setBusy] = useState(false)
  const [status, setStatus] = useState('就绪')
  const hostRef = useRef<OneNoteHost | null>(null)
  if (!hostRef.current) hostRef.current = createDefaultHost(samplePageXml)
  const host = hostRef.current
  const debouncedSource = useDebounced(source, 400)
  const dirty = source !== syncedSource
  const syncText = { ready: '就绪', syncing: '同步中…', synced: '已同步', error: '失败' }[syncState]

  const appendLog = (message: string) => setLog((entries) => [...entries.slice(-200), `${new Date().toLocaleTimeString()}  ${message}`])

  const rememberPage = (page: OneNotePage) => {
    if (page.pageId) setPageId(page.pageId)
    if (page.name) setActivePageName(page.name)
  }

  useEffect(() => {
    let cancelled = false
    markdownToNodes(debouncedSource)
      .then((result) => renderMermaidNodes(result))
      .then((result) => {
        if (cancelled) return
        setNodes(result)
        setXml(buildPageXml(result, { pageId: pageId || '{00000000-0000-0000-0000-000000000000}{1}{B0}', name: PAGE_NAME }))
      })
      .catch((error: unknown) => appendLog(`转换失败：${(error as Error).message}`))
    return () => {
      cancelled = true
    }
  }, [debouncedSource, pageId])

  const previewHtml = useMemo(() => nodesToPreviewHtml(nodes), [nodes])

  const run = async (label: string, action: () => Promise<void>, trackSync = true) => {
    setBusy(true)
    setStatus(`${label}中…`)
    if (trackSync) setSyncState('syncing')
    try {
      await action()
      setStatus((current) => (current.endsWith('中…') ? `${label}完成` : current))
      if (trackSync) setSyncState('synced')
    } catch (error) {
      const message = (error as Error).message
      // 状态栏直接显示中文原因，避免用户只看到“失败”却不知道 OneNote 出了什么问题
      setStatus(`${label}失败：${message}`)
      if (trackSync) setSyncState('error')
      appendLog(`${label}失败：${message}`)
    } finally {
      setBusy(false)
    }
  }

  const restoreFromXml = (pageXml: string) => {
    const page = parseOneNotePage(pageXml)
    setPageId(page.pageId)
    setRestored(page.markdown)
    setTab('restored')
    appendLog(`已从 XML 还原 ${page.nodes.length} 个节点${page.warnings.length ? `，${page.warnings.length} 条提醒` : ''}`)
  }

  // 启动时尽量读取活动页标题；OneNote 未打开时静默跳过，不干扰本地样本模式。
  useEffect(() => {
    if (!host.readActivePage) return
    let cancelled = false
    void host.readActivePage(false)
      .then((page) => { if (!cancelled) rememberPage(page) })
      .catch(() => { /* 后续手动操作仍会重试 */ })
    return () => { cancelled = true }
  }, [])

  /** 用最新源码生成节点（含 Mermaid 渲染），避免快捷键用到防抖前的旧内容。 */
  const buildNodes = async () => renderMermaidNodes(await markdownToNodes(source))

  /** Ctrl+Enter：渲染当前源码并以按源码复用 objectID 的方式写入 OneNote。 */
  const renderAndWrite = () =>
    run('一键渲染回写', async () => {
      const targetNodes = await buildNodes()
      let targetId = pageId
      let currentName = PAGE_NAME
      let existingXml = ''

      if (host.readActivePage) {
        const active = await host.readActivePage(false)
        rememberPage(active)
        targetId = active.pageId || targetId
        currentName = active.name || currentName
        existingXml = active.xml
      } else if (targetId) {
        const current = await host.readPage(targetId)
        currentName = current.name || currentName
        existingXml = current.xml
      }

      if (!targetId) {
        const created = host.createTestPage
          ? await host.createTestPage(PAGE_NAME)
          : host.createPage
            ? await host.createPage(PAGE_NAME)
            : null
        if (!created) throw new Error('当前宿主不支持创建页面')
        rememberPage(created)
        targetId = created.pageId
      }

      const options = { pageId: targetId, name: currentName, lang: 'zh-CN' }
      // 已有页面按 omk-source 匹配复用 ID；新页面不带 ID，交给 OneNote 分配
      const updated = existingXml.trim()
        ? buildPageXml(targetNodes, { ...options, objectIds: createSyncPlan(existingXml, targetNodes) })
        : buildPageXml(targetNodes, options)

      const written = host.writeActivePage
        ? await host.writeActivePage(updated)
        : await host.writePage(targetId, updated)
      const readback = written.xml || updated
      rememberPage(written)
      setPageId(written.pageId || targetId)
      setXml(readback)
      setSyncedSource(source)
      try {
        setRestored(parseOneNotePage(readback).markdown)
      } catch {
        setRestored(source)
      }
      appendLog(`已一键渲染回写到页面「${written.name || currentName}」`)
      setStatus(`已回写到「${written.name || currentName}」`)
    })

  /** Ctrl+,：优先从当前选区还原源码，选区没有 omk-source 时退回整页。 */
  const loadFromOneNote = () =>
    run('载入源码', async () => {
      const readPage = async (selectionOnly: boolean) => {
        if (host.readActivePage) return host.readActivePage(selectionOnly)
        const id = pageId || (await host.listPages?.())?.[0]?.pageId
        if (!id) throw new Error('还没有页面 ID，且当前宿主不支持读取活动页面')
        return host.readPage(id)
      }
      let page = await readPage(true)
      let parsed = tryParsePage(page.xml)
      if (!parsed || parsed.nodes.length === 0) {
        page = await readPage(false)
        parsed = tryParsePage(page.xml)
      }
      if (!parsed) throw new Error('当前页面 XML 无法解析为 Markdown')
      rememberPage(page)
      setSource(parsed.markdown)
      setSyncedSource(parsed.markdown)
      setPageId(page.pageId)
      setXml(page.xml)
      setRestored(parsed.markdown)
      setTab('restored')
      appendLog(`已从 OneNote「${page.name}」载入源码（${parsed.nodes.length} 个节点）`)
      setStatus(`已从「${page.name}」载入 ${parsed.nodes.length} 个节点`)
    })

  useEffect(() => {
    // window 捕获阶段先于 CodeMirror 的 keymap；快捷键判定集中到 core/shortcuts.ts 便于测试。
    const onKeyDown = (event: KeyboardEvent) =>
      handleAppShortcut(event, {
        busy,
        onRenderWrite: () => void renderAndWrite(),
        onLoadSource: () => void loadFromOneNote(),
      })
    window.addEventListener('keydown', onKeyDown, true)
    return () => window.removeEventListener('keydown', onKeyDown, true)
  }, [busy, renderAndWrite, loadFromOneNote])

  useEffect(() => {
    // COM 加载项的功能区按钮与本页切换轮询通过自定义事件驱动 React。
    const onActivePageChanged = (event: Event) => {
      const detail = (event as CustomEvent<OneNotePage>).detail
      if (detail) rememberPage(detail)
    }
    const onLoadSource = () => void loadFromOneNote()
    const onRenderWrite = () => void renderAndWrite()
    window.addEventListener('markdownaddin:active-page-changed', onActivePageChanged)
    window.addEventListener('markdownaddin:load-source', onLoadSource)
    window.addEventListener('markdownaddin:render-write', onRenderWrite)
    return () => {
      window.removeEventListener('markdownaddin:active-page-changed', onActivePageChanged)
      window.removeEventListener('markdownaddin:load-source', onLoadSource)
      window.removeEventListener('markdownaddin:render-write', onRenderWrite)
    }
  }, [loadFromOneNote, renderAndWrite])

  return (
    <div className="app">
      <header className="toolbar">
        <strong>Markdown</strong>
        <span className="host">宿主：{host.label}</span>
        <input value={pageId} onChange={(event) => setPageId(event.target.value)} placeholder="页面 ID（读取或回写时使用）" />
        <button disabled={busy} title="Ctrl+Enter" onClick={() => void renderAndWrite()}>一键渲染回写</button>
        <button disabled={busy} title="Ctrl+," onClick={() => void loadFromOneNote()}>载入当前页面源码</button>
        <button disabled={busy} onClick={() => void run('生成 XML', async () => appendLog(`已生成 ${xml.length} 字符的页面 XML`), false)}>
          生成 XML
        </button>
        <button disabled={busy} onClick={() => void run('还原', async () => restoreFromXml(xml), false)}>
          从 XML 还原 Markdown
        </button>
        <button
          disabled={busy}
          onClick={() =>
            void run('读取页面', async () => {
              const page = await host.readPage(pageId)
              rememberPage(page)
              setXml(page.xml)
              restoreFromXml(page.xml)
              appendLog(`已读取页面「${page.name}」`)
            })
          }
        >
          读取 OneNote 页面
        </button>
        <button
          disabled={busy || (!pageId && !host.readActivePage)}
          onClick={() =>
            void run('原地更新', async () => {
              // 已有页面必须复用 OneNote 读回的 objectID，否则写入会变成追加；
              // 按 omk-source 匹配可保证修改行沿用 ID、新插入行由 OneNote 分配、删除行不残留
              const targetNodes = await buildNodes()
              setNodes(targetNodes)
              let targetId = pageId
              let pageName = PAGE_NAME
              let existingXml = ''
              if (host.readActivePage) {
                const active = await host.readActivePage(false)
                rememberPage(active)
                targetId = active.pageId || targetId
                pageName = active.name || pageName
                existingXml = active.xml
              } else if (targetId) {
                const current = await host.readPage(targetId)
                rememberPage(current)
                pageName = current.name || pageName
                existingXml = current.xml
              }
              if (!targetId) throw new Error('还没有页面 ID，且当前宿主不支持读取活动页面')

              const plan = existingXml.trim() ? createSyncPlan(existingXml, targetNodes) : undefined
              const reused = plan
                ? Array.isArray(plan)
                  ? plan.length
                  : [...plan.bySource.values()].reduce((sum, ids) => sum + ids.length, 0)
                : 0
              const updated = buildPageXml(targetNodes, { pageId: targetId, name: pageName, lang: 'zh-CN', objectIds: plan })
              const written = host.writeActivePage
                ? await host.writeActivePage(updated)
                : await host.writePage(targetId, updated)
              rememberPage(written)
              setPageId(written.pageId || targetId)
              setXml(written.xml || updated)
              setSyncedSource(source)
              appendLog(`已原地更新页面「${written.name || pageName}」，复用 ${reused} 个 objectID`)
              setStatus(`已原地更新「${written.name || pageName}」，复用 ${reused} 个 ID`)
            })
          }
        >
          原地更新当前页面
        </button>
        <button
          disabled={busy || !(host.createTestPage || host.createPage)}
          onClick={() =>
            void run('新建测试页', async () => {
              const targetNodes = await buildNodes()
              setNodes(targetNodes)
              const created = host.createTestPage
                ? await host.createTestPage(PAGE_NAME)
                : await host.createPage!(PAGE_NAME)
              rememberPage(created)
              const pageXml = buildPageXml(targetNodes, { pageId: created.pageId, name: created.name || PAGE_NAME })
              const written = await host.writePage(created.pageId, pageXml)
              rememberPage(written)
              setPageId(written.pageId)
              setXml(written.xml || pageXml)
              setSyncedSource(source)
              const label = written.name || created.name || PAGE_NAME
              appendLog(`已新建并回写测试页「${label}」`)
              setStatus(`已新建并回写「${label}」`)
            })
          }
        >
          新建测试页并回写
        </button>
        <span className="shortcuts">Ctrl+Enter 渲染回写 · Ctrl+, 载入源码</span>
        <span className="page" title={activePageName || '尚未读取活动页'}>页面：{activePageName || '未读取'}</span>
        <span className={`sync ${syncState}`}>同步：{syncText}</span>
        {dirty && <span className="dirty" title="源码与 OneNote 不一致，按 Ctrl+Enter 回写">未回写变更</span>}
        <span className={`status${busy ? ' busy' : ''}`} role="status" aria-live="polite">{status}</span>
      </header>
      <main className="workspace">
        <section className="pane">
          <h2>Markdown 源码</h2>
          <CodeMirror value={source} onChange={setSource} extensions={[markdown()]} height="100%" />
        </section>
        <section className="pane">
          <nav className="tabs">
            <button className={tab === 'xml' ? 'active' : ''} onClick={() => setTab('xml')}>页面 XML</button>
            <button className={tab === 'preview' ? 'active' : ''} onClick={() => setTab('preview')}>预览</button>
            <button className={tab === 'restored' ? 'active' : ''} onClick={() => setTab('restored')}>还原的 Markdown</button>
          </nav>
          {tab === 'xml' && <textarea spellCheck={false} value={xml} onChange={(event) => setXml(event.target.value)} />}
          {tab === 'preview' && <div className="preview" dangerouslySetInnerHTML={{ __html: previewHtml }} />}
          {tab === 'restored' && <textarea spellCheck={false} readOnly value={restored} placeholder="点击“从 XML 还原 Markdown”查看结果" />}
        </section>
      </main>
      <pre className="log">{log.join('\n') || '日志'}</pre>
    </div>
  )
}
