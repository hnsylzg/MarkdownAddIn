/**
 * 与 OneNote 之间的宿主通信层。
 *
 * 浏览器里的 React 页面不能直接调用 OneNote COM，所有读写都经过 `OneNoteHost`。
 * 桌面端桥接（WebView2 宿主对象、本地进程或脚本）只需要实现同一组方法。
 *
 * 约定的方法与返回值（JSON）：
 *   ListPages(limit)                 -> { pages: OneNotePageSummary[] }
 *   ReadPage(pageId)                 -> OneNotePage            （xml 为 GetPageContent 的完整输出）
 *   CreatePage(name, sectionId?)     -> OneNotePage            （空白新页，xml 为空字符串）
 *   WritePage(pageId, xml)           -> OneNotePage            （用 UpdatePageContent 写入后重新读回）
 *
 * OneNote 加载项（desktop/MarkdownAddIn）额外提供：
 *   GetActivePageXml(selectionOnly)  -> OneNotePage            （当前活动页；为 true 时优先取选区）
 *   UpdateActivePage(xml)            -> OneNotePage            （原地更新当前活动页）
 *   CreateTestPage(name)             -> OneNotePage            （在活动页所在分节新建测试页）
 *
 * 任一方法失败时返回 `{ "error": "中文说明" }`，decode() 会把它转成前端可捕获的 Error。
 *
 * 写入规则（COM 实测，详见仓库根目录的历史规格说明第 8 节）：
 * - 新建页：传给 WritePage 的 XML 不带 objectID；由 OneNote 补全。自带 ID 会被拒绝（0x8004200E）。
 * - 已有页：必须先 ReadPage 读回，再用 createSyncPlan 按 omk-source 匹配复用 objectID；
 *   直接写入无 ID 的 XML 会追加新大纲，而不是替换原内容。
 */

export interface OneNotePageSummary {
  pageId: string
  name: string
  lastModifiedTime: string | null
  sectionId?: string
}

export interface OneNotePage {
  pageId: string
  name: string
  /** OneNote 2013 架构的页面 XML；新建尚未写入时为空字符串。 */
  xml: string
  lastModifiedTime: string | null
}

export interface OneNoteHost {
  readonly id: string
  readonly label: string
  listPages?(limit?: number): Promise<OneNotePageSummary[]>
  readPage(pageId: string): Promise<OneNotePage>
  /** 桌面宿主专属：读取当前活动页（selectionOnly 时优先取选区中的 omk-source）。 */
  readActivePage?(selectionOnly?: boolean): Promise<OneNotePage>
  /** 可选：宿主不支持新建页面时可以不实现。 */
  createPage?(name: string, sectionId?: string): Promise<OneNotePage>
  /** 桌面宿主专属：在活动页所在分节创建测试页。 */
  createTestPage?(name: string): Promise<OneNotePage>
  writePage(pageId: string, xml: string): Promise<OneNotePage>
  /** 桌面宿主专属：原地更新当前活动页。 */
  writeActivePage?(xml: string): Promise<OneNotePage>
}

interface Bridge {
  ListPages(limit?: number): Promise<unknown> | unknown
  ReadPage(pageId: string): Promise<unknown> | unknown
  CreatePage(name: string, sectionId?: string): Promise<unknown> | unknown
  WritePage(pageId: string, xml: string): Promise<unknown> | unknown
  GetActivePageXml?(selectionOnly?: boolean): Promise<unknown> | unknown
  UpdateActivePage?(xml: string): Promise<unknown> | unknown
  CreateTestPage?(name: string): Promise<unknown> | unknown
}

declare global {
  interface Window {
    chrome?: { webview?: { hostObjects?: { markdownAddInBridge?: Bridge } } }
    /** 可选的同步注入对象，供测试或自定义宿主使用。 */
    markdownAddInHostBridge?: Bridge
    /** 显式指定宿主模式；未设置时优先检测 WebView2 注入对象，否则使用本地样本。 */
    markdownAddInHostMode?: 'message' | 'local'
  }
}

function decode<T>(value: unknown): T {
  let parsed: unknown = value
  if (typeof value === 'string') {
    try {
      parsed = JSON.parse(value) as unknown
    } catch {
      throw new Error('宿主返回的内容不是合法 JSON，桌面桥接可能已断开')
    }
  }
  if (parsed && typeof parsed === 'object' && 'error' in parsed) {
    const error = (parsed as { error?: unknown }).error
    if (typeof error === 'string') throw new Error(error)
  }
  return parsed as T
}

/** WebView2 宿主对象：与 WebView2 `chrome.webview.hostObjects` 注入方式一致。 */
export class WebView2Host implements OneNoteHost {
  readonly id = 'webview2'
  readonly label = 'WebView2 桌面宿主（OneNote COM）'
  constructor(private readonly bridge: Bridge) {}

  async listPages(limit = 20): Promise<OneNotePageSummary[]> {
    return decode<{ pages: OneNotePageSummary[] }>(await this.bridge.ListPages(limit)).pages
  }
  async readPage(pageId: string): Promise<OneNotePage> {
    return decode<OneNotePage>(await this.bridge.ReadPage(pageId))
  }
  async createPage(name: string, sectionId?: string): Promise<OneNotePage> {
    // WebView2 宿主对象不接受 undefined，可选字符串参数必须显式传空串
    return decode<OneNotePage>(await this.bridge.CreatePage(name, sectionId ?? ''))
  }
  async createTestPage(name: string): Promise<OneNotePage> {
    if (!this.bridge.CreateTestPage) throw new Error('当前宿主没有实现 CreateTestPage')
    return decode<OneNotePage>(await this.bridge.CreateTestPage(name))
  }
  async writePage(pageId: string, xml: string): Promise<OneNotePage> {
    return decode<OneNotePage>(await this.bridge.WritePage(pageId, xml))
  }
  async readActivePage(selectionOnly = false): Promise<OneNotePage> {
    if (!this.bridge.GetActivePageXml) throw new Error('当前宿主没有实现 GetActivePageXml')
    return decode<OneNotePage>(await this.bridge.GetActivePageXml(selectionOnly))
  }
  async writeActivePage(xml: string): Promise<OneNotePage> {
    if (!this.bridge.UpdateActivePage) throw new Error('当前宿主没有实现 UpdateActivePage')
    return decode<OneNotePage>(await this.bridge.UpdateActivePage(xml))
  }
}

interface HostRequest {
  type: 'markdownaddin:host-request'
  id: string
  method: keyof Bridge
  params: unknown[]
}

interface HostResponse {
  type: 'markdownaddin:host-response'
  id: string
  ok: boolean
  result?: unknown
  error?: string
}

type HostEventListener = (event: MessageEvent<HostResponse>) => void

/**
 * 消息桥接：页面通过 `window.postMessage` 发出请求，桌面壳在同一个窗口里监听并回发结果。
 * 请求：{ type: 'markdownaddin:host-request', id, method, params }
 * 响应：{ type: 'markdownaddin:host-response', id, ok, result | error }
 */
export class MessageBridgeHost implements OneNoteHost {
  readonly id = 'message'
  readonly label = 'postMessage 本地桥接'
  private pending = new Map<string, { resolve: (value: unknown) => void; reject: (error: Error) => void; listener: HostEventListener }>()

  constructor(
    private readonly target: Window = window,
    private readonly timeoutMs = 30_000,
  ) {}

  private call<T>(method: keyof Bridge, params: unknown[]): Promise<T> {
    return new Promise<T>((resolve, reject) => {
      const id = crypto.randomUUID()
      const listener: HostEventListener = (event) => {
        if (event.source !== this.target || event.data?.type !== 'markdownaddin:host-response' || event.data.id !== id) return
        this.target.removeEventListener('message', listener)
        this.pending.delete(id)
        if (event.data.ok) {
          try {
            resolve(decode<T>(event.data.result))
          } catch (error) {
            reject(error as Error)
          }
        } else {
          reject(new Error(event.data.error ?? '宿主返回失败'))
        }
      }
      this.pending.set(id, { resolve: resolve as (value: unknown) => void, reject, listener })
      this.target.addEventListener('message', listener)
      this.target.setTimeout(() => {
        if (!this.pending.delete(id)) return
        this.target.removeEventListener('message', listener)
        reject(new Error(`宿主在 ${this.timeoutMs}ms 内没有响应 ${method}，请确认桌面宿主正在运行`))
      }, this.timeoutMs)
      const request: HostRequest = { type: 'markdownaddin:host-request', id, method, params }
      // 同一个窗口内通信；用 '*' 可兼容 file:// 的 opaque origin
      this.target.postMessage(request, '*')
    })
  }

  async listPages(limit = 20): Promise<OneNotePageSummary[]> {
    return decode<{ pages: OneNotePageSummary[] }>(await this.call('ListPages', [limit])).pages
  }
  async readPage(pageId: string): Promise<OneNotePage> {
    return this.call<OneNotePage>('ReadPage', [pageId])
  }
  async createPage(name: string, sectionId?: string): Promise<OneNotePage> {
    return this.call<OneNotePage>('CreatePage', [name, sectionId ?? ''])
  }
  async createTestPage(name: string): Promise<OneNotePage> {
    return this.call<OneNotePage>('CreateTestPage', [name])
  }
  async writePage(pageId: string, xml: string): Promise<OneNotePage> {
    return this.call<OneNotePage>('WritePage', [pageId, xml])
  }
  async readActivePage(selectionOnly = false): Promise<OneNotePage> {
    return this.call<OneNotePage>('GetActivePageXml', [selectionOnly])
  }
  async writeActivePage(xml: string): Promise<OneNotePage> {
    return this.call<OneNotePage>('UpdateActivePage', [xml])
  }
}

/** 本地演示宿主：不连接 OneNote，用仓库里的 sample-page.xml 作为读取结果，回写只保存在浏览器里。 */
export class LocalFixtureHost implements OneNoteHost {
  readonly id = 'local'
  readonly label = '本地样本（不连接 OneNote）'
  constructor(private readonly sampleXml: string) {}

  async listPages(): Promise<OneNotePageSummary[]> {
    const pageId = /<one:Page\b[^>]*\bID="([^"]*)"/.exec(this.sampleXml)?.[1] ?? ''
    return [{ pageId, name: 'Markdown', lastModifiedTime: null }]
  }
  async readPage(pageId: string): Promise<OneNotePage> {
    // 回写过的本地测试页优先读回
    const stored = localStorage.getItem(`markdownaddin.page.${pageId}`)
    if (stored) return { pageId, name: /<one:Page\b[^>]*\bname="([^"]*)"/.exec(stored)?.[1] ?? '', xml: stored, lastModifiedTime: null }
    if (pageId !== (await this.listPages())[0].pageId) throw new Error(`本地样本里没有页面 ${pageId}`)
    return { pageId, name: 'Markdown', xml: this.sampleXml, lastModifiedTime: null }
  }
  async createPage(name: string): Promise<OneNotePage> {
    return { pageId: `{${crypto.randomUUID().toUpperCase()}}{1}{B0}`, name, xml: '', lastModifiedTime: null }
  }
  createTestPage(name: string): Promise<OneNotePage> {
    return this.createPage(name)
  }
  async writePage(pageId: string, xml: string): Promise<OneNotePage> {
    localStorage.setItem(`markdownaddin.page.${pageId}`, xml)
    return { pageId, name: /<one:Page\b[^>]*\bname="([^"]*)"/.exec(xml)?.[1] ?? '', xml, lastModifiedTime: new Date().toISOString() }
  }
  async readActivePage(): Promise<OneNotePage> {
    const [page] = await this.listPages()
    return this.readPage(page.pageId)
  }
  writeActivePage(xml: string): Promise<OneNotePage> {
    return this.writePage(this.samplePageId(), xml)
  }
  private samplePageId(): string {
    return /<one:Page\b[^>]*\bID="([^"]*)"/.exec(this.sampleXml)?.[1] ?? ''
  }
}

/**
 * 按可用性选择宿主：WebView2 宿主对象/注入对象 → 显式指定的 postMessage 桥接 → 本地样本。
 * 设置 `window.markdownAddInHostMode = 'message'` 可启用本地桥接服务；'local' 强制走样本模式。
 */
export function createDefaultHost(sampleXml: string): OneNoteHost {
  if (window.markdownAddInHostMode === 'local') return new LocalFixtureHost(sampleXml)

  const injected = window.markdownAddInHostBridge ?? window.chrome?.webview?.hostObjects?.markdownAddInBridge
  if (injected) return new WebView2Host(injected)

  if (window.markdownAddInHostMode === 'message') return new MessageBridgeHost(window)
  return new LocalFixtureHost(sampleXml)
}
