/**
 * 无界面转换页：由 OneNote 加载项在隐藏 WebView2 中加载。
 * 不渲染任何可见 UI，只接收加载项发来的转换请求并回传更新后的页面 XML。
 */
import { runInPlaceConversion, type InPlaceAction } from './core/inPlace'

interface ConverterRequest {
  id: number
  action: InPlaceAction
  pageXml: string
  selectionXml?: string
  markdown?: string
  pageName?: string
  baseDir?: string
}

interface ConverterResponse {
  id: number
  ok: boolean
  xml?: string
  changed?: boolean
  message?: string
  markdown?: string
  error?: string
}

interface WebViewHost {
  addEventListener(type: 'message', handler: (event: { data: unknown }) => void): void
  postMessage(message: unknown): void
}

const webview = (window as unknown as { chrome?: { webview?: WebViewHost } }).chrome?.webview

if (webview) {
  webview.addEventListener('message', (event) => {
    const request = event.data as ConverterRequest | { type?: string } | null
    if (!request || typeof request !== 'object' || !('id' in request)) return
    const typed = request as ConverterRequest
    void (async () => {
      try {
        const result = await runInPlaceConversion({
          action: typed.action,
          pageXml: typed.pageXml,
          selectionXml: typed.selectionXml,
          markdown: typed.markdown,
          pageName: typed.pageName,
          baseDir: typed.baseDir,
        })
        const response: ConverterResponse = {
          id: typed.id,
          ok: true,
          xml: result.xml,
          changed: result.changed,
          message: result.message,
          markdown: result.markdown,
        }
        webview.postMessage(response)
      } catch (error) {
        const response: ConverterResponse = {
          id: typed.id,
          ok: false,
          error: error instanceof Error ? error.message : String(error),
        }
        webview.postMessage(response)
      }
    })()
  })
  webview.postMessage({ type: 'ready' })
}
