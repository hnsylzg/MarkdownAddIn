/**
 * 隐藏转换页消息契约测试：
 *   npx tsx scripts/converter-test.ts
 */
import assert from 'node:assert/strict'
import { JSDOM } from 'jsdom'

const dom = new JSDOM('')
const globals = globalThis as unknown as {
  DOMParser: typeof dom.window.DOMParser
  XMLSerializer: typeof dom.window.XMLSerializer
  window: {
    chrome: {
      webview: {
        addEventListener: (type: string, handler: (event: { data: unknown }) => void) => void
        postMessage: (message: unknown) => void
      }
    }
  }
}
globals.DOMParser = dom.window.DOMParser
globals.XMLSerializer = dom.window.XMLSerializer

let messageHandler: ((event: { data: unknown }) => void) | null = null
let resolveResponse: ((message: any) => void) | null = null
const responsePromise = new Promise<any>((resolve) => {
  resolveResponse = resolve
})

globals.window = {
  chrome: {
    webview: {
      addEventListener: (type, handler) => {
        if (type === 'message') messageHandler = handler
      },
      postMessage: (message) => {
        const typed = message as { id?: number }
        if (typed.id === 7) resolveResponse?.(message)
      },
    },
  },
}

await import('../src/converter.ts')
assert.ok(messageHandler, '转换页没有注册消息处理器')

const oldPageId = '{11111111-1111-4111-8111-111111111111}{1}{B0}'
const oldPageXml =
  '<?xml version="1.0"?><one:Page xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote" ' +
  `ID="${oldPageId}" name="旧页面"><one:Title><one:OE><one:T><![CDATA[旧页面]]></one:T></one:OE></one:Title>` +
  '<one:Outline><one:OEChildren/></one:Outline></one:Page>'

messageHandler!({
  data: {
    id: 7,
    action: 'importMarkdown',
    pageXml: oldPageXml,
    markdown: '# 导入内容\n\n正文',
    pageName: '文件名标题',
  },
})

const response = await responsePromise
assert.equal(response.ok, true)
assert.ok(response.xml.includes('name="文件名标题"'), '转换页没有把文件名标题传给核心转换')
assert.ok(response.xml.includes('[CDATA[文件名标题]]'), '转换页没有生成文件名页面标题')
assert.ok(!response.xml.includes(oldPageId), '转换页仍然复用了旧页面 ID')

console.log('隐藏转换页导入消息契约测试通过')
