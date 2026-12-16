/**
 * WebView2 桌面宿主契约测试（不进入打包产物）。
 *   npx tsx scripts/host-bridge-test.ts
 *
 * 用一个内存中的假 markdownAddInBridge 验证 src/host/onenoteHost.ts 的方法绑定与 JSON 解析。
 */
import assert from 'node:assert/strict'
import { WebView2Host } from '../src/host/onenoteHost'

const pageId = '{33333333-3333-4333-8333-333333333333}{1}{B0}'
const fullXml = `<?xml version="1.0"?><one:Page xmlns:one="http://schemas.microsoft.com/office/onenote/2013/onenote" ID="${pageId}" name="活动页"><one:Outline><one:OEChildren><one:OE><one:Meta name="omk-source" content="整页源码"/></one:OE></one:OEChildren></one:Outline></one:Page>`
const selectionXml = fullXml.replace('整页源码', '选区源码')

const calls: string[] = []
let storedXml = fullXml

const bridge = {
  ListPages: (limit: number) => {
    calls.push(`ListPages:${limit}`)
    return JSON.stringify({ pages: [{ pageId, name: '活动页', lastModifiedTime: null }] })
  },
  ReadPage: (id: string) => ({ pageId: id || pageId, name: '活动页', xml: storedXml, lastModifiedTime: null }),
  CreatePage: (name: string, sectionId?: string) => {
    calls.push(`CreatePage:${name}:${sectionId ?? '<undefined>'}`)
    return JSON.stringify({ pageId, name, xml: '', lastModifiedTime: null })
  },
  WritePage: (id: string, xml: string) => {
    calls.push(`WritePage:${id}`)
    storedXml = xml
    return { pageId: id, name: '活动页', xml: storedXml, lastModifiedTime: null }
  },
  GetActivePageXml: (selectionOnly: boolean) => {
    calls.push(`GetActivePageXml:${selectionOnly}`)
    return JSON.stringify({ pageId, name: '活动页', xml: selectionOnly ? selectionXml : fullXml, lastModifiedTime: null })
  },
  UpdateActivePage: (xml: string) => {
    calls.push('UpdateActivePage')
    storedXml = xml
    return JSON.stringify({ pageId, name: '活动页', xml: storedXml, lastModifiedTime: null })
  },
  CreateTestPage: (name: string) => {
    calls.push(`CreateTestPage:${name}`)
    return JSON.stringify({ pageId, name, xml: '', lastModifiedTime: null })
  },
}

const host = new WebView2Host(bridge)

const selection = await host.readActivePage(true)
assert.equal(selection.pageId, pageId)
assert.ok(selection.xml.includes('选区源码'), '选区读取没有返回选区内容')

const page = await host.readActivePage(false)
assert.ok(page.xml.includes('整页源码'), '整页读取没有返回完整内容')

const written = await host.writeActivePage(fullXml.replace('整页源码', '改写后'))
assert.equal(written.pageId, pageId)
assert.ok(storedXml.includes('改写后'), 'UpdateActivePage 没有把 XML 送到桥接层')

const created = await host.createPage('新测试页')
assert.equal(created.name, '新测试页')
assert.equal(created.xml, '')

const testPage = await host.createTestPage('桌面测试页')
assert.equal(testPage.name, '桌面测试页')
assert.equal(testPage.xml, '')

const listed = await host.listPages(5)
assert.equal(listed[0].pageId, pageId)

assert.deepEqual(calls, [
  'GetActivePageXml:true',
  'GetActivePageXml:false',
  'UpdateActivePage',
  'CreatePage:新测试页:',
  'CreateTestPage:桌面测试页',
  'ListPages:5',
])

const failing = new WebView2Host({
  ListPages: () => JSON.stringify({ error: '读取失败：OneNote 桌面版未打开' }),
  ReadPage: () => ({}),
  CreatePage: () => ({}),
  WritePage: () => ({}),
})
await assert.rejects(() => failing.listPages(), /读取失败：OneNote 桌面版未打开/)

console.log('WebView2 桌面宿主契约测试通过')
