/**
 * 全局快捷键契约测试：验证 window 捕获处理在 CodeMirror 焦点内外都生效。
 *   npx tsx scripts/shortcut-test.ts
 */
import assert from 'node:assert/strict'
import { JSDOM } from 'jsdom'
import { getAppShortcut, handleAppShortcut, type ShortcutActions } from '../src/core/shortcuts'

const dom = new JSDOM('<!doctype html><html><body><textarea id="editor"></textarea></body></html>')
const { window } = dom
const editor = window.document.getElementById('editor') as HTMLTextAreaElement

const calls: string[] = []
let busy = false
const actions: ShortcutActions = {
  get busy() {
    return busy
  },
  onRenderWrite() {
    calls.push('render-write')
  },
  onLoadSource() {
    calls.push('load-source')
  },
}

// 模拟 App.tsx 的 window 捕获阶段监听；CodeMirror 的 keydown 监听在 target 冒泡阶段。
window.addEventListener('keydown', (event) => handleAppShortcut(event as unknown as KeyboardEvent, actions), true)
let editorKeydowns = 0
editor.addEventListener('keydown', () => {
  editorKeydowns += 1
})

function press(
  target: Window | HTMLTextAreaElement,
  init: Partial<KeyboardEventInit>,
): KeyboardEvent {
  const event = new window.KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init })
  target.dispatchEvent(event)
  return event as unknown as KeyboardEvent
}

function reset(): void {
  calls.length = 0
  editorKeydowns = 0
  busy = false
}

// 编辑器内：捕获阶段拦截，CodeMirror 的 keydown 不会收到。
reset()
let event = press(editor, { key: 'Enter', code: 'Enter', ctrlKey: true })
assert.deepEqual(calls, ['render-write'])
assert.equal(editorKeydowns, 0, 'Ctrl+Enter 继续冒泡到了编辑器')
assert.equal(event.defaultPrevented, true, 'Ctrl+Enter 没有被 preventDefault')

reset()
event = press(editor, { key: ',', code: 'Comma', metaKey: true })
assert.deepEqual(calls, ['load-source'])
assert.equal(editorKeydowns, 0, 'Cmd/Ctrl+, 继续冒泡到了编辑器')
assert.equal(event.defaultPrevented, true, 'Ctrl+, 没有被 preventDefault')

// 编辑器外：同样注册在 window 捕获阶段，目标为 window 也能触发。
reset()
event = press(window, { key: 'Enter', code: 'NumpadEnter', ctrlKey: true })
assert.deepEqual(calls, ['render-write'])
assert.equal(event.defaultPrevented, true)

reset()
event = press(window, { key: ',', code: 'Comma', ctrlKey: true })
assert.deepEqual(calls, ['load-source'])
assert.equal(event.defaultPrevented, true)

// 与编辑器原生组合冲突的按键不应拦截。
for (const init of [
  { key: 'Enter', code: 'Enter', ctrlKey: true, shiftKey: true },
  { key: 'Enter', code: 'Enter', ctrlKey: true, altKey: true },
  { key: 'Enter', code: 'Enter', ctrlKey: true, repeat: true },
  { key: 'Enter', code: 'Enter' },
  { key: 'm', code: 'KeyM', ctrlKey: true },
  { key: '.', code: 'Period', ctrlKey: true },
]) {
  reset()
  event = press(editor, init)
  assert.deepEqual(calls, [], `误拦截了按键：${JSON.stringify(init)}`)
  assert.equal(event.defaultPrevented, false, `不应 preventDefault：${JSON.stringify(init)}`)
  assert.equal(editorKeydowns, 1, '普通按键应继续交给编辑器')
}

// 已经被别的监听器处理的事件不再响应。
reset()
const handled = new window.KeyboardEvent('keydown', {
  bubbles: true,
  cancelable: true,
  key: 'Enter',
  code: 'Enter',
  ctrlKey: true,
})
handled.preventDefault()
editor.dispatchEvent(handled)
assert.deepEqual(calls, [], '不应处理已 defaultPrevented 的事件')

// 忙碌时仍拦截编辑器默认行为，但不重复触发动作。
reset()
busy = true
event = press(editor, { key: 'Enter', code: 'Enter', ctrlKey: true })
assert.deepEqual(calls, [])
assert.equal(event.defaultPrevented, true)
assert.equal(editorKeydowns, 0)

assert.equal(getAppShortcut({ key: 'Enter', code: 'Enter', ctrlKey: true, metaKey: false, altKey: false, shiftKey: false, repeat: false, defaultPrevented: false }), 'render-write')

console.log('全局快捷键契约测试通过（编辑器内外均已覆盖）')
