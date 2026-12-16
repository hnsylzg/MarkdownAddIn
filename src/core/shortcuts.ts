/**
 * 全局快捷键判定。
 *
 * 在 window 捕获阶段调用 handleAppShortcut：它先于 CodeMirror 的 keymap 执行，
 * 因此无论焦点在编辑器内还是页面其他位置，Ctrl+Enter / Ctrl+, 都不会被编辑器消费。
 */
export type AppShortcut = 'render-write' | 'load-source'

type ShortcutKeyEvent = Pick<
  KeyboardEvent,
  'key' | 'code' | 'ctrlKey' | 'metaKey' | 'altKey' | 'shiftKey' | 'repeat' | 'defaultPrevented'
>

type HandleableKeyEvent = ShortcutKeyEvent & {
  preventDefault(): void
  stopPropagation(): void
}

export interface ShortcutActions {
  busy: boolean
  onRenderWrite(): void
  onLoadSource(): void
}

export function getAppShortcut(event: ShortcutKeyEvent): AppShortcut | null {
  if (event.defaultPrevented || event.repeat || event.altKey || event.shiftKey) return null
  if (!event.ctrlKey && !event.metaKey) return null

  const key = event.key.toLowerCase()
  if (key === 'enter' || event.code === 'Enter' || event.code === 'NumpadEnter') return 'render-write'
  if (key === ',' || event.code === 'Comma') return 'load-source'
  return null
}

export function handleAppShortcut(event: HandleableKeyEvent, actions: ShortcutActions): void {
  const shortcut = getAppShortcut(event)
  if (!shortcut) return

  event.preventDefault()
  event.stopPropagation()
  if (actions.busy) return

  if (shortcut === 'render-write') actions.onRenderWrite()
  else actions.onLoadSource()
}
