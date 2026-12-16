import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

const fromRoot = (relative: string) => fileURLToPath(new URL(relative, import.meta.url))

export default defineConfig({
  // 桌面宿主可以直接以 file:// 加载 dist/index.html / dist/converter.html，资源必须用相对路径
  base: './',
  plugins: [react()],
  build: {
    rollupOptions: {
      input: {
        index: fromRoot('index.html'),
        converter: fromRoot('converter.html'),
      },
    },
  },
})
