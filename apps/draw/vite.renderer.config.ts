import react from '@vitejs/plugin-react'
import { createRequire } from 'node:module'
import { defineConfig } from 'vite'

// Excalidraw's development bundle pulls CJS-only helpers and a second
// react-dom through Vite's dep optimizer. Serve its single-file production
// bundle instead so the canvas shares the app's React instance.
const excalidrawEntry = createRequire(import.meta.url).resolve('@excalidraw/excalidraw')

export default defineConfig({
  root: 'src/renderer',
  plugins: [react()],
  resolve: {
    // The hoisted Excalidraw copy would otherwise pair the workspace React
    // with the older react-dom hoisted at the repo root.
    dedupe: ['react', 'react-dom'],
    alias: [{ find: /^@excalidraw\/excalidraw$/, replacement: excalidrawEntry }],
  },
  server: { port: 5180, strictPort: true },
})
