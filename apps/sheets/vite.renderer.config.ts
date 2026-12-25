import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'
import { univerMacroTaskPlugin } from './src/build/univer-macro-task'

// renderer-only dev server (embedded by the shell via SHEETS_RENDERER_URL for HMR; no standalone Electron)
export default defineConfig({
  root: 'src/renderer',
  plugins: [react(), univerMacroTaskPlugin()],
  server: {
    port: Number(process.env.SHEETS_DEV_PORT) || 5174,
    strictPort: true,
  },
})
