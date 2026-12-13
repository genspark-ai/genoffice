import react from '@vitejs/plugin-react'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'

export default defineConfig({
  main: {
    plugins: [
      externalizeDepsPlugin({
        exclude: [
          '@genoffice/electron-utils',
          '@genoffice/ai-provider',
          '@genoffice/ai-search',
          '@genoffice/i18n',
          '@genoffice/ui',
          '@genoffice/vsdx-reader',
          'zod',
        ],
      }),
    ],
  },
  preload: {},
  renderer: { plugins: [react()] },
})
