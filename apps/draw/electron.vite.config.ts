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
          '@genoffice/ui',
          'zod',
        ],
      }),
    ],
  },
  preload: {},
  renderer: {
    plugins: [react()],
    resolve: { dedupe: ['react', 'react-dom'] },
  },
})
