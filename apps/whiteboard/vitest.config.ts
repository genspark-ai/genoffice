import { defineConfig } from 'vitest/config'

export default defineConfig({
  test: { name: 'whiteboard', include: ['tests/**/*.test.ts'] },
})
