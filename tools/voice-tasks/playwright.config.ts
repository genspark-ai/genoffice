import { defineConfig } from '@playwright/test'

export default defineConfig({
  testDir: '.',
  workers: 1,
  retries: 0,
  timeout: 240_000,
  outputDir: '../../e2e/test-results/voice-tasks',
  reporter: 'list',
})
