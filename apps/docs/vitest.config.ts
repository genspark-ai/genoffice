import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitest/config'

// resolve sibling source packages by path (not via node_modules), so a git
// worktree whose node_modules is linked to another checkout still tests
// against this checkout's edits (same convention as packages/pdf2docx)
const local = (rel: string) => fileURLToPath(new URL(rel, import.meta.url))

export default defineConfig({
  resolve: {
    alias: {
      '@genoffice/docx-engine/lazy-media': local('../../packages/docx-engine/src/lazy-media.ts'),
      '@genoffice/docx-engine/zip-splice': local('../../packages/docx-engine/src/zip-splice.ts'),
      '@genoffice/docx-engine/picture-fx': local(
        '../../packages/docx-engine/src/picture-fx/index.ts',
      ),
      '@genoffice/docx-engine': local('../../packages/docx-engine/src/index.ts'),
      '@genoffice/font-metrics/resolve': local('../../packages/font-metrics/src/resolve.ts'),
      '@genoffice/font-metrics/word-faces.json': local(
        '../../packages/font-metrics/word-faces.json',
      ),
      '@genoffice/font-metrics': local('../../packages/font-metrics/src/index.ts'),
      // subpath before the bare name: string aliases are prefix replacements
      '@genoffice/electron-utils/headless-export': local(
        '../../packages/electron-utils/src/headless-export.ts',
      ),
      '@genoffice/electron-utils/atomic-write': local(
        '../../packages/electron-utils/src/atomic-write.ts',
      ),
      '@genoffice/electron-utils/safe-external-url': local(
        '../../packages/electron-utils/src/safe-external-url.ts',
      ),
      '@genoffice/electron-utils/program-files': local(
        '../../packages/electron-utils/src/program-files.ts',
      ),
      '@genoffice/electron-utils/print-cups': local(
        '../../packages/electron-utils/src/print-cups.ts',
      ),
      '@genoffice/electron-utils/print-job': local(
        '../../packages/electron-utils/src/print-job.ts',
      ),
      '@genoffice/electron-utils/generated-images': local(
        '../../packages/electron-utils/src/generated-images.ts',
      ),
      '@genoffice/electron-utils/remote-image': local(
        '../../packages/electron-utils/src/remote-image.ts',
      ),
      '@genoffice/electron-utils/safe-remote-url': local(
        '../../packages/electron-utils/src/safe-remote-url.ts',
      ),
      '@genoffice/electron-utils': local('../../packages/electron-utils/src/index.ts'),
      '@genoffice/ai-provider/codex-app-server': local(
        '../../packages/ai-provider/src/codex-app-server.ts',
      ),
      '@genoffice/ai-provider/trace': local('../../packages/ai-provider/src/trace.ts'),
      '@genoffice/ai-provider/custom-models': local(
        '../../packages/ai-provider/src/custom-models.ts',
      ),
      '@genoffice/ai-provider/browser': local('../../packages/ai-provider/src/browser.ts'),
      '@genoffice/ai-provider': local('../../packages/ai-provider/src/index.ts'),
      '@genoffice/i18n': local('../../packages/i18n/src/index.ts'),
      '@genoffice/ui/measurement': local('../../packages/ui/src/measurement.ts'),
      '@genoffice/ui/view-control': local('../../packages/ui/src/view-control.ts'),
      '@genoffice/ui/dark-page-color': local('../../packages/ui/src/dark-page-color.ts'),
      '@genoffice/ui/fluent-icon': local('../../packages/ui/src/fluent-icon.tsx'),
      '@genoffice/ui/word-glyph.css': local('../../packages/ui/src/word-glyph.css'),
      '@genoffice/ui/ink-pens.css': local('../../packages/ui/src/ink-pens.css'),
      '@genoffice/ui/word-glyph': local('../../packages/ui/src/word-glyph.tsx'),
      '@genoffice/ui/office-glyphs': local('../../packages/ui/src/office-glyphs/index.tsx'),
      '@genoffice/ui/ribbon-metrics': local('../../packages/ui/src/ribbon-metrics.ts'),
      '@genoffice/ui/ribbon-group-labels': local('../../packages/ui/src/strings-ribbon-groups.ts'),
      '@genoffice/ui/ribbon-group-fit': local('../../packages/ui/src/ribbon-group-fit.ts'),
      '@genoffice/ui/ribbon-group': local('../../packages/ui/src/ribbon-group.tsx'),
      '@genoffice/ui': local('../../packages/ui/src/index.ts'),
    },
  },
  test: {
    include: ['tests/**/*.test.ts'],
    // the engine's display-only `effective` keys stay out of saved-model toEqual
    setupFiles: [
      local('../../packages/docx-engine/tests/setup-equality.ts'),
      // every package a test saves must read back as strict XML
      local('../../packages/docx-engine/tests/setup-strict-xml.ts'),
      local('./tests/setup-dom.ts'),
    ],
    environment: 'jsdom',
    testTimeout: 20000,
  },
})
