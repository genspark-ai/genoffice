import fs from 'node:fs'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

const APP_ROOT = path.join(path.dirname(fileURLToPath(import.meta.url)), '..')
const read = (relative: string) => fs.readFileSync(path.join(APP_ROOT, relative), 'utf8')

describe('draw.io source build', () => {
  it('pins the official tag, commit and source checksum', () => {
    const manifest = JSON.parse(read('drawio-source.json'))
    expect(manifest.tag).toBe('v32.8.2')
    expect(manifest.version).toBe(manifest.tag)
    expect(manifest.commit).toMatch(/^[0-9a-f]{40}$/)
    expect(manifest.sourceUrl).toContain('codeload.github.com/jgraph/drawio')
    expect(manifest.sourceUrl).toContain(manifest.tag)
    expect(manifest.sourceSha256).toMatch(/^[0-9a-f]{64}$/)
    expect(manifest.ant.version).toMatch(/^\d+\.\d+\.\d+$/)
    expect(manifest.ant.sha512).toMatch(/^[0-9a-f]{128}$/)
  })

  it('uses the upstream static-asset target without WAR or mirror fallbacks', () => {
    const script = read('scripts/fetch-drawio.mjs')
    expect(script).toContain('etc/build/build.xml')
    expect(script).toContain("'app'")
    expect(script).toContain('readTarEntries')
    expect(script).not.toMatch(/draw\.war/i)
    expect(script).not.toMatch(/registry\.npmjs\.org/)
    expect(script).not.toMatch(/embed\.diagrams\.net/)
    expect(script).not.toMatch(/DRAWIO_WAR/)
    expect(script).not.toMatch(/fromNpmMirror/)
    expect(script).toContain('DRAWIO_SOURCE_TARBALL')
    expect(script).toContain('DRAWIO_CACHE_DIR')
  })

  it('links the versioned GenOffice stylesheet into the upstream web source', () => {
    const script = read('scripts/fetch-drawio.mjs')
    expect(script).toContain('genoffice-tokens.css')
    expect(script).toContain('genoffice-drawio.css')
    expect(script).toContain('packages/ui/src/tokens.css')
  })

  it('does not gate the source build behind a dist-only switch', () => {
    const root = JSON.parse(read('../../package.json'))
    for (const name of ['dist:mac', 'dist:win', 'dist:linux']) {
      expect(root.scripts[name]).not.toContain('REQUIRE_DRAWIO')
    }
  })
})

describe('GenOffice draw.io theme', () => {
  const css = read('drawio/theme/genoffice-drawio.css')

  it('styles the toolbar, both sidebars and the page bar', () => {
    for (const selector of [
      '.geToolbarContainer.geSimpleMainMenu',
      '.geSidebarContainer',
      '.geFormatContainer',
      '.geTabContainer',
      '.geSidebarFooter',
      '.geFormatTitle',
      '.geStyleButton',
    ]) {
      expect(css).toContain(selector)
    }
  })

  it('provides hover, selected, keyboard focus and dark variants', () => {
    expect(css).toMatch(/:hover/)
    expect(css).toMatch(/geActiveItem/)
    expect(css).toMatch(/:focus-visible/)
    expect(css).toMatch(/body\.geDarkMode/)
    expect(css).toMatch(/--accent:/)
    expect(css).toMatch(/--accent-soft:/)
  })

  it('paints toolbar states without resetting the icon box', () => {
    // The background shorthand would reset draw.io's background-size and
    // blow the 48px SVG glyph up inside the 28px button.
    expect(css).not.toMatch(/\.geSimpleMainMenu a\.geButton[^{]*\{[^}]*\bbackground:/s)
    expect(css).toMatch(/\.geSimpleMainMenu a\.geButton\.geActiveItem\s*\{[^}]*background-color:/s)
  })
})

describe('draw.io iframe integration', () => {
  it('loads only the local source build and lets draw.io own the theme', () => {
    const frame = read('src/renderer/editors/DrawioFrame.tsx')
    expect(frame).toContain("LOCAL_BASE = './drawio/'")
    expect(frame).toContain("dark: '1'")
    expect(frame).toContain('disableLinks: true')
    expect(frame).toContain("defaultFonts: ['Helvetica']")
    expect(frame).not.toContain('configureCss')
    expect(frame).not.toContain('css:')
    expect(frame).not.toContain('embed.diagrams.net')
    expect(frame).not.toContain('VITE_DRAWIO_BASE_URL')

    const html = read('src/renderer/index.html')
    expect(html).not.toContain('embed.diagrams.net')
    expect(html).toContain("frame-src 'self'")
  })
})
