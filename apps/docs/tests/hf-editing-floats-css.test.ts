/**
 * While a header or footer is edited its floating pictures show, the ones of
 * the first header and the last footer too: the strip being edited has no fill
 * of its own over them, and they do not step back with the body.
 */
import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

const css = readFileSync(
  join(dirname(fileURLToPath(import.meta.url)), '../src/renderer/styles.css'),
  'utf8',
)
const rule = (selector: RegExp) => {
  const m = new RegExp(`(?:^|\\n)(${selector.source})\\s*\\{([^}]*)\\}`).exec(css)
  return m ? { selector: m[1], body: m[2] } : null
}

describe('styles.css header and footer editing', () => {
  it('the strip being edited has no fill of its own', () => {
    const editing = rule(/\.page-hf-editing/)
    expect(editing).not.toBeNull()
    expect(editing!.body).not.toMatch(/background/)
  })

  it('the body steps back, the hosts of floating pictures and the picture lines do not', () => {
    const dimmed = rule(/\.page-wrap\.hf-editing\s+\.ProseMirror\s+> :not\([^)]*\)/)
    expect(dimmed?.body).toMatch(/opacity:\s*0\.55/)
    expect(dimmed?.selector).toContain('.page-gap')
    expect(dimmed?.selector).toContain('.page-float-host')
    // a picture line the strip's editor draws shows as it did above the editor
    expect(dimmed?.selector).toContain('.page-hf-picture-line')
  })

  it('a picture on a line of its own is framed without handles', () => {
    expect(rule(/\.hf-float-frame-fixed \.img-resize-handle/)?.body).toMatch(/display:\s*none/)
  })
})
