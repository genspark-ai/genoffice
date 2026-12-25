import { readdirSync, readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { FIT_ORDERS, SPACING } from '../src/renderer/ribbon-fit'

/// The steps themselves are tested in packages/ui (ribbon-group-fit.test.ts);
/// this is what the PDF ribbon brings to them.
describe('pdf ribbon fit', () => {
  const here = dirname(fileURLToPath(import.meta.url))
  const ribbon = join(here, '../src/renderer/ribbon')
  const css = readFileSync(join(here, '../src/renderer/styles.css'), 'utf8')
  const sources = readdirSync(ribbon)
    .filter((file) => file.endsWith('.tsx'))
    .map((file) => readFileSync(join(ribbon, file), 'utf8'))
    .join('\n')

  it('orders only groups the ribbon has', () => {
    const groups = new Set(Object.values(FIT_ORDERS).flatMap((order) => order.map(([id]) => id)))
    expect(groups.size).toBeGreaterThan(10)
    for (const id of groups) expect(sources, id).toContain(`<PdfGroup name="${id}"`)
  })

  it('shrinks signing first and the text markup last on Annotate', () => {
    const rows = FIT_ORDERS.annotate!.filter(([, step]) => step === 'rows').map(([id]) => id)
    expect(rows).toEqual(['protect', 'redact', 'line', 'draw', 'ai', 'markup'])
  })

  it('keeps Clear and Apply in the open while redactions wait', () => {
    expect(sources).toMatch(/<PdfGroup name="redact" keep=\{redactions\.length > 0\}>/)
  })

  it('takes room out of the full band only, and never a big caption', () => {
    for (const name of SPACING) {
      const selectors = css.match(new RegExp(`[^{}]*\\.${name}[^{}]*\\{`, 'g')) ?? []
      expect(selectors.length, name).toBeGreaterThan(0)
      for (const selector of selectors) expect(selector).toContain('.ribbon:not(.ribbon-compact)')
    }
    expect(css).not.toContain('captionless')
  })
})
