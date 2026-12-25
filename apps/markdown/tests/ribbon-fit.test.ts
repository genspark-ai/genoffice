import { readFileSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'
import { FIT_ORDER, SPACING } from '../src/renderer/components/ribbon-fit'

/// The steps themselves are tested in packages/ui (ribbon-group-fit.test.ts);
/// this is what the Markdown ribbon brings to them.
describe('markdown ribbon fit', () => {
  const here = dirname(fileURLToPath(import.meta.url))
  const css = readFileSync(join(here, '../src/renderer/styles.css'), 'utf8')
  const ribbon = readFileSync(join(here, '../src/renderer/components/Ribbon.tsx'), 'utf8')

  it('orders only groups the ribbon has, the text format last', () => {
    for (const [id] of FIT_ORDER) expect(ribbon, id).toMatch(new RegExp(`id="${id}"`))
    expect(FIT_ORDER.at(-1)).toEqual(['font', 'fold'])
  })

  it('has a rule for each spacing step, and never takes a big caption', () => {
    for (const name of SPACING) expect(css).toContain(`.ribbon-body.${name}`)
    expect(css).not.toMatch(/captionless|small-bare/)
  })

  it('has no stretch between the groups: the band runs left to right, as on the other apps', () => {
    expect(css).not.toMatch(/\.rb-spacer/)
  })
})
