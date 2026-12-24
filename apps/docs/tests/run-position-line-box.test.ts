import { describe, expect, it } from 'vitest'
import type { Run } from '@genoffice/docx-engine'
import { layoutParaOfRuns, paraPositionBasePt } from '../src/renderer/editor/para-layout-spec'
import { positionDecl } from '../src/renderer/editor/text-effects'
import { textParaLineBox } from '../src/renderer/text-layout/para-line-box'

const run = (text: string, positionHalfPoints?: number): Run =>
  ({ text, ...(positionHalfPoints ? { positionHalfPoints } : {}) }) as Run
const para = (...runs: Run[]) => layoutParaOfRuns(runs, runs.map((r) => r.text).join(''), null)
const base = (...runs: Run[]) =>
  textParaLineBox(para(...runs)).styles.find((s) => s.startsWith('--doc-pos-base'))

describe('w:position runs size their line (genoffice#3319)', () => {
  it('moves the run box from the shift the paragraph shares', () => {
    expect(positionDecl(6)).toBe('--doc-pos:3pt;vertical-align:calc(3pt - var(--doc-pos-base,0pt))')
    expect(positionDecl(-1)).toContain('vertical-align:calc(-0.5pt - ')
    // a superscript keeps its vertical-align: its shift moves the glyphs alone
    expect(positionDecl(6, true)).toBe(
      '--doc-pos:3pt;position:relative;top:calc(var(--doc-pos-base,0pt) - 3pt)',
    )
  })

  it('has no shared shift without shifted text', () => {
    expect(paraPositionBasePt(para(run('plain text')))).toBeNull()
    expect(base(run('plain text'))).toBeUndefined()
  })

  it('takes the shift most of the ink carries when every inked run is shifted', () => {
    expect(paraPositionBasePt(para(run('raised words', 2), run('x', 6)))).toBe(1)
    expect(paraPositionBasePt(para(run('lowered words', -6), run('x', -2)))).toBe(-3)
  })

  it('stays on the plain baseline beside unshifted ink', () => {
    expect(paraPositionBasePt(para(run('plain'), run('a longer raised stretch', 6)))).toBe(0)
  })

  it('does not count whitespace runs', () => {
    expect(paraPositionBasePt(para(run('up', 6), run('          '), run('up', 6)))).toBe(3)
  })

  it('caps a shared raise at the strut descent and leaves a lowering whole', () => {
    expect(base(run('raised', 20))).toBe('--doc-pos-base:min(10pt, 0.27em)')
    expect(base(run('lowered', -20))).toBe('--doc-pos-base:-10pt')
    expect(base(run('plain'), run('up', 6))).toBe('--doc-pos-base:0pt')
  })
})
