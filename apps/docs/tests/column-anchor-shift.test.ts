import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { syncFloatShifts } from '../src/renderer/editor/pagination-gaps'

const rect = (top: number, height: number): DOMRect =>
  ({ top, height, bottom: top + height, left: 0, right: 100, width: 100 }) as DOMRect

describe('anchor paragraphs in column sections (genoffice#3319)', () => {
  it('leaves a floating box with the column block that carries it', () => {
    const pm = document.createElement('div')
    const block = document.createElement('div')
    block.className = 'doc-col-block doc-protected-floating'
    block.style.setProperty('--col-dy', '-40px')
    const box = document.createElement('div')
    box.className = 'doc-textbox'
    block.append(box)
    pm.append(block)
    document.body.append(pm)
    // single-flow top 100, painted 40 px higher with its column block
    box.getBoundingClientRect = () => rect(60, 20)
    syncFloatShifts(pm, [{ el: box, top: 100 }], 0, 1)
    expect(parseFloat(box.dataset.pageFloatDy ?? '0')).toBe(0)
    pm.remove()
  })

  it('hides a leading column break that follows the editor separator', () => {
    const css = readFileSync(join(__dirname, '../src/renderer/styles.css'), 'utf8')
    expect(css).toContain(
      '.doc-page .doc-lead-col-br > .ProseMirror-separator:first-child + br.doc-col-br',
    )
  })
})
