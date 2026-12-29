/**
 * Selector shapes that make Blink restyle the whole document on a change the
 * paginator makes many times per edit. Each one cost a third of a second per
 * occurrence in a 330-page document.
 */
import { describe, expect, it } from 'vitest'
import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'

const css = readFileSync(resolve(__dirname, '../src/renderer/styles.css'), 'utf8').replace(
  /\/\*[\s\S]*?\*\//g,
  '',
)
const selectors = Array.from(css.matchAll(/([^{}]+)\{/g), (m) => m[1])
  .filter((s) => !s.trim().startsWith('@'))
  .flatMap((s) => s.split(/,(?![^()]*\))/))
  .map((s) => s.replace(/\s+/g, ' ').trim())
  .filter(Boolean)

describe('styles.css keeps class changes on the editor root cheap', () => {
  it('never negates "under a measuring root": the class toggles twice per pagination pass', () => {
    expect(selectors.filter((s) => s.includes(':not(.measuring-natural '))).toEqual([])
  })

  it('does not restyle every table cell when entering and leaving measurement', () => {
    // Even behind a column-only ancestor, a bare td makes Blink revisit ordinary cells.
    expect(selectors.filter((s) => /\.measuring-(natural|columns)\b.* (td|th)$/.test(s))).toEqual(
      [],
    )
  })

  it('never opens a compound with a child-counting pseudo-class', () => {
    // tried on every element, it marks every parent as counting its children: a block
    // inserted anywhere then restyles all its siblings (two MathML rules did this)
    const bare = selectors.filter((s) =>
      /(^|[ >+~(,])\s*:(nth-(last-)?(child|of-type)|(first|last|only)-of-type|only-child)\b/.test(
        s,
      ),
    )
    expect(bare).toEqual([])
  })

  it('never counts the children of the page', () => {
    // on a top-level block the pseudo-class is tried however the rule ends, and from then on
    // every block inserted restyles all the blocks after it with everything they hold
    expect(selectors.filter((s) => /\.doc-page > [^ ]*:nth-(last-)?child\(/.test(s))).toEqual([])
  })

  it('has no bare tag after + or ~ behind a compound with no class, id or attribute', () => {
    // such a rule lands in the sibling invalidation set every element answers to:
    // each block inserted in the page restyled every element of that tag after it
    const universal = selectors.filter((s) => {
      const m = /(\S+) [+~] ([a-z][a-z0-9]*)(::?[a-z-]+)?$/.exec(s)
      return m !== null && !/[.#[]/.test(m[1])
    })
    expect(universal).toEqual([])
  })
})
