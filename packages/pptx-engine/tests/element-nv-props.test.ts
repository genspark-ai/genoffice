import { describe, it, expect } from 'vitest'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { dirname, join } from 'node:path'
import {
  elementAltText,
  elementNvProps,
  groupElements,
  openPptx,
  savePptx,
  setElementNvProps,
} from '../src/index'

const here = dirname(fileURLToPath(import.meta.url))
const fx = (name: string) => readFileSync(join(here, 'fixtures', name))

async function firstShown() {
  const opened = await openPptx(fx('01_standard_business.pptx'))
  const at = opened.deck.slides[0]!.elements.findIndex((el) => el.type !== 'passthrough')
  return { opened, at, el: opened.deck.slides[0]!.elements[at]! }
}

describe('object name and visibility (<p:cNvPr name hidden>)', () => {
  it('hides an object in place, keeps it in the file, and shows it again', async () => {
    const { opened, at, el } = await firstShown()
    const { name } = elementNvProps(el)
    const count = opened.deck.slides[0]!.elements.length

    const hidden = setElementNvProps(opened, 0, el.id, { hidden: true })!
    expect(hidden.slide.elements).toHaveLength(count)
    expect(hidden.slide.elements[at]!.type).toBe('passthrough')
    expect(elementNvProps(hidden.slide.elements[at]!)).toEqual({
      name,
      hidden: true,
      locked: false,
    })

    const reopened = await openPptx(await savePptx(opened))
    const saved = reopened.deck.slides[0]!.elements[at]!
    expect(elementNvProps(saved)).toEqual({ name, hidden: true, locked: false })
    expect(saved.anchor.originalXml.match(/hidden="1"/g)).toHaveLength(1)

    const shown = setElementNvProps(reopened, 0, saved.id, { hidden: false })!
    expect(shown.slide.elements[at]!.type).toBe(el.type)
    expect(shown.slide.elements[at]!.anchor.originalXml).not.toContain('hidden=')
    const again = await openPptx(await savePptx(reopened))
    expect(elementNvProps(again.deck.slides[0]!.elements[at]!)).toEqual({
      name,
      hidden: false,
      locked: false,
    })
  })

  it('renames an object, escaping the name, and the name survives a save', async () => {
    const { opened, at, el } = await firstShown()
    const renamed = setElementNvProps(opened, 0, el.id, { name: 'Logo & "mark" <1>' })!
    expect(renamed.elementId).toBe(renamed.slide.elements[at]!.id)
    const reopened = await openPptx(await savePptx(opened))
    expect(elementNvProps(reopened.deck.slides[0]!.elements[at]!).name).toBe('Logo & "mark" <1>')
  })

  it('reports no change when the object is already in that state', async () => {
    const { opened, el } = await firstShown()
    expect(setElementNvProps(opened, 0, el.id, { hidden: false })).toBeNull()
    expect(setElementNvProps(opened, 0, el.id, { name: elementNvProps(el).name })).toBeNull()
  })

  it('touches the group, not its children', async () => {
    const opened = await openPptx(fx('01_standard_business.pptx'))
    const members = opened.deck.slides[0]!.elements.filter(
      (e) => e.type === 'text' || e.type === 'shape',
    )
      .slice(0, 2)
      .map((e) => e.id)
    const grouped = groupElements(opened, 0, members)!
    const at = grouped.slide.elements.findIndex((e) => e.id === grouped.groupId)

    const r = setElementNvProps(opened, 0, grouped.groupId, { hidden: true, name: 'Pair' })!
    const xml = r.slide.elements[at]!.anchor.originalXml
    expect(xml.match(/hidden="1"/g)).toHaveLength(1)
    expect(xml.match(/name="Pair"/g)).toHaveLength(1)
    expect(elementNvProps(r.slide.elements[at]!)).toEqual({
      name: 'Pair',
      hidden: true,
      locked: false,
    })
  })

  it('writes alternative text on a shape and on a group, and an empty text removes it', async () => {
    const { opened, at, el } = await firstShown()
    const set = setElementNvProps(opened, 0, el.id, { descr: 'A "quoted" <shape>' })!
    expect(set.slide.elements[at]!.anchor.originalXml).toContain(
      'descr="A &quot;quoted&quot; &lt;shape&gt;"',
    )
    const reopened = await openPptx(await savePptx(opened))
    const saved = reopened.deck.slides[0]!.elements[at]!
    expect(elementAltText(saved)).toBe('A "quoted" <shape>')
    const cleared = setElementNvProps(reopened, 0, saved.id, { descr: '' })!
    expect(cleared.slide.elements[at]!.anchor.originalXml).not.toContain('descr=')

    const shown = reopened.deck.slides[0]!.elements.filter((e) => e.type !== 'passthrough')
    const group = groupElements(reopened, 0, [shown[0]!.id, shown[1]!.id])
    expect(group).toBeTruthy()
    const groupEl = reopened.deck.slides[0]!.elements.find((e) => e.type === 'group')!
    const onGroup = setElementNvProps(reopened, 0, groupEl.id, { descr: 'two shapes' })!
    const xml = onGroup.slide.elements.find((e) => e.type === 'group')!.anchor.originalXml
    expect(xml.match(/descr="two shapes"/g)).toHaveLength(1)
    expect(xml.indexOf('descr="two shapes"')).toBeLessThan(xml.indexOf('<p:grpSpPr'))
  })
})
