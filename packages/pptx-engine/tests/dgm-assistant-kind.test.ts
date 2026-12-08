import { describe, expect, it } from 'vitest'
import { validatePptx as validatePptxParts } from '../../../tools/ooxml-validate/validate-pptx.mjs'
import { readDgmDataTree, type DgmDataNode } from '../src/dgm-model'
import { DATA, foreignDiagramDeck } from './dgm-foreign-fixture'
import {
  addDiagram,
  convertDiagramToText,
  convertTextToDiagram,
  createBlankPptx,
  editDiagramNode,
  openPptx,
  savePptx,
  setDiagramLayout,
  type DgmNodeAction,
  type OpenedPptx,
  type PassthroughElement,
  type SmartArtItem,
} from '../src/index'

const BOX = { x: 914400, y: 1600200, cx: 10363200, cy: 3657600 }
const CHART: SmartArtItem[] = [
  { text: 'Lead', children: [{ text: 'Sales', children: [{ text: 'East' }] }, { text: 'Ops' }] },
]

function handle(opened: OpenedPptx) {
  const frame = () =>
    opened.deck.slides[0]!.elements.find(
      (e) => e.type === 'passthrough' && e.kind === 'smartart',
    ) as PassthroughElement
  const data = () => opened.archive.readText(DATA)!
  const act = (action: DgmNodeAction, path: number[], opts = {}) =>
    editDiagramNode(opened, 0, frame().id, action, path, opts)
  // the tree as the outline shows it, an assistant marked with *
  const outline = () => {
    const lines: string[] = []
    const walk = (nodes: readonly DgmDataNode[], level: number): void => {
      for (const n of nodes) {
        lines.push('>'.repeat(level) + n.text + (n.asst ? '*' : ''))
        walk(n.children ?? [], level + 1)
      }
    }
    walk(readDgmDataTree(data()), 0)
    return lines.join(' ')
  }
  /** how the point of an item is written: its type attribute, if it has one */
  const kind = (text: string) =>
    new RegExp(
      `<dgm:pt modelId="[^"]+"( type="[a-z]+")?><dgm:prSet[^>]*/?>(?:(?!</dgm:pt>).)*>${text}<`,
    ).exec(data())?.[1] ?? ''
  const drawnOnce = (text: string) =>
    frame()
      .diagram!.drawn.match(/<dsp:sp modelId="[^"]*">.*?<\/dsp:sp>/g)!
      .filter((sp) => sp.includes(`>${text}<`)).length === 1
  return { opened, frame, data, act, outline, kind, drawnOnce }
}

async function chart() {
  const opened = await openPptx(await createBlankPptx())
  addDiagram(opened, 0, { layout: 'organizationChart', items: CHART, offset: BOX })
  const d = handle(opened)
  d.act('addAssistant', [0], { text: 'Aide' })
  expect(d.outline()).toBe('Lead >Sales >>East >Ops >Aide*')
  return d
}

describe('an assistant is one of the item it is under', () => {
  it('promoted to the top it is read as an ordinary item, keeps the kind its point has as PowerPoint keeps it, and takes an assistant of its own', async () => {
    const d = await chart()
    expect(d.kind('Aide')).toBe(' type="asst"')
    expect(d.act('promote', [0, 2])?.path).toEqual([1])
    expect(d.outline()).toBe('Lead >Sales >>East >Ops Aide')
    expect(d.kind('Aide')).toBe(' type="asst"')
    expect(d.frame().diagram!.assts).toBeUndefined()
    expect(d.drawnOnce('Aide')).toBe(true)
    // Add Assistant on it now gives it an assistant, not a sibling
    expect(d.act('addAssistant', [1], { text: 'Clerk' })?.path).toEqual([1, 0])
    expect(d.outline()).toBe('Lead >Sales >>East >Ops Aide >Clerk*')
    expect(await validatePptxParts(Buffer.from(await savePptx(d.opened)))).toEqual([])
  })

  it('promoted to under another item it stays an assistant, of that item', async () => {
    const d = await chart()
    d.act('addAssistant', [0, 0], { text: 'Deep' })
    expect(d.outline()).toBe('Lead >Sales >>East >>Deep* >Ops >Aide*')
    expect(d.act('promote', [0, 0, 1])?.path).toEqual([0, 1])
    expect(d.outline()).toBe('Lead >Sales >>East >Deep* >Ops >Aide*')
    expect(d.kind('Deep')).toBe(' type="asst"')
    expect(d.drawnOnce('Deep')).toBe(true)
  })

  it('demoted again under an item, a former assistant is an ordinary item of it', async () => {
    const d = await chart()
    d.act('promote', [0, 2])
    d.act('demote', [1])
    expect(d.outline()).toBe('Lead >Sales >>East >Ops >Aide')
    expect(d.kind('Aide')).toBe('')
  })

  it('an ordinary item demoted under an assistant stays ordinary, listed in the assistant’s box', async () => {
    const d = await chart()
    // Ops after Aide, then under it
    d.act('moveAfter', [0, 1])
    expect(d.outline()).toBe('Lead >Sales >>East >Aide* >Ops')
    expect(d.act('demote', [0, 2])?.path).toEqual([0, 1, 0])
    expect(d.outline()).toBe('Lead >Sales >>East >Aide* >>Ops')
    expect(d.kind('Ops')).toBe('')
    expect(d.kind('Aide')).toBe(' type="asst"')
    expect(d.drawnOnce('Ops')).toBe(true)
    expect(d.drawnOnce('Aide')).toBe(true)
  })

  it('left at the top when its item is deleted and what was under it kept, it is read as ordinary and its point keeps its kind; left under another item, an assistant', async () => {
    const d = await chart()
    d.act('delete', [0], { keepChildren: true })
    expect(d.outline()).toBe('Sales >East Ops Aide')
    expect(d.kind('Aide')).toBe(' type="asst"')
    const e = await chart()
    e.act('addAssistant', [0, 0], { text: 'Deep' })
    e.act('delete', [0, 0], { keepChildren: true })
    expect(e.outline()).toBe('Lead >East >Deep* >Ops >Aide*')
    expect(e.kind('Deep')).toBe(' type="asst"')
  })

  it('moved among its siblings it keeps its kind and its point', async () => {
    const d = await chart()
    const before = d.data().match(/<dgm:pt modelId="([^"]+)" type="asst"/)![1]
    d.act('moveBefore', [0, 2])
    expect(d.outline()).toBe('Lead >Sales >>East >Aide* >Ops')
    expect(d.data().match(/<dgm:pt modelId="([^"]+)" type="asst"/)![1]).toBe(before)
  })

  it('stays what it is through a layout without assistants and back, shown there as any item under its parent', async () => {
    const d = await chart()
    setDiagramLayout(d.opened, 0, d.frame().id, 'basicProcess')
    expect(d.kind('Aide')).toBe(' type="asst"')
    expect(d.drawnOnce('Aide')).toBe(true)
    expect(d.frame().diagram!.drawn).toMatch(/>Lead<.*>Aide</)
    setDiagramLayout(d.opened, 0, d.frame().id, 'organizationChart')
    expect(d.outline()).toBe('Lead >Sales >>East >Ops >Aide*')
    expect(d.frame().diagram!.assts).toHaveLength(1)
    expect(await validatePptxParts(Buffer.from(await savePptx(d.opened)))).toEqual([])
  })

  it('converted to text and back it is an ordinary item: the text holds no kinds', async () => {
    const d = await chart()
    const box = convertDiagramToText(d.opened, 0, d.frame().id)!
    const back = convertTextToDiagram(d.opened, 0, box.elementId, 'organizationChart')!
    expect(back).not.toBeNull()
    const again = handle(d.opened)
    expect(again.outline()).toBe('Lead >Sales >>East >Ops >Aide')
    expect(again.data()).not.toContain('type="asst"')
  })

  it('a point at the top that a file calls an assistant is read and drawn as an item, and keeps its kind through an edit', async () => {
    const d = await chart()
    // as a file could hold it: an assistant with no item over it
    d.opened.archive.entries.set(
      DATA,
      Buffer.from(
        d
          .data()
          .replace(
            /(<dgm:pt modelId="[^"]+")(><dgm:prSet\/><dgm:spPr\/><dgm:t>(?:(?!<\/dgm:pt>).)*>Lead<)/,
            '$1 type="asst"$2',
          ),
      ),
    )
    const opened = await openPptx(Buffer.from(await savePptx(d.opened)))
    const e = handle(opened)
    expect(e.kind('Lead')).toBe(' type="asst"')
    expect(e.outline()).toBe('Lead >Sales >>East >Ops >Aide*')
    expect(e.drawnOnce('Lead')).toBe(true)
    e.act('setText', [0, 1], { text: 'Operations' })
    expect(e.kind('Lead')).toBe(' type="asst"')
  })

  it('in a chart PowerPoint made: promoted to the top its point keeps the kind, with the layout part untouched', async () => {
    const bytes = await foreignDiagramDeck('organizationChart', CHART, { officeName: 'orgChart1' })
    const d = handle(await openPptx(bytes))
    expect(d.frame().diagram!.foreign).toBe(true)
    const layout = d.opened.archive.readText('ppt/diagrams/layout1.xml')
    d.act('addAssistant', [0], { text: 'Aide' })
    expect(d.kind('Aide')).toBe(' type="asst"')
    d.act('promote', [0, 2])
    expect(d.outline()).toBe('Lead >Sales >>East >Ops Aide')
    expect(d.kind('Aide')).toBe(' type="asst"')
    expect(d.opened.archive.readText('ppt/diagrams/layout1.xml')).toBe(layout)
  })
})
