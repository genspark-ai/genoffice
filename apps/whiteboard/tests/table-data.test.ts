import { describe, expect, it } from 'vitest'
import type { ArrowShape, Shape } from '../src/shared/board'
import { shapeSchema } from '../src/shared/board'
import { detectMapping, hasHeader, type TableMapping } from '../src/renderer/table-data/columns'
import { tableShapes, tableSpec, updatedFromTable } from '../src/renderer/table-data/diagram'
import { copyShapes } from '../src/renderer/arrange'
import { laneAt } from '../src/renderer/swimlanes'
import { overlaps } from '../src/renderer/geometry'
import { SHAPE_WORDS } from '../src/renderer/table-data/strings-headers'
import { diagramTable, tableText } from '../src/renderer/table-data/export'
import { pastedTable, tableOf } from '../src/renderer/table-data/rows'

const ids = (prefix = 'n') => {
  let next = 0
  return () => `${prefix}${++next}`
}
const grid = (text: string) => tableOf(text.trim().replace(/ *\| */g, '\t'))!.rows
const draw = (rows: string[][], change: Partial<TableMapping> = {}, make = ids()) => {
  const mapping = { ...detectMapping(rows), ...change }
  return tableShapes(tableSpec(rows, mapping).spec, { x: 0, y: 0 }, make)
}
const boxes = (shapes: Shape[]) => shapes.filter((shape) => shape.type !== 'arrow' && shape.key)
const arrows = (shapes: Shape[]) => shapes.filter((s): s is ArrowShape => s.type === 'arrow')
const byKey = (shapes: Shape[], key: string) =>
  shapes.find((shape) => shape.type !== 'arrow' && shape.key === key)!
const text = (shape: Shape) => ('text' in shape ? shape.text : '')
const lines = (shapes: Shape[]) =>
  arrows(shapes)
    .map((arrow) => {
      const end = (id?: string) => shapes.find((shape) => shape.id === id)?.key
      return `${end(arrow.from)}>${end(arrow.to)}${arrow.label ? `:${arrow.label}` : ''}`
    })
    .sort()

const ORG = grid(`
Name | Title | Reports to
Ada | CEO |
Ben | CTO | Ada
Cy | CFO | Ada
Di | Engineer | Ben
Ed | Engineer | Ben
`)
const FLOW = grid(`
ID | Step | Next | Condition | Owner
1 | Receive order | 2 | | Sales
2 | In stock? | 3,4 | yes,no | Warehouse
3 | Ship | 5 | | Warehouse
4 | Back-order | 5 | | Sales
5 | Close | | | Sales
`)

describe('tableOf', () => {
  it('keeps tabs inside CSV cells when reading a table back', () => {
    const rows = [
      ['ID', 'Text'],
      ['1', 'call,\tthen email'],
    ]
    expect(tableOf(tableText(rows, ','))!.rows).toEqual(rows)
    expect(tableOf('ID;"Text\there"\n1;done')!.rows[0]).toEqual(['ID', 'Text\there'])
  })
  it('prefers a tab between cells even when one holds several commas', () => {
    expect(tableOf('Area, unit, floor\tID\nitem\t2')!.rows[0]).toEqual(['Area, unit, floor', 'ID'])
  })
  it('reads the cells a spreadsheet copies, a quoted cell with its tab and line break', () => {
    expect(tableOf('a\tb\r\n"x\ty\nz"\t"say ""hi"""\r\n')!.rows).toEqual([
      ['a', 'b'],
      ['x\ty\nz', 'say "hi"'],
    ])
  })
  it('reads a CSV by its commas or its semicolons', () => {
    expect(tableOf('a,b\n"Smith, J",2\n')!.rows[1]).toEqual(['Smith, J', '2'])
    expect(tableOf('a;b;c\n1,5;2;3\n')!.rows[1]).toEqual(['1,5', '2', '3'])
  })
  it('leaves out the rows and columns nothing is written in', () => {
    expect(tableOf('a\t\tb\n\t\t\n1\t\t2\n')!.rows).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ])
  })
  it('is not a table with one column or one row', () => {
    expect(tableOf('just words\nand more\n')).toBeUndefined()
    expect(tableOf('a\tb\n')).toBeUndefined()
  })
  it('takes pasted text for a table only when every row has the same cells', () => {
    expect(pastedTable('a\tb\n1\t2\n')).toBeDefined()
    expect(pastedTable('a,b\n1,2\n')).toBeUndefined()
    expect(pastedTable('a,b\n"x\ty",2\n')).toBeUndefined()
    expect(pastedTable('a\tb\nwords with\ta tab\tor two\n')).toBeUndefined()
  })
})

describe('detectMapping', () => {
  it('reads an organisation: who reports to whom, with the title under the name', () => {
    expect(detectMapping(ORG)).toMatchObject({
      header: true,
      name: 0,
      to: 2,
      links: 'parent',
      details: [1],
    })
    expect(detectMapping(ORG).id).toBeUndefined()
  })
  it('reads a flow: ids, the step as the name, the next steps, their labels and the lanes', () => {
    expect(detectMapping(FLOW)).toMatchObject({
      id: 0,
      name: 1,
      to: 2,
      links: 'next',
      label: 3,
      lane: 4,
    })
  })
  it('keeps a column headed as the name the name, though its values look like codes', () => {
    const rows = grid(`
Name | Title | Manager
P0 | Lead |
P1 | Dev | P0
P2 | Dev | P0
`)
    const mapping = detectMapping(rows)
    expect(mapping).toMatchObject({ name: 0, to: 2, links: 'parent', details: [1] })
    expect(mapping.id).toBeUndefined()
  })
  it('tells numbered rows by their number and calls them by their name', () => {
    const rows = grid(`
Employee ID | Name | Title | Manager ID
100 | Ada | CEO |
101 | Ben | CTO | 100
102 | Cy | CFO | 100
`)
    expect(detectMapping(rows)).toMatchObject({
      id: 0,
      name: 1,
      to: 3,
      links: 'parent',
      details: [2],
    })
  })
  it('reads the columns from the cells where the headings say nothing', () => {
    const rows = grid(`
A | B
Root |
Left | Root
Right | Root
Leaf | Left
`)
    expect(detectMapping(rows)).toMatchObject({ name: 0, to: 1, links: 'parent' })
    const chain = grid(`
A | B
One | Two
Two | Three
Three |
`)
    expect(detectMapping(chain)).toMatchObject({ name: 0, to: 1, links: 'next' })
  })
  it('takes a table without headings as rows', () => {
    const rows = grid(`
Root |
Left | Root
Right | Root
`)
    expect(hasHeader(rows)).toBe(false)
    expect(detectMapping(rows)).toMatchObject({ header: false, name: 0, to: 1, links: 'parent' })
  })
  it('reads a list of lines, one to a row', () => {
    const rows = grid(`
From | To
Web | API
Web | CDN
API | DB
`)
    expect(detectMapping(rows)).toMatchObject({ name: 0, to: 1, links: 'next' })
    expect(lines(draw(rows))).toEqual(['API>DB', 'Web>API', 'Web>CDN'])
  })
  it('takes the last word of a heading for a number, not the end of a word', () => {
    const table = (heading: string) =>
      detectMapping([
        [heading, 'Label', 'Next'],
        ['a1', 'One', 'a2'],
        ['a2', 'Two', 'a3'],
        ['a3', 'Three', ''],
      ])
    for (const heading of [
      'Employee ID',
      'taskId',
      'Step no.',
      'item_code',
      'Employee ID:',
      'Ref (No.)',
    ])
      expect(table(heading)).toMatchObject({ id: 0, name: 1 })
    const piano = detectMapping([
      ['Piano', 'Next'],
      ['Grand', 'Upright'],
      ['Upright', 'Spinet'],
      ['Spinet', ''],
    ])
    expect(piano).toMatchObject({ name: 0, to: 1 })
    expect(piano.id).toBeUndefined()
    const paid = detectMapping([
      ['PAID', 'Step', 'Next'],
      ['p1', 'One', 'Two'],
      ['p2', 'Two', 'Three'],
      ['p3', 'Three', ''],
    ])
    expect(paid).toMatchObject({ name: 1, to: 2 })
    expect(paid.id).toBeUndefined()
  })
  it('means one shape by each word of the shape column', () => {
    const words = Object.values(SHAPE_WORDS).flat()
    expect(new Set(words).size).toBe(words.length)
  })
  it('reads headings in the language of the table', () => {
    const rows = grid(`
\u59d3\u540d | \u804c\u4f4d | \u4e0a\u7ea7
\u7532 | \u603b\u7ecf\u7406 |
\u4e59 | \u7ecf\u7406 | \u7532
\u4e19 | \u7ecf\u7406 | \u7532
`)
    expect(detectMapping(rows)).toMatchObject({ name: 0, to: 2, links: 'parent', details: [1] })
  })
  it('makes a table without lines a set of items', () => {
    const rows = grid(`
Name | City
Ada | Oslo
Ben | Rome
`)
    const mapping = detectMapping(rows)
    expect(mapping.to).toBeUndefined()
    expect(mapping.name).toBe(0)
    expect(boxes(draw(rows))).toHaveLength(2)
    expect(arrows(draw(rows))).toHaveLength(0)
  })
})

describe('tableShapes', () => {
  it('draws an organisation as a tree, every row an object the board accepts', () => {
    const shapes = draw(ORG)
    for (const shape of shapes) expect(shapeSchema.safeParse(shape).success).toBe(true)
    expect(
      boxes(shapes)
        .map((shape) => shape.key)
        .sort(),
    ).toEqual(['Ada', 'Ben', 'Cy', 'Di', 'Ed'])
    expect(text(byKey(shapes, 'Ben'))).toBe('Ben\nCTO')
    expect(lines(shapes)).toEqual(['Ada>Ben', 'Ada>Cy', 'Ben>Di', 'Ben>Ed'])
    const [ada, ben, di] = ['Ada', 'Ben', 'Di'].map((key) => byKey(shapes, key))
    expect(ada.y).toBeLessThan(ben.y)
    expect(ben.y).toBeLessThan(di.y)
    expect(byKey(shapes, 'Cy').y).toBe(ben.y)
    expect(arrows(shapes).every((arrow) => arrow.key)).toBe(true)
  })
  it('draws a flow in lanes, a step that parts as a decision and the ends as terminators', () => {
    const shapes = draw(FLOW)
    expect(lines(shapes)).toEqual(['1>2', '2>3:yes', '2>4:no', '3>5', '4>5'])
    expect(shapes.filter((shape) => shape.type === 'lane').map(text)).toEqual([
      'Sales',
      'Warehouse',
    ])
    const kind = (key: string) =>
      (byKey(shapes, key) as { shape?: string }).shape ?? byKey(shapes, key).type
    expect([kind('1'), kind('2'), kind('3'), kind('5')]).toEqual([
      'terminator',
      'diamond',
      'rectangle',
      'terminator',
    ])
    expect(text(byKey(shapes, '2'))).toBe('In stock?')
  })
  it('takes the shape a column names, in the words of the table', () => {
    const rows = grid(`
Device | Type | Connects to
edge | Router | core
core | Switch | db1
db1 | \u6570\u636e\u5e93 |
`)
    const shapes = draw(rows)
    const kind = (key: string) =>
      (byKey(shapes, key) as { shape?: string }).shape ?? byKey(shapes, key).type
    expect([kind('edge'), kind('core'), kind('db1')]).toEqual(['router', 'switch', 'database'])
  })
  it('draws what a row points at and no row is as an item of its own', () => {
    const rows = grid(`
Name | Reports to
Ben | Ada
Cy | Ada
`)
    const mapping = detectMapping(rows)
    expect(tableSpec(rows, { ...mapping, to: 1, links: 'parent' }).mentioned).toEqual(['Ada'])
    expect(lines(draw(rows, { to: 1, links: 'parent' }))).toEqual(['Ada>Ben', 'Ada>Cy'])
  })
  it('stands trees that are not joined side by side, and lone items under them', () => {
    const rows = grid(`
Name | Reports to
A |
A1 | A
A2 | A
B |
B1 | B
Lone |
`)
    const shapes = draw(rows)
    const [a, b, a1, lone] = ['A', 'B', 'A1', 'Lone'].map((key) => byKey(shapes, key))
    expect(a.y).toBe(b.y)
    expect(b.x).toBeGreaterThan(byKey(shapes, 'A2').x + byKey(shapes, 'A2').width)
    expect(lone.y).toBeGreaterThan(a1.y + a1.height)
  })
  it('finds a name with a comma in it before it splits the cell', () => {
    const rows = grid(`
Name | Reports to
"Smith, J" |
Ben | "Smith, J"
Cy | "Smith, J"
`)
    expect(lines(draw(rows))).toEqual(['Smith, J>Ben', 'Smith, J>Cy'])
  })
})

describe('updatedFromTable', () => {
  const update = (shapes: Shape[], rows: string[][]) => {
    const mapping = detectMapping(rows)
    return updatedFromTable(shapes, tableSpec(rows, mapping).spec, ids('u'), mapping.links)
  }
  it('is nothing on a page no row was drawn on', () => {
    expect(update([], ORG)).toBeUndefined()
  })
  it('changes nothing while the table says what the page shows', () => {
    const shapes = draw(ORG)
    expect(update(shapes, ORG)).toMatchObject({ shapes, added: 0, changed: 0, removed: 0 })
  })
  it('gives a row its new words where its object was moved to', () => {
    const shapes = draw(ORG).map((shape) =>
      shape.key === 'Ben' ? { ...shape, x: 900, y: 700 } : shape,
    )
    const rows = ORG.map((row) => (row[0] === 'Ben' ? ['Ben', 'VP Engineering', 'Ada'] : row))
    const next = update(shapes, rows)!
    expect(next).toMatchObject({ added: 0, changed: 1, removed: 0 })
    expect(byKey(next.shapes, 'Ben')).toMatchObject({ x: 900, y: 700, text: 'Ben\nVP Engineering' })
    expect(byKey(next.shapes, 'Ben').id).toBe(byKey(shapes, 'Ben').id)
  })
  it('adds a new row beside the one it is joined to, clear of the others', () => {
    const shapes = draw(ORG)
    const next = update(shapes, [...ORG, ['Flo', 'Engineer', 'Ben']])!
    expect(next).toMatchObject({ added: 1, removed: 0 })
    const flo = byKey(next.shapes, 'Flo')
    expect(flo.y).toBe(byKey(next.shapes, 'Di').y)
    for (const other of boxes(next.shapes))
      if (other !== flo)
        expect(
          flo.x + flo.width <= other.x || other.x + other.width <= flo.x || flo.y !== other.y,
        ).toBe(true)
    expect(lines(next.shapes)).toContain('Ben>Flo')
    for (const shape of next.shapes) expect(shapeSchema.safeParse(shape).success).toBe(true)
  })
  it('takes away the object of a row that is gone, with its lines', () => {
    const shapes = draw(ORG)
    const next = update(
      shapes,
      ORG.filter((row) => row[0] !== 'Ed'),
    )!
    expect(next).toMatchObject({ added: 0, removed: 1 })
    expect(boxes(next.shapes).map((shape) => shape.key)).not.toContain('Ed')
    expect(lines(next.shapes)).toEqual(['Ada>Ben', 'Ada>Cy', 'Ben>Di'])
  })
  it('moves a line when a row is joined to another, and keeps a line drawn by hand', () => {
    const drawn = draw(ORG)
    const [cy, di] = ['Cy', 'Di'].map((key) => byKey(drawn, key))
    const own: Shape = {
      id: 'own',
      type: 'arrow',
      x: 0,
      y: 0,
      width: 1,
      height: 1,
      color: '#253247',
      points: [
        { x: 0, y: 0 },
        { x: 1, y: 1 },
      ],
      from: cy.id,
      to: di.id,
    }
    const sticker: Shape = {
      id: 'sticker',
      type: 'note',
      x: -500,
      y: -500,
      width: 100,
      height: 100,
      color: '#fef08a',
      text: 'mine',
    }
    const rows = ORG.map((row) => (row[0] === 'Ed' ? ['Ed', 'Engineer', 'Cy'] : row))
    const next = update([...drawn, own, sticker], rows)!
    expect(lines(next.shapes)).toEqual(['Ada>Ben', 'Ada>Cy', 'Ben>Di', 'Cy>Di', 'Cy>Ed'])
    expect(next).toMatchObject({ added: 0, changed: 1, removed: 0 })
    expect(next.shapes.find((shape) => shape.id === 'own')?.key).toBeUndefined()
    expect(next.shapes.find((shape) => shape.id === 'sticker')).toEqual(sticker)
    expect(byKey(next.shapes, 'Ed')).toMatchObject({ x: byKey(drawn, 'Ed').x })
  })
  it('leaves a locked object as it is', () => {
    const shapes = draw(ORG).map((shape) =>
      shape.key === 'Ed' || shape.key === 'Di' ? { ...shape, locked: true } : shape,
    )
    const rows = ORG.filter((row) => row[0] !== 'Ed').map((row) =>
      row[0] === 'Di' ? ['Di', 'Lead', 'Ben'] : row,
    )
    const next = update(shapes, rows)!
    expect(next).toMatchObject({ added: 0, changed: 0, removed: 0 })
    expect(text(byKey(next.shapes, 'Di'))).toBe('Di\nEngineer')
    expect(byKey(next.shapes, 'Ed')).toBeDefined()
  })
  it('leaves the drawing of another table alone, though a name is in both', () => {
    const other = grid(`
Name | Reports to
Ada |
Zed | Ada
Yan | Ada
Xi | Zed
`)
    const first = draw(ORG, {}, ids('a'))
    const second = draw(other, {}, ids('b')).map((shape) => ({ ...shape, y: shape.y + 900 }))
    const rows = ORG.map((row) => (row[0] === 'Cy' ? ['Cy', 'COO', 'Ada'] : row))
    const next = update([...first, ...second], rows)!
    expect(next).toMatchObject({ added: 0, changed: 1, removed: 0 })
    for (const shape of second) expect(next.shapes).toContainEqual(shape)
    expect(update(second, ORG)).toBeUndefined()
  })
  it('is still the drawing of a table most of whose rows were taken out', () => {
    const shapes = draw(ORG)
    const next = update(shapes, ORG.slice(0, 3))!
    expect(next).toMatchObject({ added: 0, changed: 0, removed: 3, likely: false })
    expect(update(shapes, ORG.slice(0, 4))).toMatchObject({ removed: 2, likely: true })
    expect(boxes(next.shapes).map((shape) => shape.key)).toEqual(['Ada', 'Ben'])
    expect(byKey(next.shapes, 'Ben')).toEqual(byKey(shapes, 'Ben'))
    const pair = grid(`
Name | Reports to
Ada |
Zed | Ada
`)
    expect(update(shapes, pair)).toBeUndefined()
  })
  it('updates the drawing that has most of a shortened table, not a small one that shares a name', () => {
    const small = grid(`
Name | Reports to
Ada |
Zed | Ada
`)
    const first = draw(ORG, {}, ids('a'))
    const second = draw(small, {}, ids('b')).map((shape) => ({ ...shape, y: shape.y + 900 }))
    const next = update([...first, ...second], ORG.slice(0, 3))!
    expect(next).toMatchObject({ added: 0, removed: 3, likely: false })
    for (const shape of second) expect(next.shapes).toContainEqual(shape)
  })
  describe('in a pool', () => {
    const laneOf = (shapes: Shape[], key: string) => laneAt(shapes, byKey(shapes, key))?.text
    const laneNames = (shapes: Shape[]) =>
      shapes.filter((shape) => shape.type === 'lane').map((shape) => text(shape))
    const clear = (shapes: Shape[]) => {
      const rows = boxes(shapes)
      return rows.every((a) => rows.every((b) => a === b || !overlaps(a, b)))
    }
    const edit = (change: (row: string[]) => string[] | undefined, more: string[][] = []) => [
      ...FLOW.flatMap((row) => {
        const next = change(row)
        return next ? [next] : []
      }),
      ...more,
    ]
    for (const direction of ['down', 'right'] as const) {
      const flow = () => draw(FLOW, { direction })
      const fresh = (shapes: Shape[], rows: string[][]) => {
        const mapping = { ...detectMapping(rows), direction }
        return updatedFromTable(shapes, tableSpec(rows, mapping).spec, ids('u'), mapping.links)
      }
      it(`puts a new step in its lane, running ${direction}, and makes the pool hold it`, () => {
        const shapes = flow()
        const rows = edit(
          (row) => (row[0] === '3' ? ['3', 'Ship', '6', '', 'Warehouse'] : row),
          [
            ['6', 'Deliver', '7', '', 'Warehouse'],
            ['7', 'Invoice', '5', '', 'Sales'],
          ],
        )
        const next = fresh(shapes, rows)!
        expect(next).toMatchObject({ added: 2, removed: 0 })
        expect(laneOf(next.shapes, '6')).toBe('Warehouse')
        expect(laneOf(next.shapes, '7')).toBe('Sales')
        expect(clear(next.shapes)).toBe(true)
        // what was there lies where it lay
        for (const key of ['1', '2', '3', '4', '5'])
          expect(byKey(next.shapes, key)).toMatchObject({
            x: byKey(shapes, key).x,
            y: byKey(shapes, key).y,
          })
        // every row within the lanes, to their end
        for (const row of boxes(next.shapes)) {
          const lane = laneAt(next.shapes, row)!
          expect(row.x).toBeGreaterThanOrEqual(lane.x)
          expect(row.y).toBeGreaterThanOrEqual(lane.y)
          expect(row.x + row.width).toBeLessThanOrEqual(lane.x + lane.width)
          expect(row.y + row.height).toBeLessThanOrEqual(lane.y + lane.height)
        }
        expect(laneNames(next.shapes)).toEqual(['Sales', 'Warehouse'])
        expect(fresh(next.shapes, rows)).toMatchObject({ shapes: next.shapes, added: 0 })
      })
      it(`moves a step the table gives another lane, running ${direction}`, () => {
        const shapes = flow()
        const rows = edit((row) => (row[0] === '4' ? [...row.slice(0, 4), 'Warehouse'] : row))
        const next = fresh(shapes, rows)!
        expect(next).toMatchObject({ added: 0, changed: 1, removed: 0 })
        expect(laneOf(next.shapes, '4')).toBe('Warehouse')
        expect(clear(next.shapes)).toBe(true)
        for (const key of ['1', '2', '3', '5'])
          expect(byKey(next.shapes, key)).toEqual(byKey(shapes, key))
        expect(fresh(next.shapes, rows)).toMatchObject({ shapes: next.shapes, changed: 0 })
      })
    }
    it('leads a line beside a step that came to stand between its ends', () => {
      const shapes = draw(FLOW)
      const rows = edit((row) => (row[0] === '4' ? [...row.slice(0, 4), 'Warehouse'] : row))
      const next = update(shapes, rows)!
      const line = (shapes: Shape[], key: string) => arrows(shapes).find((a) => a.key === key)!
      // Back-order now stands under Ship, in the way from the decision above
      expect(line(shapes, '2\n4').detour).toBeUndefined()
      expect(line(next.shapes, '2\n4').detour).toBeDefined()
      expect(line(next.shapes, '1\n2')).toEqual(line(shapes, '1\n2'))
    })
    it('leads the line straight again when its end moves back clear of the others', () => {
      const moved = edit((row) => (row[0] === '4' ? [...row.slice(0, 4), 'Warehouse'] : row))
      const there = update(draw(FLOW), moved)!
      // the steps that stood in the way are dragged down their lanes before it goes back
      const down = new Map([
        ['3', 900],
        ['5', 600],
      ])
      const cleared = there.shapes.map((shape) =>
        down.has(shape.key ?? '') ? { ...shape, y: shape.y + down.get(shape.key!)! } : shape,
      )
      const back = update(cleared, FLOW)!
      expect(laneOf(back.shapes, '4')).toBe('Sales')
      expect(arrows(back.shapes).find((a) => a.key === '2\n4')!.detour).toBeUndefined()
    })
    it('keeps a row taller than its lane inside it, the lane grown round the row', () => {
      const rows = [[...FLOW[0], 'Note', 'Tool'], ...FLOW.slice(1).map((row) => [...row, '', ''])]
      const grown = [...rows, ['6', 'Audit', '5', '', 'Sales', 'every quarter', 'ledger']]
      const mapping = (table: string[][]) => ({
        ...detectMapping(table),
        direction: 'right' as const,
        details: [5, 6],
      })
      const shapes = tableShapes(tableSpec(rows, mapping(rows)).spec, { x: 0, y: 0 }, ids())
      const next = updatedFromTable(shapes, tableSpec(grown, mapping(grown)).spec, ids('u'))!
      const row = byKey(next.shapes, '6')
      const lane = laneAt(next.shapes, row)!
      expect(lane.text).toBe('Sales')
      expect(row.height).toBeGreaterThan(84)
      expect(row.y).toBeGreaterThan(lane.y)
      expect(row.y + row.height).toBeLessThan(lane.y + lane.height)
    })
    it('leaves a pool with a locked lane at its size', () => {
      const shapes = draw(FLOW).map((shape) =>
        shape.type === 'lane' && text(shape) === 'Warehouse' ? { ...shape, locked: true } : shape,
      )
      const rows = edit(
        (row) => (row[0] === '5' ? ['5', 'Close', '6', '', 'Sales'] : row),
        [
          ['6', 'File', '7', '', 'Sales'],
          ['7', 'Archive', '', '', 'Sales'],
        ],
      )
      const next = update(shapes, rows)!
      expect(next.added).toBe(2)
      for (const lane of shapes.filter((shape) => shape.type === 'lane'))
        expect(next.shapes).toContainEqual(lane)
    })
    it('keeps the lanes of a pool with a locked step, though one is emptied', () => {
      const three = edit((row) => row, [['6', 'Audit', '5', '', 'Finance']])
      const shapes = draw(three).map((shape) =>
        shape.key === '1' ? { ...shape, locked: true } : shape,
      )
      const next = update(shapes, FLOW)!
      expect(next.removed).toBe(1)
      for (const lane of shapes.filter((shape) => shape.type === 'lane'))
        expect(next.shapes).toContainEqual(lane)
    })
    it('stands a tall row clear of a note in the middle of the lane it grew', () => {
      const rows = [[...FLOW[0], 'Note', 'Tool'], ...FLOW.slice(1).map((row) => [...row, '', ''])]
      const grown = [...rows, ['6', 'Audit', '', '', 'Sales', 'every quarter', 'ledger']]
      const mapping = (table: string[][]) => ({
        ...detectMapping(table),
        direction: 'right' as const,
        details: [5, 6],
      })
      const drawn = tableShapes(tableSpec(rows, mapping(rows)).spec, { x: 0, y: 0 }, ids())
      const close = byKey(drawn, '5')
      // a note by hand where the lane will be wider, after the last step
      const note = {
        id: 'note',
        type: 'note',
        x: close.x + 20,
        y: close.y + close.height + 4,
        width: 150,
        height: 40,
        color: '#fde68a',
        text: 'by hand',
      } as Shape
      const next = updatedFromTable(
        [...drawn, note],
        tableSpec(grown, mapping(grown)).spec,
        ids('u'),
      )!
      const solid = next.shapes.filter((shape) => shape.type !== 'arrow' && shape.type !== 'lane')
      const row = byKey(next.shapes, '6')
      expect(solid.every((other) => other === row || !overlaps(row, other))).toBe(true)
    })
    it('carries a step put past the end of a lane along when a lane before it grows', () => {
      const rows = [
        [...FLOW[0], 'Note', 'Tool', 'Site'],
        ...FLOW.slice(1).map((row) => [...row, '', '']),
      ]
      const grown = [
        ...rows.map((row) => (row[0] === '5' ? ['5', 'Close', '6', '', 'Sales', '', '', ''] : row)),
        ['6', 'Audit', '7', '', 'Sales', 'every quarter', 'ledger', 'head office'],
        ['7', 'Restock', '', '', 'Warehouse', '', '', ''],
      ]
      const mapping = (table: string[][]) => ({
        ...detectMapping(table),
        direction: 'right' as const,
        details: [5, 6, 7],
      })
      const drawn = tableShapes(tableSpec(rows, mapping(rows)).spec, { x: 0, y: 0 }, ids())
      const next = updatedFromTable(drawn, tableSpec(grown, mapping(grown)).spec, ids('u'))!
      for (const [key, name] of [
        ['6', 'Sales'],
        ['7', 'Warehouse'],
        ['2', 'Warehouse'],
      ]) {
        const row = byKey(next.shapes, key)
        const lane = laneAt(next.shapes, row)!
        expect(lane.text).toBe(name)
        expect(row.y).toBeGreaterThan(lane.y)
        expect(row.y + row.height).toBeLessThan(lane.y + lane.height)
        expect(row.x + row.width).toBeLessThan(lane.x + lane.width)
      }
    })
    it('keeps a lane the update emptied that still has a frame in it', () => {
      const three = edit((row) => row, [['6', 'Audit', '5', '', 'Finance']])
      const drawn = draw(three)
      const lane = drawn.find((shape) => shape.type === 'lane' && text(shape) === 'Finance')!
      const frame = {
        id: 'frame',
        type: 'frame',
        x: lane.x + 10,
        y: lane.y + 300,
        width: lane.width - 20,
        height: 80,
        color: '#e2e8f0',
        text: 'Notes',
      } as Shape
      const next = update([...drawn, frame], FLOW)!
      expect(next.removed).toBe(1)
      expect(laneNames(next.shapes)).toContain('Finance')
      expect(next.shapes).toContainEqual(frame)
      expect(laneNames(update(drawn, FLOW)!.shapes)).toEqual(['Sales', 'Warehouse'])
    })
    it('gives a lane the new name the table has for it, and moves nothing', () => {
      const shapes = draw(FLOW)
      const rows = edit((row) => row.map((cell) => (cell === 'Sales' ? 'Revenue' : cell)))
      const next = update(shapes, rows)!
      expect(laneNames(next.shapes)).toEqual(['Revenue', 'Warehouse'])
      for (const row of boxes(shapes)) expect(next.shapes).toContainEqual(row)
      expect(update(next.shapes, rows)).toMatchObject({ shapes: next.shapes })
    })
    it('adds a lane for one the table gained, and takes away one it emptied', () => {
      const shapes = draw(FLOW)
      const gained = edit((row) => row, [['6', 'Audit', '5', '', 'Finance']])
      const next = update(shapes, gained)!
      expect(laneNames(next.shapes)).toEqual(['Sales', 'Warehouse', 'Finance'])
      expect(laneOf(next.shapes, '6')).toBe('Finance')
      const emptied = gained.map((row) =>
        row.map((cell) => (cell === 'Warehouse' ? 'Sales' : cell)),
      )
      const last = update(next.shapes, emptied)!
      expect(laneNames(last.shapes)).toEqual(['Sales', 'Finance'])
      for (const key of ['2', '3']) expect(laneOf(last.shapes, key)).toBe('Sales')
      expect(laneOf(last.shapes, '6')).toBe('Finance')
      expect(clear(last.shapes)).toBe(true)
    })
    it('leaves a locked step in its lane', () => {
      const shapes = draw(FLOW).map((shape) =>
        shape.key === '4' ? { ...shape, locked: true } : shape,
      )
      const rows = edit((row) => (row[0] === '4' ? [...row.slice(0, 4), 'Warehouse'] : row))
      expect(update(shapes, rows)).toMatchObject({ shapes, changed: 0 })
    })
  })
  describe('with more than one drawing of the table on the page', () => {
    const of = (shapes: Shape[], prefix: string) =>
      shapes.filter((shape) => shape.id.startsWith(prefix))
    const twice = () => [
      ...draw(ORG, {}, ids('a')),
      ...draw(ORG, {}, ids('c')).map((shape) => ({ ...shape, y: shape.y + 900 })),
    ]
    const edited = [
      ...ORG.filter((row) => row[0] !== 'Ed').map((row) =>
        row[0] === 'Cy' ? ['Cy', 'COO', 'Ada'] : row,
      ),
      ['Flo', 'Designer', 'Ben'],
    ]
    it('brings each copy up to the table', () => {
      const next = update(twice(), edited)!
      expect(next).toMatchObject({ added: 1, changed: 1, removed: 1, likely: true })
      const made = boxes(next.shapes).filter((shape) => shape.key === 'Flo')
      expect(made).toHaveLength(2)
      expect(new Set(made.map((shape) => shape.table)).size).toBe(2)
      for (const shape of boxes(next.shapes).filter((s) => s.key === 'Cy'))
        expect(text(shape)).toContain('COO')
      expect(boxes(next.shapes).some((shape) => shape.key === 'Ed')).toBe(false)
      expect(lines(next.shapes)).toEqual(
        ['Ada>Ben', 'Ada>Cy', 'Ben>Di', 'Ben>Flo'].flatMap((line) => [line, line]),
      )
      // no line runs from one copy to the other
      for (const arrow of arrows(next.shapes)) {
        const end = (at?: string) => next.shapes.find((shape) => shape.id === at)?.table
        expect(end(arrow.from)).toBe(end(arrow.to))
      }
      expect(update(next.shapes, edited)).toMatchObject({ shapes: next.shapes, changed: 0 })
    })
    it('cuts each copy down with a table most rows were taken out of', () => {
      const next = update(twice(), ORG.slice(0, 3))!
      expect(next).toMatchObject({ removed: 3, likely: false })
      expect(boxes(next.shapes)).toHaveLength(4)
    })
    it('gives a copy back the object that was deleted from it, not a line to the other copy', () => {
      const shapes = twice().filter((shape) => shape.id !== byKey(of(twice(), 'c'), 'Di').id)
      const next = update(shapes, ORG)!
      expect(boxes(next.shapes).filter((shape) => shape.key === 'Di')).toHaveLength(2)
      expect(lines(next.shapes).filter((line) => line === 'Ben>Di')).toHaveLength(2)
    })
    it('leaves alone another diagram whose rows are numbered alike', () => {
      const steps = (names: string[]) => [
        ['ID', 'Step', 'Next'],
        ...names.map((name, at) => [`${at + 1}`, name, at + 1 < names.length ? `${at + 2}` : '']),
      ]
      const mine = draw(steps(['Order', 'Pack', 'Ship', 'Bill']), {}, ids('a'))
      const other = draw(steps(['Boil', 'Steep', 'Pour', 'Drink']), {}, ids('c')).map((shape) => ({
        ...shape,
        x: shape.x + 900,
      }))
      const next = update([...mine, ...other], steps(['Order', 'Pick', 'Ship', 'Bill', 'Close']))!
      expect(next).toMatchObject({ added: 1, changed: 2, removed: 0, likely: true })
      for (const shape of other) expect(next.shapes).toContainEqual(shape)
      // on its own it is offered, but not as the thing to do
      expect(update(other, steps(['Order', 'Pack', 'Ship', 'Bill']))).toMatchObject({
        likely: false,
      })
    })
    it('takes the drawing holding the table, renamed throughout, over a small one that kept a name', () => {
      const steps = (names: string[]) => [
        ['ID', 'Step', 'Next'],
        ...names.map((name, at) => [`${at + 1}`, name, at + 1 < names.length ? `${at + 2}` : '']),
      ]
      const real = draw(steps(['Order', 'Pack', 'Ship', 'Bill', 'Close', 'File']), {}, ids('a'))
      const small = draw(steps(['Receive', 'Stock']), {}, ids('c')).map((shape) => ({
        ...shape,
        x: shape.x + 900,
      }))
      const renamed = steps(['Receive', 'Box', 'Send', 'Invoice', 'Settle', 'Archive'])
      const next = update([...real, ...small], renamed)!
      expect(next).toMatchObject({ changed: 6, likely: false })
      for (const shape of small) expect(next.shapes).toContainEqual(shape)
    })
    it('takes along a copy one of whose objects was renamed on the board', () => {
      const shapes = twice().map((shape) =>
        shape.id === byKey(of(twice(), 'c'), 'Ben').id && 'text' in shape
          ? ({ ...shape, text: 'Benny' } as Shape)
          : shape,
      )
      const next = update(shapes, ORG.slice(0, 3))!
      expect(next).toMatchObject({ removed: 3, likely: false })
      expect(boxes(next.shapes)).toHaveLength(4)
    })
    it('brings every part up to a table renamed throughout', () => {
      const steps = (names: string[], from = 1, last = from + names.length - 1) => [
        ['ID', 'Step', 'Next'],
        ...names.map((name, at) => [
          `${from + at}`,
          name,
          from + at < last ? `${from + at + 1}` : '',
        ]),
      ]
      const left = draw(steps(['Order', 'Pack', 'Ship']), {}, ids('a'))
      const right = draw(steps(['Bill', 'Close'], 4), {}, ids('c')).map((shape) => ({
        ...shape,
        x: shape.x + 900,
      }))
      const renamed = steps(['Receive', 'Box', 'Send', 'Invoice', 'Settle'])
      const next = update([...left, ...right], renamed)!
      expect(next).toMatchObject({ added: 0, changed: 5, removed: 0, likely: false })
      expect(boxes(next.shapes).map(text)).toEqual(['Receive', 'Box', 'Send', 'Invoice', 'Settle'])
      expect(lines(next.shapes)).toEqual(['1>2', '2>3', '3>4', '4>5'])
    })
    it('keeps parts as parts when one shows a row of the other', () => {
      const left = draw(ORG.slice(0, 3), {}, ids('a'))
      const right = draw([ORG[0], ...ORG.slice(4)], {}, ids('c')).map((shape) => ({
        ...shape,
        x: shape.x + 900,
      }))
      expect(
        boxes(right)
          .map((shape) => shape.key)
          .sort(),
      ).toEqual(['Ben', 'Di', 'Ed'])
      const next = update([...left, ...right], ORG)!
      expect(
        boxes(next.shapes)
          .map((shape) => shape.key)
          .sort(),
      ).toEqual(['Ada', 'Ben', 'Ben', 'Cy', 'Di', 'Ed'])
    })
    it('keeps the parts of a table drawn apart as parts, joined by the lines between them', () => {
      const left = draw(ORG.slice(0, 3), {}, ids('a'))
      const right = draw(
        grid(`
Name | Title | Reports to
Di | Engineer |
Ed | Engineer | Di
`),
        {},
        ids('c'),
      ).map((shape) => ({ ...shape, x: shape.x + 900 }))
      const rows = [
        ...ORG.map((row) => (row[0] === 'Ed' ? ['Ed', 'Engineer', 'Di'] : row)),
        ['Flo', 'Designer', 'Ed'],
        ['Gus', 'Advisor', ''],
      ]
      const next = update([...left, ...right], rows)!
      expect(
        boxes(next.shapes)
          .map((shape) => shape.key)
          .sort(),
      ).toEqual(['Ada', 'Ben', 'Cy', 'Di', 'Ed', 'Flo', 'Gus'].sort())
      const table = (key: string) => byKey(next.shapes, key).table
      expect(table('Flo')).toBe(table('Ed'))
      expect(table('Gus')).toBe(table('Ada'))
      expect(lines(next.shapes)).toEqual(['Ada>Ben', 'Ada>Cy', 'Ben>Di', 'Di>Ed', 'Ed>Flo'].sort())
      expect(update(next.shapes, rows)).toMatchObject({ shapes: next.shapes, added: 0 })
    })
  })
  it('tells apart keys that differ by a dot or a dash', () => {
    const rows = grid(`
ID | Step | Next
1.2 | One | 12
12 | Two | A-1
A-1 | Three | A1
A1 | Four |
`)
    const shapes = draw(rows)
    expect(
      boxes(shapes)
        .map((shape) => shape.key)
        .sort(),
    ).toEqual(['1.2', '12', 'A-1', 'A1'])
    expect(update(shapes, rows)).toMatchObject({ shapes })
  })
  it('takes a label off a line when the table no longer has it, but not off a locked line', () => {
    const shapes = draw(FLOW)
    const cleared = FLOW.map((row) =>
      row[0] === '2' ? ['2', 'In stock?', '3,4', '', 'Warehouse'] : row,
    )
    const next = update(shapes, cleared)!
    expect(lines(next.shapes)).toEqual(['1>2', '2>3', '2>4', '3>5', '4>5'])
    const locked = shapes.map((shape) =>
      shape.type === 'arrow' ? { ...shape, locked: true } : shape,
    )
    expect(lines(update(locked, cleared)!.shapes)).toEqual(lines(shapes))
  })
  it('draws a new line over the lanes', () => {
    const shapes = draw(FLOW)
    const rows = FLOW.map((row) =>
      row[0] === '1' ? ['1', 'Receive order', '2,5', '', 'Sales'] : row,
    )
    const next = update(shapes, rows)!.shapes
    const added = next.findIndex((shape) => shape.type === 'arrow' && shape.key === '1\n5')
    const lanes = next.flatMap((shape, at) =>
      shape.type === 'lane' || shape.type === 'pool' ? [at] : [],
    )
    expect(added).toBeGreaterThan(Math.max(...lanes))
    expect(added).toBeLessThan(next.findIndex((shape) => shape.key === '1'))
  })
  it('makes room for the lines a row gains, in a new object and in one that was there', () => {
    const rows = grid(`
Name | Title | Team | Site | Reports to
Ada | CEO | Board | Oslo |
Ben | CTO | Tech | Rome | Ada
`)
    const few = draw(rows, { details: [] })
    const mapping = { ...detectMapping(rows), details: [1, 2, 3] }
    const spec = tableSpec([...rows, ['Cy', 'CFO', 'Money', 'Bonn', 'Ada']], mapping).spec
    const next = updatedFromTable(few, spec, ids('u'), 'parent')!
    expect(byKey(next.shapes, 'Ben').height).toBe(byKey(few, 'Ben').height + 44)
    expect(byKey(next.shapes, 'Cy').height).toBe(byKey(next.shapes, 'Ben').height)
    const lone = draw(
      grid(`
Name | Title | Team | Site
Ada | CEO | Board | Oslo
Ben | CTO | Tech | Rome
`),
      { details: [1, 2, 3] },
    )
    expect(byKey(lone, 'Ada').height).toBe(byKey(next.shapes, 'Ben').height)
  })
  it('does not write a column under the name that is given another part', () => {
    const shapes = draw(ORG, { details: [1, 2] })
    expect(text(byKey(shapes, 'Ben'))).toBe('Ben\nCTO')
  })
  it('keeps a long key of characters outside the basic plane within what a board saves', () => {
    const long = '\u{1F600}'.repeat(120)
    const shapes = draw([
      ['Name', 'Reports to'],
      [long, ''],
      [`${long}b`, long],
      ['c', long],
    ])
    for (const shape of shapes) expect(shapeSchema.safeParse(shape).success).toBe(true)
  })
  it('leaves the row with the object: a copy is not a row of the table', () => {
    const copies = copyShapes(draw(ORG), { x: 10, y: 10 }, ids('c'))
    expect(copies.some((shape) => shape.key || shape.table)).toBe(false)
  })
  it('finds a row whatever the case of its key', () => {
    const shapes = draw(ORG)
    const rows = ORG.map((row) => (row[0] === 'Di' ? ['DI', 'Lead', 'Ben'] : row))
    const next = update(shapes, rows)!
    expect(next).toMatchObject({ added: 0, removed: 0 })
    expect(text(byKey(next.shapes, 'Di'))).toBe('DI\nLead')
  })
})

describe('diagramTable', () => {
  const note = (id: string, text: string, x: number): Shape => ({
    id,
    type: 'note',
    x,
    y: 0,
    width: 100,
    height: 100,
    color: '#fef08a',
    text,
  })
  const line = (id: string, from: string, to: string, label?: string): Shape => ({
    id,
    type: 'arrow',
    x: 0,
    y: 0,
    width: 1,
    height: 1,
    color: '#253247',
    points: [
      { x: 0, y: 0 },
      { x: 1, y: 1 },
    ],
    from,
    to,
    ...(label ? { label } : {}),
  })
  const drawn = [
    note('a', 'Plan', 0),
    note('b', 'Build,\ntest', 200),
    note('c', 'Ship', 400),
    line('ab', 'a', 'b'),
    line('ac', 'a', 'c', 'if small'),
  ]
  it('is nothing on a page without an object to list', () => {
    expect(diagramTable([line('l', 'x', 'y')], ids('t'))).toBeUndefined()
  })
  it('lists the objects with what they are joined to, and gives them keys', () => {
    const table = diagramTable(drawn, ids('t'))!
    expect(table.rows).toEqual([
      ['ID', 'Text', 'Next', 'Line label', 'Shape'],
      ['N1', 'Plan', 'N2, N3', ', if small', 'note'],
      ['N2', 'Build,\ntest', '', '', 'note'],
      ['N3', 'Ship', '', '', 'note'],
    ])
    expect(table.shapes.filter((shape) => shape.type === 'note').map((s) => s.key)).toEqual([
      'N1',
      'N2',
      'N3',
    ])
    expect(diagramTable(table.shapes, ids('t'))!.shapes).toBe(table.shapes)
  })
  it('gives a line whose label would read as several a row of its own', () => {
    const table = diagramTable(
      [...drawn.slice(0, 4), line('ac', 'a', 'c', 'yes, always')],
      ids('t'),
    )!
    expect(table.rows.slice(1, 3)).toEqual([
      ['N1', 'Plan', 'N2', '', 'note'],
      ['N1', '', 'N3', 'yes, always', ''],
    ])
  })
  it('names the lane an object lies in', () => {
    const table = diagramTable(draw(FLOW), ids('t'))!
    expect(table.rows[0]).toEqual(['ID', 'Text', 'Next', 'Line label', 'Shape', 'Lane'])
    expect(table.rows[2]).toEqual(['2', 'In stock?', '3, 4', 'yes, no', 'diamond', 'Warehouse'])
  })
  it('reads back, edited in a spreadsheet, onto the same objects', () => {
    const table = diagramTable(drawn, ids('t'))!
    const copied = tableText(table.rows, '\t')
    const edited = pastedTable(copied.replace('Ship', 'Release').replace('if small', 'when ready'))!
    const mapping = detectMapping(edited.rows)
    expect(mapping).toMatchObject({ id: 0, name: 1, to: 2, links: 'next', label: 3, shape: 4 })
    const next = updatedFromTable(table.shapes, tableSpec(edited.rows, mapping).spec, ids('u'))!
    expect(next).toMatchObject({ added: 0, removed: 0 })
    const byId = (id: string) => next.shapes.find((shape) => shape.id === id)!
    expect(byId('c')).toMatchObject({ text: 'Release', x: 400 })
    expect(byId('b')).toMatchObject({ text: 'Build,\ntest' })
    expect(
      next.shapes
        .filter((shape) => shape.type === 'arrow')
        .map((shape) => shape.id)
        .sort(),
    ).toEqual(['ab', 'ac'])
    expect(text(byId('a'))).toBe('Plan')
    expect(byId('ac')).toMatchObject({ label: 'when ready' })
  })
  it('writes a CSV a spreadsheet reads back cell for cell', () => {
    const rows = [
      ['a', 'b,c', 'say "hi"'],
      ['line\nbreak', '', 'x'],
    ]
    expect(tableOf(tableText(rows, ','))!.rows).toEqual(rows)
  })
})
