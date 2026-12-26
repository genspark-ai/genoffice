// @vitest-environment jsdom
import { describe, expect, it } from 'vitest'
import type { VsdxDrawShape } from '@genoffice/vsdx-reader'
import { boardToVisio } from '../src/main/board-to-visio'
import { sectionsOf } from '../src/renderer/shape-layout'
import { editorBox, fitSections } from '../src/renderer/ShapeView'
import { libraryShape, placedShape } from '../src/renderer/shape-library'
import { styleOf, styleScope } from '../src/renderer/style'
import { boardSchema, type Shape } from '../src/shared/board'
import { onePage } from './one-page'

const box = { x: 0, y: 0, width: 160, height: 120 }
const klass = (text: string, more: Partial<Shape> = {}): Shape =>
  ({ ...libraryShape('umlClass', 'a', box), text, ...more }) as Shape

describe('a class or table parted by lines of dashes', () => {
  it('stays one name while its text has no line of dashes', () => {
    expect(sectionsOf(klass('Order'))).toBeUndefined()
    expect(sectionsOf(klass('Order\n- not a rule'))).toBeUndefined()
  })

  it('is left alone on a shape that is not a class or table', () => {
    const process = { ...libraryShape('process', 'a', box), text: 'a\n---\nb' } as Shape
    expect(sectionsOf(process)).toBeUndefined()
    const note = { ...box, id: 'n', type: 'note', color: '#ffffff', text: 'a\n---\nb' } as Shape
    expect(sectionsOf(note)).toBeUndefined()
  })

  it('sets the name in its band and a member to each row under a rule', () => {
    const split = sectionsOf(klass('Order\n---\n+ id: int\n+ total: number\n---\n+ pay()'))!
    const row = 16 * 1.35
    expect(split.rows.map((line) => [line.text, line.title])).toEqual([
      ['Order', true],
      ['+ id: int', false],
      ['+ total: number', false],
      ['+ pay()', false],
    ])
    // the band of an unparted class: a third of the box up to 32
    expect(split.rules[0]).toBe(32)
    expect(split.rows[0].y).toBeCloseTo((32 - row) / 2)
    expect(split.rows[1].y).toBeCloseTo(36)
    expect(split.rules[1]).toBeCloseTo(32 + 2 * row + 8)
    expect(split.rows[3].y).toBeCloseTo(split.rules[1] + 4)
  })

  it('grows the band with a name of several lines and keeps an empty section thin', () => {
    const split = sectionsOf(klass('\u00abinterface\u00bb\nShape\n-----\n---\n+ area()'))!
    const row = 16 * 1.35
    expect(split.rules[0]).toBeCloseTo(2 * row + 8)
    expect(split.rules[1]).toBeCloseTo(split.rules[0] + 8)
  })

  it('follows the text size', () => {
    const split = sectionsOf(klass('A\n---\nb\nc', { fontSize: 10 }))!
    expect(split.rows[2].y - split.rows[1].y).toBeCloseTo(13.5)
  })

  it('reads as left-aligned once it is parted', () => {
    expect(styleOf(klass('A')).align).toBe('center')
    expect(styleOf(klass('A\n---\nb')).align).toBe('left')
  })

  it('has no say in where its text stands once it is parted', () => {
    expect(styleScope(klass('A')).valign).toBe(true)
    expect(styleScope(klass('A\n---\nb')).valign).toBe(false)
  })

  it('is typed in a box that grows away from the side its lines are set from', () => {
    const long = 'A\n---\n' + 'm'.repeat(40)
    const at = (align?: 'left' | 'center' | 'right') => {
      const shape = klass(long, align ? { align } : {})
      return editorBox(shape, long)
    }
    expect(editorBox(klass('A\n---\nb'), 'A\n---\nb')).toMatchObject({ x: 0, width: 160 })
    const more = at().width - 160
    expect(more).toBeGreaterThan(0)
    expect(at().x).toBe(0)
    expect(at('right')).toMatchObject({ x: -more, width: 160 + more })
    expect(at('center')).toMatchObject({ x: -more / 2, width: 160 + more })
  })

  it('grows to hold its longest row and its last one, and is left alone when they fit', () => {
    const fits = klass('A\n---\nb')
    expect(fitSections(fits)).toBe(fits)
    const plain = klass('m'.repeat(60))
    expect(fitSections(plain)).toBe(plain)
    const rows = klass(
      ['A', '---', 'm'.repeat(40), ...Array.from({ length: 9 }, () => 'x')].join('\n'),
    )
    const grown = fitSections(rows)
    expect(grown.width).toBeGreaterThan(160)
    // the name's band grows with the box, and the rows are still all inside it
    expect(sectionsOf(grown)!.bottom).toBeLessThanOrEqual(grown.height)
    const short = klass('A\n---\nb\nc\nd', { height: 30 })
    const taller = fitSections(short)
    // whatever the box started as, the height found holds the rows laid out at that height
    for (const height of [1, 10, 40, 70, 95, 97, 200])
      for (const rows of [1, 3, 8, 30]) {
        const tried = klass(['A', '---', ...Array.from({ length: rows }, () => 'x')].join('\n'), {
          height,
        })
        const fitted = fitSections(tried)
        expect(sectionsOf(fitted)!.bottom).toBeLessThanOrEqual(fitted.height)
      }
    expect(sectionsOf(taller)!.bottom).toBeLessThanOrEqual(taller.height)
    expect(grown).toMatchObject({ x: 0, y: 0, text: rows.type === 'rectangle' ? rows.text : '' })
  })

  it('is placed from the shapes panel with text that shows its sections', () => {
    expect(sectionsOf(placedShape('umlClass', 'a', box))?.rules).toHaveLength(2)
    expect(sectionsOf(placedShape('entity', 'a', box))?.rules).toHaveLength(1)
    expect(placedShape('process', 'a', box)).toEqual(libraryShape('process', 'a', box))
  })

  it('goes to Visio as its name and sections without the dashes, each where it is written', () => {
    const shape = klass('Order\n---\n+ id: int\n+ total: int\n---\n+ pay()')
    const { pages } = boardToVisio(boardSchema.parse(onePage([shape], 'Classes')))
    expect(JSON.stringify(pages)).not.toContain('---')
    const [group] = pages[0].items as VsdxDrawShape[]
    expect(group.text).toBeUndefined()
    const [body, name, fields, methods] = group.children!
    expect(body.paths).toHaveLength(2)
    expect(name.text).toMatchObject({ value: 'Order', bold: true, align: 'center' })
    expect(fields.text).toMatchObject({
      value: '+ id: int\n+ total: int',
      bold: false,
      align: 'left',
    })
    expect(methods.text).toMatchObject({ value: '+ pay()', vertical: 'top' })
    // every section starts under the rule above it
    const rules = sectionsOf(shape)!.rules
    expect(fields.box.y - group.box.y).toBeGreaterThan(rules[0])
    expect(methods.box.y - group.box.y).toBeGreaterThan(rules[1])
  })
})
