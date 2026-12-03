import { describe, expect, it } from 'vitest'
import type { RenderNode } from '@genoffice/pptx-render'
import { convertSource, isSmartArtLayout } from '../src/renderer/smartart-convert'
import { CONVERT_SMARTART, SMARTART_GALLERY } from '../src/renderer/insert-presets'
import { en as ribbonEn } from '../src/renderer/i18n/ribbon/en'

const shape = (id: string, extra: object = {}) =>
  ({ type: 'shape', sourceId: id, ...extra }) as unknown as RenderNode
const words = { text: { lines: [{ runs: [{ text: 'a' }] }] } }
const nodes: Record<string, { node: RenderNode; groupId?: string }> = {
  a: { node: shape('a', words) },
  blank: { node: shape('blank', { text: { lines: [{ runs: [{ text: ' ' }] }] } }) },
  bare: { node: shape('bare') },
  line: { node: shape('line', { ...words, line: { points: [0, 0, 1, 1] } }) },
  locked: { node: shape('locked', { ...words, locked: true }) },
  pic: { node: { type: 'picture', sourceId: 'pic' } as unknown as RenderNode },
  inner: { node: shape('inner', words), groupId: 'g' },
  g: { node: { type: 'group', sourceId: 'g', children: [] } as unknown as RenderNode },
}
const sel = (selectedIds: string[], extra: object = {}) => ({
  selectedIds,
  findNodeCtx: (id: string) => nodes[id] ?? null,
  editing: null,
  masterItems: null,
  ...extra,
})

describe('Convert to SmartArt', () => {
  it('takes the one selected top-level shape that holds text', () => {
    expect(convertSource(sel(['a']))).toBe('a')
    for (const id of ['blank', 'bare', 'line', 'locked', 'pic', 'inner', 'g']) {
      expect(convertSource(sel([id])), id).toBeNull()
    }
    expect(convertSource(sel(['a', 'bare']))).toBeNull()
    expect(convertSource(sel([]))).toBeNull()
  })

  it('takes the shape being typed in, before its text is committed', () => {
    expect(convertSource(sel([], { editing: { sourceId: 'bare' } }))).toBe('bare')
    expect(convertSource(sel(['a'], { editing: { sourceId: 'inner', groupId: 'g' } }))).toBeNull()
  })

  it('is off in the master view', () => {
    expect(convertSource(sel(['a'], { masterItems: [] }))).toBeNull()
  })

  it('offers the layouts in the order of the SmartArt categories', () => {
    expect(SMARTART_GALLERY.map((def) => def.layout)).toEqual([
      'list',
      'horizontalBulletList',
      'bendingPictureAccentList',
      'continuousPictureList',
      'verticalPictureAccentList',
      'verticalBlockList',
      'verticalChevronList',
      'pyramidList',
      'targetList',
      'hierarchyList',
      'process',
      'continuousBlockProcess',
      'basicTimeline',
      'chevronList',
      'cycle',
      'hierarchy',
      'radialList',
      'basicTarget',
      'venn',
      'matrix',
      'pyramid',
    ])
    expect(isSmartArtLayout('venn')).toBe(true)
    expect(isSmartArtLayout('spiral')).toBe(false)
  })

  it("lists the layouts of PowerPoint's gallery it can build, under its names and in its order", () => {
    expect(
      CONVERT_SMARTART.map((def) => [def.layout, (ribbonEn as Record<string, string>)[def.key]]),
    ).toEqual([
      ['list', 'Vertical Bullet List'],
      ['verticalBlockList', 'Vertical Block List'],
      ['verticalPictureAccentList', 'Vertical Picture Accent List'],
      ['targetList', 'Target List'],
      ['horizontalBulletList', 'Horizontal Bullet List'],
      ['hierarchy', 'Organization Chart'],
      ['hierarchyList', 'Hierarchy List'],
      ['continuousPictureList', 'Continuous Picture List'],
      ['radialList', 'Radial List'],
      ['cycle', 'Basic Cycle'],
      ['verticalChevronList', 'Vertical Chevron List'],
      ['chevronList', 'Chevron List'],
      ['continuousBlockProcess', 'Continuous Block Process'],
      ['basicTimeline', 'Basic Timeline'],
      ['process', 'Basic Process'],
      ['bendingPictureAccentList', 'Bending Picture Accent List'],
      ['pyramidList', 'Pyramid List'],
      ['matrix', 'Basic Matrix'],
      ['venn', 'Basic Venn'],
      ['basicTarget', 'Basic Target'],
    ])
    // every layout of PowerPoint's Convert to SmartArt gallery
    expect(CONVERT_SMARTART).toHaveLength(20)
    expect(CONVERT_SMARTART.every((def) => isSmartArtLayout(def.layout))).toBe(true)
    // Basic Pyramid is not in PowerPoint's gallery: off the list, still a layout the command and
    // Insert > SmartArt take
    expect(CONVERT_SMARTART.some((def) => def.layout === 'pyramid')).toBe(false)
    expect(isSmartArtLayout('pyramid')).toBe(true)
    expect(SMARTART_GALLERY.some((def) => def.layout === 'pyramid')).toBe(true)
  })
})
