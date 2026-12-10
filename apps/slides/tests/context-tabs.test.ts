import type { RenderNode } from '@genoffice/pptx-render'
import { describe, expect, it } from 'vitest'
import {
  autoContextTabForElement,
  contextElementTypeForNode,
  contextElementTypeForNodes,
  contextTabForElement,
  contextTabsForElement,
  contextualTabFor,
} from '../src/renderer/components/context-tabs'

describe('slides contextual ribbon tabs', () => {
  it('maps every selection type to its dedicated contextual tab', () => {
    expect(contextTabForElement('picture')).toBe('pictureFormat')
    expect(contextTabForElement('shape')).toBe('shapeFormat')
    expect(contextTabForElement('textShape')).toBe('shapeFormat')
    expect(contextTabForElement('table')).toBe('tableDesign')
    expect(contextTabForElement('chart')).toBe('chartDesign')
    expect(contextTabForElement('model3d')).toBe('model3dFormat')
  })

  it('keeps picture-format for mixed selections so outline stays available', () => {
    expect(contextTabForElement('mixed')).toBe('pictureFormat')
  })

  it('distinguishes text-bearing shapes and groups from ordinary shapes', () => {
    const visibleText = {
      lines: [{ runs: [{ text: 'Title' }] }],
    }
    const textShape = { type: 'shape', text: visibleText } as unknown as RenderNode
    const emptyTextShape = { type: 'shape', text: { lines: [] } } as unknown as RenderNode
    const plainText = { type: 'text', text: visibleText } as unknown as RenderNode
    const textGroup = { type: 'group', children: [plainText] } as unknown as RenderNode

    expect(contextElementTypeForNode(textShape)).toBe('textShape')
    expect(contextElementTypeForNode(emptyTextShape)).toBe('shape')
    expect(contextElementTypeForNode(textGroup)).toBe('textShape')
  })

  it('a multiple selection of shapes and groups gets the shape tools; a picture makes it mixed', () => {
    const text = { lines: [{ runs: [{ text: 'Title' }] }] }
    const shape = { type: 'shape', text: { lines: [] } } as unknown as RenderNode
    const worded = { type: 'text', text } as unknown as RenderNode
    const group = { type: 'group', children: [shape] } as unknown as RenderNode
    const wordedGroup = { type: 'group', children: [worded] } as unknown as RenderNode
    const picture = { type: 'picture' } as unknown as RenderNode
    const table = { type: 'table' } as unknown as RenderNode
    expect(contextElementTypeForNodes([shape, shape])).toBe('shape')
    expect(contextElementTypeForNodes([shape, worded])).toBe('textShape')
    expect(contextElementTypeForNodes([shape, group])).toBe('shape')
    expect(contextElementTypeForNodes([shape, wordedGroup])).toBe('textShape')
    expect(contextElementTypeForNodes([shape, picture])).toBe('mixed')
    expect(contextElementTypeForNodes([group, picture])).toBe('mixed')
    expect(contextElementTypeForNodes([picture, picture])).toBe('pictures')
    expect(contextTabsForElement('mixed')).toEqual(['shapeFormat', 'pictureFormat'])
    expect(contextTabsForElement('pictures')).toEqual(['pictureFormat'])
    expect(contextElementTypeForNodes([shape, table])).toBeNull()
    expect(contextElementTypeForNodes([shape, undefined])).toBeNull()
    expect(contextElementTypeForNodes([shape])).toBeNull()
  })

  it('a text box is a shape: it gets Shape Format, a fill and an outline', () => {
    const textBox = {
      type: 'text',
      text: { lines: [{ runs: [{ text: 'Body' }] }] },
    } as unknown as RenderNode
    const emptyTextBox = { type: 'text', text: { lines: [] } } as unknown as RenderNode
    expect(contextElementTypeForNode(textBox)).toBe('textShape')
    expect(contextElementTypeForNode(emptyTextBox)).toBe('shape')
    expect(contextualTabFor(textBox)).toBe('shapeFormat')
  })

  it('an OLE preview is a shape (PowerPoint shows Shape Format for embedded objects)', () => {
    const plain = { type: 'picture' } as unknown as RenderNode
    const ole = { type: 'picture', ole: true } as unknown as RenderNode
    expect(contextElementTypeForNode(plain)).toBe('picture')
    expect(contextElementTypeForNode(ole)).toBe('shape')
    expect(contextualTabFor(ole)).toBe('shapeFormat')
  })

  it('auto-switches for dedicated object tools but only reveals the shape tab', () => {
    expect(autoContextTabForElement('picture')).toBe('pictureFormat')
    expect(autoContextTabForElement('mixed')).toBe('pictureFormat')
    expect(autoContextTabForElement('table')).toBe('tableDesign')
    expect(autoContextTabForElement('chart')).toBe('chartDesign')
    expect(autoContextTabForElement('model3d')).toBe('model3dFormat')
    expect(autoContextTabForElement('shape')).toBeNull()
    expect(autoContextTabForElement('textShape')).toBeNull()
    expect(autoContextTabForElement(null)).toBeNull()
  })

  it('does not expose a contextual tab without a supported selection', () => {
    expect(contextTabForElement(null)).toBeNull()
  })

  it('maps a node straight to the tab a double-click opens', () => {
    const node = (n: object) => n as unknown as RenderNode
    expect(contextualTabFor(node({ type: 'picture' }))).toBe('pictureFormat')
    expect(contextualTabFor(node({ type: 'picture', media: 'video' }))).toBe('pictureFormat')
    expect(contextualTabFor(node({ type: 'picture', model3d: { ax: 0, ay: 0, az: 0 } }))).toBe(
      'model3dFormat',
    )
    expect(contextualTabFor(node({ type: 'chart' }))).toBe('chartDesign')
    expect(contextualTabFor(node({ type: 'table' }))).toBe('tableDesign')
    expect(contextualTabFor(node({ type: 'shape', line: {} }))).toBe('shapeFormat')
    expect(contextualTabFor(node({ type: 'group', children: [] }))).toBe('shapeFormat')
    expect(contextualTabFor(node({ type: 'placeholder-chip' }))).toBeNull()
  })

  it('offers Table Design and Table Layout for a table, one tab for anything else', () => {
    expect(contextTabsForElement('table')).toEqual(['tableDesign', 'tableLayout'])
    expect(contextTabsForElement('picture')).toEqual(['pictureFormat'])
    expect(contextTabsForElement('textShape')).toEqual(['shapeFormat'])
    expect(contextTabsForElement(null)).toEqual([])
  })
})
