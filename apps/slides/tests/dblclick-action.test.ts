import type { RenderNode } from '@genoffice/pptx-render'
import { describe, expect, it } from 'vitest'
import {
  dblClickActionFor,
  viewablePicture,
  type DblClickContext,
} from '../src/renderer/dblclick-action'

const node = (n: object) => n as unknown as RenderNode
const topLevel: DblClickContext = {
  editable: false,
  insideGroup: false,
  canEnterGroup: true,
  canPlayMedia: true,
}

describe('slides double-click action', () => {
  it('keeps the existing edit gestures ahead of the tab switch', () => {
    expect(dblClickActionFor(node({ type: 'shape' }), { ...topLevel, editable: true })).toEqual({
      kind: 'editText',
    })
    expect(dblClickActionFor(node({ type: 'group', children: [] }), topLevel)).toEqual({
      kind: 'enterGroup',
    })
    expect(dblClickActionFor(node({ type: 'table' }), { ...topLevel, hitCell: true })).toEqual({
      kind: 'editCell',
    })
    expect(dblClickActionFor(node({ type: 'picture', media: 'audio' }), topLevel)).toEqual({
      kind: 'playMedia',
    })
  })

  it('opens the object tools tab for pictures, charts and connectors', () => {
    expect(dblClickActionFor(node({ type: 'picture' }), topLevel)).toEqual({
      kind: 'openTab',
      tab: 'pictureFormat',
      formatPane: true,
    })
    expect(dblClickActionFor(node({ type: 'chart' }), topLevel)).toEqual({
      kind: 'openTab',
      tab: 'chartDesign',
    })
    expect(dblClickActionFor(node({ type: 'shape', line: {} }), topLevel)).toEqual({
      kind: 'openTab',
      tab: 'shapeFormat',
    })
  })

  it('opens the Format pane with the tab for a plain picture only', () => {
    const inGroup = { ...topLevel, insideGroup: true }
    expect(dblClickActionFor(node({ type: 'picture' }), inGroup)).toEqual({
      kind: 'openTab',
      tab: 'pictureFormat',
      formatPane: true,
    })
    // a media frame or embedded object that cannot run here, and a 3D model, only get the tab
    expect(
      dblClickActionFor(node({ type: 'picture', media: 'video' }), {
        ...topLevel,
        canPlayMedia: false,
      }),
    ).toEqual({ kind: 'openTab', tab: 'pictureFormat' })
    expect(dblClickActionFor(node({ type: 'picture', ole: {} }), topLevel)).toEqual({
      kind: 'openTab',
      tab: 'shapeFormat',
    })
    expect(dblClickActionFor(node({ type: 'picture', model3d: {} }), topLevel)).toEqual({
      kind: 'openTab',
      tab: 'model3dFormat',
    })
  })

  it('treats a shape filled with a picture as a picture until it holds text', () => {
    const fill = { kind: 'image' }
    const editable = { ...topLevel, editable: true }
    const pane = { kind: 'openTab', tab: 'shapeFormat', formatPane: true }
    expect(dblClickActionFor(node({ type: 'shape', fill }), editable)).toEqual(pane)
    expect(
      dblClickActionFor(node({ type: 'shape', fill }), { ...editable, insideGroup: true }),
    ).toEqual(pane)
    const text = { lines: [{ runs: [{ text: 'Caption' }] }] }
    expect(dblClickActionFor(node({ type: 'shape', fill, text }), editable)).toEqual({
      kind: 'editText',
    })
    expect(dblClickActionFor(node({ type: 'shape', fill: { kind: 'solid' } }), editable)).toEqual({
      kind: 'editText',
    })
  })

  it('opens Table Design when the double-click misses every cell', () => {
    expect(dblClickActionFor(node({ type: 'table' }), { ...topLevel, hitCell: false })).toEqual({
      kind: 'openTab',
      tab: 'tableDesign',
    })
  })

  it('falls back to the tab when the gesture is unavailable', () => {
    expect(
      dblClickActionFor(node({ type: 'group', children: [] }), {
        ...topLevel,
        canEnterGroup: false,
      }),
    ).toEqual({ kind: 'openTab', tab: 'shapeFormat' })
    expect(
      dblClickActionFor(node({ type: 'picture', media: 'video' }), {
        ...topLevel,
        canPlayMedia: false,
      }),
    ).toEqual({ kind: 'openTab', tab: 'pictureFormat' })
  })

  it('opens an embedded object on the slide and as a member of an entered group alike', () => {
    const object = node({ type: 'picture', ole: true })
    for (const insideGroup of [false, true]) {
      const ctx = { ...topLevel, insideGroup, canOpenObject: true }
      expect(dblClickActionFor(object, ctx)).toEqual({ kind: 'openObject' })
      expect(dblClickActionFor(object, { ...ctx, canOpenObject: false })).toEqual({
        kind: 'openTab',
        tab: 'shapeFormat',
      })
    }
  })

  it('inside an entered group text editing, a group among the members, media and the tab remain', () => {
    const inGroup = { ...topLevel, insideGroup: true }
    expect(dblClickActionFor(node({ type: 'group', children: [] }), inGroup)).toEqual({
      kind: 'enterGroup',
    })
    expect(
      dblClickActionFor(node({ type: 'group', children: [] }), {
        ...inGroup,
        canEnterGroup: false,
      }),
    ).toEqual({ kind: 'openTab', tab: 'shapeFormat' })
    expect(dblClickActionFor(node({ type: 'table' }), { ...inGroup, hitCell: true })).toEqual({
      kind: 'openTab',
      tab: 'tableDesign',
    })
    expect(dblClickActionFor(node({ type: 'picture', media: 'video' }), inGroup)).toEqual({
      kind: 'playMedia',
    })
  })

  it('opens the chart tools for a chart that is a member of a group, not the 3D tools for a model', () => {
    const inGroup = { ...topLevel, insideGroup: true }
    expect(dblClickActionFor(node({ type: 'chart' }), inGroup)).toEqual({
      kind: 'openTab',
      tab: 'chartDesign',
    })
    const model = node({ type: 'picture', model3d: { ax: 0, ay: 0, az: 0 } })
    expect(dblClickActionFor(model, inGroup)).toBeNull()
    expect(dblClickActionFor(model, topLevel)).toEqual({ kind: 'openTab', tab: 'model3dFormat' })
  })

  it('does nothing for nodes without a contextual tab', () => {
    expect(dblClickActionFor(node({ type: 'placeholder-chip' }), topLevel)).toBeNull()
  })
})

describe('pictures the viewer can show', () => {
  it('takes a picture with image data, not a media poster frame or an empty picture', () => {
    const dataUrl = 'data:image/png;base64,AAAA'
    expect(viewablePicture(node({ type: 'picture', sourceId: 'p1', dataUrl }))).toEqual({
      sourceId: 'p1',
      dataUrl,
    })
    expect(
      viewablePicture(node({ type: 'picture', sourceId: 'v1', dataUrl, media: 'video' })),
    ).toBeNull()
    expect(viewablePicture(node({ type: 'picture', sourceId: 'p2' }))).toBeNull()
    expect(viewablePicture(node({ type: 'shape', sourceId: 's1', dataUrl }))).toBeNull()
    expect(viewablePicture(undefined)).toBeNull()
  })
})
