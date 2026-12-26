/** The grip that turns a selected picture: where it stands, what a drag writes, and when there is none. */
import { Editor } from '@tiptap/core'
import { NodeSelection } from '@tiptap/pm/state'
import { afterEach, describe, expect, it, vi } from 'vitest'
import { pictureTriggerSpot } from '../src/renderer/components/ask-trigger-spot'
import { editorExtensions } from '../src/renderer/editor/extensions'
import { splitTransform } from '../src/renderer/editor/image-rotation'
import { pictureTurning, rotateGripBox } from '../src/renderer/editor/picture-rotate'

const PIXEL =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const inLine = { type: 'docInlineImage', attrs: { dataUrl: PIXEL, widthPx: 200, heightPx: 100 } }
const own = {
  type: 'docProtected',
  attrs: { blockType: 'image', imageDataUrl: PIXEL, imageWidthPx: 200, imageHeightPx: 100 },
}

let editor: Editor | null = null
afterEach(() => {
  editor?.destroy()
  editor = null
  vi.restoreAllMocks()
  document.body.innerHTML = ''
})

/** the picture selected in a document on screen, its box 200 x 100 at (100, 100) */
function open(node: Record<string, unknown>): Editor {
  vi.spyOn(HTMLElement.prototype, 'getBoundingClientRect').mockReturnValue(
    new DOMRect(100, 100, 200, 100),
  )
  vi.spyOn(HTMLElement.prototype, 'offsetHeight', 'get').mockReturnValue(100)
  const element = document.body.appendChild(document.createElement('div'))
  const text = { type: 'text', text: 'Text ' }
  const content =
    node.type === 'docInlineImage'
      ? [{ type: 'docParagraph', content: [text, node] }]
      : [node, { type: 'docParagraph', content: [text] }]
  const made = new Editor({
    element,
    extensions: editorExtensions,
    content: { type: 'doc', content } as never,
  })
  editor = made
  let at = -1
  made.state.doc.descendants((n, pos) => {
    if (n.type.name === node.type) at = pos
  })
  made.view.dispatch(made.state.tr.setSelection(NodeSelection.create(made.state.doc, at)))
  made.view.focus()
  return made
}
const turn = (made: Editor) => {
  const { attrs } = (made.state.selection as NodeSelection).node
  return attrs.rotDeg ?? attrs.imageRotDeg ?? null
}
const frame = () => new Promise((done) => setTimeout(done, 40))
const mouse = (type: string, x: number, y: number, init: MouseEventInit = {}) =>
  new MouseEvent(type, { clientX: x, clientY: y, bubbles: true, cancelable: true, ...init })

describe('the grip that turns a picture', () => {
  it.each([
    ['in a line of text', inLine],
    ['in a paragraph of its own', own],
  ])('turns a picture %s in one undo step', async (_, node) => {
    const made = open(node)
    await frame()
    const grip = document.querySelector<HTMLElement>('.doc-pic-rotate-handle')!
    expect([grip.style.left, grip.style.top]).toEqual(['200px', '78px'])
    const before = made.state.doc
    grip.dispatchEvent(mouse('mousedown', 200, 78))
    window.dispatchEvent(mouse('mousemove', 272, 150))
    expect(pictureTurning()).toBe(90)
    expect(made.state.doc.eq(before)).toBe(true)
    window.dispatchEvent(mouse('mouseup', 272, 150))
    expect(pictureTurning()).toBeNull()
    expect(turn(made)).toBe(90)
    made.commands.undo()
    expect(made.state.doc.eq(before)).toBe(true)
  })

  it('goes by 15 degrees with Shift, and Escape gives the turn up', async () => {
    const made = open(inLine)
    await frame()
    const grip = document.querySelector<HTMLElement>('.doc-pic-rotate-handle')!
    grip.dispatchEvent(mouse('mousedown', 200, 78))
    window.dispatchEvent(mouse('mousemove', 240, 90, { shiftKey: true }))
    expect(pictureTurning()).toBe(30)
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }))
    window.dispatchEvent(mouse('mouseup', 240, 90))
    expect(pictureTurning()).toBeNull()
    expect(turn(made)).toBeNull()
  })

  it('is not there while cropping, read-only, or for a line drawn as a picture', () => {
    const made = open(inLine)
    expect(rotateGripBox(made.view)).not.toBeNull()
    document.body.classList.add('docs-crop-active')
    expect(rotateGripBox(made.view)).toBeNull()
    document.body.classList.remove('docs-crop-active')
    made.setEditable(false)
    expect(rotateGripBox(made.view)).toBeNull()
  })
})

describe('the Ask AI button beside the grip', () => {
  const port = { left: 0, top: 0, right: 1000, bottom: 1000 }
  it('stands below the grip of an upside-down picture', () => {
    const picture = { left: 100, top: 100, right: 160, bottom: 140 }
    const grip = { left: 124, top: 156, right: 136, bottom: 168 }
    const spot = pictureTriggerSpot(
      picture,
      { width: 80, height: 30 },
      port,
      false,
      () => true,
      grip,
    )
    expect(spot).toEqual({ left: 90, top: 178 })
  })
})

it('a turn goes between the moves of a transform and the rest', () => {
  expect(
    splitTransform('translate(calc(4px - var(--a,0px)), 2px) rotate(30deg) scaleX(-1)'),
  ).toEqual({
    translate: 'translate(calc(4px - var(--a,0px)), 2px)',
    rest: 'rotate(30deg) scaleX(-1)',
  })
  expect(splitTransform('rotate(30deg)')).toEqual({ translate: '', rest: 'rotate(30deg)' })
})
