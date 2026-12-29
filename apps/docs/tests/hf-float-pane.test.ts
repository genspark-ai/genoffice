// @vitest-environment jsdom
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { installHfFloatEdit, type HfFloatPick } from '../src/renderer/editor/hf-float-edit'

const frame = () => new Promise((r) => requestAnimationFrame(() => setTimeout(r, 0)))

function strip(kind: 'header' | 'footer' = 'header') {
  const root = document.createElement('div')
  const pic = document.createElement('img')
  pic.className = 'page-hf-float-img'
  Object.assign(pic.dataset, {
    hfKind: kind,
    hfDrawing: '2',
    hfSection: '0',
    hfVariant: 'default',
    hfPageIdx: '0',
    pageX: '100',
    pageY: '20',
    boxW: '80',
    boxH: '40',
  })
  pic.getBoundingClientRect = () => new DOMRect(100, 20, 80, 40)
  root.append(pic)
  document.body.append(root)
  return { root, pic }
}

describe('a floating header picture and the Format Picture pane', () => {
  let editing = true
  let picks: (HfFloatPick | null)[]
  let onDoubleClick: ReturnType<typeof vi.fn<() => void>>
  let dispose: () => void
  let pic: HTMLElement
  let commit: ReturnType<typeof vi.fn<(target: unknown, edit: unknown) => boolean>>

  const press = (type: string, detail = 1, x = 120, y = 30) =>
    pic.dispatchEvent(
      new MouseEvent(type, { bubbles: true, cancelable: true, detail, clientX: x, clientY: y }),
    )
  const doubleClick = (x = 120, y = 30) => {
    for (const detail of [1, 2]) {
      press('mousedown', detail, x, y)
      press('mouseup', detail, x, y)
    }
    press('dblclick', 2, x, y)
  }

  beforeEach(() => {
    editing = true
    picks = []
    onDoubleClick = vi.fn<() => void>()
    commit = vi.fn<(target: unknown, edit: unknown) => boolean>(() => true)
    const made = strip()
    pic = made.pic
    dispose = installHfFloatEdit({
      root: made.root,
      editing: () => editing,
      editable: () => true,
      open: () => {
        editing = true
      },
      commit,
      onSelection: (pick) => picks.push(pick),
      onDoubleClick,
    })
  })
  afterEach(() => {
    dispose()
    document.body.replaceChildren()
  })

  it('tells the selected picture and its box once, and that it is let go', async () => {
    press('mousedown')
    press('mouseup')
    await frame()
    await frame()
    expect(picks).toEqual([
      {
        target: { kind: 'header', section: 0, variant: 'default', pageIdx: 0, drawing: 2 },
        box: { posXPx: 100, posYPx: 20, widthPx: 80, heightPx: 40 },
      },
    ])
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape' }))
    await frame()
    expect(picks.at(-1)).toBeNull()
  })

  it.each([
    [false, { widthPx: 80 + 20, heightPx: 40 }],
    // Option (Ctrl off a Mac): both sides move, the centre stays
    [true, { widthPx: 80 + 40, heightPx: 40, posXPx: 100 - 20 }],
  ])('a side handle sizes it, about its centre: %s', async (held, edit) => {
    press('mousedown')
    press('mouseup')
    await frame()
    await frame()
    const keys = { altKey: held, ctrlKey: held, bubbles: true, cancelable: true }
    const handle = document.querySelector('.img-resize-handle-e')!
    handle.dispatchEvent(new MouseEvent('mousedown', { ...keys, clientX: 180, clientY: 40 }))
    window.dispatchEvent(new MouseEvent('mousemove', { ...keys, clientX: 200, clientY: 40 }))
    window.dispatchEvent(new MouseEvent('mouseup', { ...keys, clientX: 200, clientY: 40 }))
    expect(commit.mock.calls.map((c) => c[1])).toEqual([edit])
  })

  it('opens the pane by a double-click in header editing', () => {
    doubleClick()
    expect(onDoubleClick).toHaveBeenCalledTimes(1)
    doubleClick(300, 300)
    expect(onDoubleClick).toHaveBeenCalledTimes(1)
  })

  it('opens the header first when it is closed', () => {
    editing = false
    doubleClick()
    expect(editing).toBe(true)
    expect(onDoubleClick).not.toHaveBeenCalled()
    doubleClick()
    expect(onDoubleClick).toHaveBeenCalledTimes(1)
  })

  it('keeps the picture selected when Escape drops a value typed in the pane', async () => {
    press('mousedown')
    press('mouseup')
    await frame()
    const pane = document.createElement('aside')
    pane.className = 'picture-format-pane'
    const field = pane.appendChild(document.createElement('input'))
    document.body.append(pane)
    field.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    await frame()
    expect(picks).toHaveLength(1)
  })
})

describe('a floating picture of a footer in the editing of its footer', () => {
  let picks: (HfFloatPick | null)[]
  let onDoubleClick: ReturnType<typeof vi.fn<() => void>>
  let commit: ReturnType<typeof vi.fn<(target: unknown, edit: unknown) => boolean>>
  let dispose: () => void
  let root: HTMLElement
  let pic: HTMLElement

  const mouse = (el: EventTarget, type: string, x: number, y: number, detail = 1) =>
    el.dispatchEvent(
      new MouseEvent(type, { bubbles: true, cancelable: true, detail, clientX: x, clientY: y }),
    )
  const select = async () => {
    mouse(pic, 'mousedown', 120, 30)
    mouse(window, 'mouseup', 120, 30)
    await frame()
    await frame()
  }

  beforeEach(() => {
    picks = []
    onDoubleClick = vi.fn<() => void>()
    commit = vi.fn<(target: unknown, edit: unknown) => boolean>(() => true)
    const made = strip('footer')
    root = made.root
    pic = made.pic
    dispose = installHfFloatEdit({
      root,
      editing: () => true,
      editable: () => true,
      open: () => {},
      commit,
      onSelection: (pick) => picks.push(pick),
      onDoubleClick,
    })
  })
  afterEach(() => {
    dispose()
    document.body.replaceChildren()
  })

  it('is selected with a frame that shows no handles', async () => {
    await select()
    expect(picks).toEqual([
      {
        target: {
          kind: 'footer',
          section: 0,
          variant: 'default',
          pageIdx: 0,
          drawing: 2,
          fixed: true,
        },
        box: { posXPx: 100, posYPx: 20, widthPx: 80, heightPx: 40 },
      },
    ])
    const box = document.querySelector<HTMLElement>('.hf-float-frame')!
    expect(box.hidden).toBe(false)
    // styles.css takes the handles off a frame of this class (hf-editing-floats-css)
    expect(box.classList.contains('hf-float-frame-fixed')).toBe(true)
  })

  it('is not moved by a drag, sized by a handle or shown as one that moves', async () => {
    mouse(pic, 'mousedown', 120, 30)
    mouse(window, 'mousemove', 160, 60)
    mouse(window, 'mouseup', 160, 60)
    await frame()
    await frame()
    expect(pic.style.translate).toBe('')
    const handle = document.querySelector('.hf-float-frame .img-resize-handle-e')!
    mouse(handle, 'mousedown', 180, 40)
    mouse(window, 'mousemove', 220, 40)
    mouse(window, 'mouseup', 220, 40)
    expect(pic.style.width).toBe('')
    expect(commit).not.toHaveBeenCalled()
    mouse(pic, 'mousemove', 120, 30)
    expect(root.classList.contains('hf-float-hover')).toBe(false)
    // still selected: what Insert Link links
    expect(picks.at(-1)?.target).toMatchObject({ kind: 'footer', drawing: 2, fixed: true })
  })

  it('one of a header keeps its handles and its move', async () => {
    dispose()
    document.body.replaceChildren()
    const made = strip('header')
    dispose = installHfFloatEdit({
      root: made.root,
      editing: () => true,
      editable: () => true,
      open: () => {},
      commit,
      onSelection: (pick) => picks.push(pick),
      onDoubleClick,
    })
    mouse(made.pic, 'mousedown', 120, 30)
    mouse(window, 'mousemove', 160, 60)
    mouse(window, 'mouseup', 160, 60)
    await frame()
    await frame()
    expect(commit.mock.calls.map((c) => c[1])).toEqual([
      { widthPx: 80, heightPx: 40, posXPx: 140, posYPx: 50 },
    ])
    const box = document.querySelector<HTMLElement>('.hf-float-frame')!
    expect(box.classList.contains('hf-float-frame-fixed')).toBe(false)
    made.pic.dispatchEvent(
      new MouseEvent('mousemove', { bubbles: true, clientX: 150, clientY: 50 }),
    )
    expect(made.root.classList.contains('hf-float-hover')).toBe(true)
  })
})
