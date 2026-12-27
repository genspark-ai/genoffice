/** Enter closes the polygon being drawn, unless the key belongs to a dialog */
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import { DrawLayer } from '../src/renderer/DrawLayer'

let root: Root
let host: HTMLElement
const onCommit = vi.fn()

beforeEach(async () => {
  vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true)
  onCommit.mockClear()
  host = document.body.appendChild(document.createElement('div'))
  root = createRoot(host)
  await act(async () =>
    root.render(
      createElement(DrawLayer, {
        geom: { pw: 600, ph: 800, rot: 0 },
        scale: 1,
        pageWidth: 600,
        pageHeight: 800,
        drawings: [],
        savedNotes: [],
        activeNoteKey: null,
        tool: 'polygon',
        color: [0, 0, 0],
        strokeWidth: 2,
        selectedId: null,
        selectTitle: '',
        noteOpenTitle: '',
        onCommit,
        onNoteAt: () => {},
        onNoteOpen: () => {},
        onSelect: () => {},
      }),
    ),
  )
  const layer = host.querySelector('svg')!
  layer.setPointerCapture = () => {}
  for (const [clientX, clientY] of [
    [100, 100],
    [300, 100],
    [300, 300],
  ])
    await act(async () => {
      layer.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true, clientX, clientY }))
    })
})

afterEach(async () => {
  await act(async () => root.unmount())
  host.remove()
  vi.unstubAllGlobals()
})

const enter = (prevented = false) =>
  act(async () => {
    const event = new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true })
    if (prevented) event.preventDefault()
    document.body.dispatchEvent(event)
  })

it('waits while a dialog is open, and for the Enter that closed one', async () => {
  const dialog = document.body.appendChild(document.createElement('div'))
  dialog.setAttribute('aria-modal', 'true')
  await enter()
  dialog.remove()
  await enter(true)
  expect(onCommit).not.toHaveBeenCalled()
  await enter()
  expect(onCommit).toHaveBeenCalledTimes(1)
  expect(onCommit.mock.calls[0]![0].vertices).toHaveLength(3)
})
