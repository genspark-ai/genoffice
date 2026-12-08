import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { openPptx, type PassthroughElement } from '@genoffice/pptx-engine'
import { buildRenderSlide, type GroupRenderNode } from '@genoffice/pptx-render'
import { foreignDiagramDeck } from '../../../packages/pptx-engine/tests/dgm-foreign-fixture'
vi.mock('react-konva', () => {
  const stub = () => null
  const names =
    'Arc Arrow Circle Ellipse Group Image Layer Line Path Rect Shape Stage Text Transformer'
  return Object.fromEntries(names.split(' ').map((name) => [name, stub]))
})

import { zh } from '../src/renderer/i18n/ribbon/zh'
import { RibbonSmartArtTab } from '../src/renderer/components/RibbonSmartArtTab'
import { SmartArtTextPane } from '../src/renderer/components/SmartArtTextPane'
import { dblClickActionFor } from '../src/renderer/dblclick-action'
import {
  canRelayDiagram,
  canSmartArtAction,
  diagramOf,
  galleryLayoutOf,
  type DiagramNode,
} from '../src/renderer/smartart-design'
import type { SmartArtEdit } from '../src/shared/ipc'

async function rendered(officeName: string): Promise<DiagramNode> {
  const opened = await openPptx(
    await foreignDiagramDeck('verticalBulletList', ['One', 'Two', 'Three'], { officeName }),
  )
  const { deck } = opened
  const slide = buildRenderSlide(deck.slides[0]!, deck.size, { fitWidthPx: 1280 })
  const id = (deck.slides[0]!.elements.find((e) => e.type === 'passthrough') as PassthroughElement)
    .id
  return diagramOf(slide.nodes.find((n) => n.sourceId === id) as GroupRenderNode)!
}

describe("another application's diagram on the canvas", () => {
  it('in a layout this app has it is a diagram like its own, picked by the shapes the file drew', async () => {
    const node = await rendered('vList2')
    expect(node.smartArt.textOnly).toBeUndefined()
    expect(galleryLayoutOf(node)).toBe('list')
    expect(node.smartArt.nodes.map((n) => n.path)).toEqual([[0], [1], [2]])
    expect(canRelayDiagram(node)).toBe(true)
    expect(canSmartArtAction(node, null, 'addAfter')).toBe(true)
    expect(canSmartArtAction(node, { sourceId: node.sourceId, path: [1] }, 'demote')).toBe(true)
    expect(dblClickActionFor(node, { canEditSmartArt: true } as never)).toEqual({
      kind: 'editSmartArt',
    })
  })

  it('in any other layout it has its text and nothing of its structure', async () => {
    const node = await rendered('radial9')
    expect(node.smartArt).toMatchObject({ layout: '', textOnly: true, nodes: [] })
    expect(node.smartArt.items.map((i) => i.text)).toEqual(['One', 'Two', 'Three'])
    expect(canRelayDiagram(node)).toBe(false)
    const pick = { sourceId: node.sourceId, path: [1] }
    for (const action of [
      'addAfter',
      'addBefore',
      'addBullet',
      'promote',
      'demote',
      'moveBefore',
      'moveAfter',
      'delete',
    ] as const)
      expect(canSmartArtAction(node, pick, action), action).toBe(false)
    expect(canSmartArtAction(node, pick, 'setText')).toBe(true)
  })
})

describe("the SmartArt Design tab and the Text Pane for another application's layout", () => {
  let host: HTMLDivElement
  let root: Root
  beforeEach(() => {
    ;(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true
    host = document.createElement('div')
    document.body.append(host)
    root = createRoot(host)
  })
  afterEach(() => {
    act(() => root.unmount())
    host.remove()
  })
  const tab = (node: DiagramNode) =>
    act(() =>
      root.render(
        createElement(RibbonSmartArtTab, {
          node,
          pick: null,
          paneOpen: false,
          accents: ['111111', '222222', '333333', '444444', '555555', '666666'],
          onCommand: () => {},
          insertDrop: null,
          setInsertDrop: () => {},
          closePanels: () => {},
        }),
      ),
    )
  const off = (selector: string): boolean[] =>
    [...host.querySelectorAll<HTMLButtonElement>(selector)].map((b) => b.disabled)

  it('the tab is there with what cannot work greyed: Text Pane and Convert stay', async () => {
    tab(await rendered('radial9'))
    expect(off('[data-smartart="saAddShape"]')).toEqual([true])
    expect(off('[data-smartart="smartart-add-bullet"]')).toEqual([true])
    expect(off('[data-smartart="smartart-promote"]')).toEqual([true])
    expect(off('[data-smartart="smartart-move-after"]')).toEqual([true])
    expect(off('[data-smartart-layout]').every(Boolean)).toBe(true)
    expect(off('[data-smartart="saLayouts"]')).toEqual([true])
    expect(off('[data-smartart="saColors"]')).toEqual([true])
    expect(off('[data-smartart="smartart-reset"]')).toEqual([true])
    expect(off('[data-smartart="smartart-text-pane"]')).toEqual([false])
    expect(off('[data-smartart="saConvert"]')).toEqual([false])
    // PowerPoint offers Right to Left on every layout
    expect(off('[data-smartart="smartart-right-to-left"]')).toEqual([false])
  })

  it('a layout this app has leaves the tab as for its own diagrams', async () => {
    tab(await rendered('vList2'))
    expect(off('[data-smartart="saAddShape"]')).toEqual([false])
    expect(off('[data-smartart-layout]').some(Boolean)).toBe(false)
    expect(off('[data-smartart="saColors"]')).toEqual([false])
    expect(off('[data-smartart="smartart-reset"]')).toEqual([false])
  })

  it('Right to Left is on for a layout that is the same both ways, and Layout is for a box picked in an Organization Chart', async () => {
    const list = await rendered('vList2')
    const sent: Array<[string, string | undefined]> = []
    const open = (node: DiagramNode, path: number[] | null, drop: 'saBranch' | null = null) =>
      act(() =>
        root.render(
          createElement(RibbonSmartArtTab, {
            node,
            pick: path && { sourceId: node.sourceId, path },
            paneOpen: false,
            accents: ['111111', '222222', '333333', '444444', '555555', '666666'],
            onCommand: (id: string, payload?: string) => sent.push([id, payload]),
            insertDrop: drop,
            setInsertDrop: () => {},
            closePanels: () => {},
          } as never),
        ),
      )
    open(list, null)
    expect(off('[data-smartart="smartart-right-to-left"]')).toEqual([false])
    // PowerPoint shows Layout on every diagram, greyed where it is no Organization Chart
    expect(off('[data-smartart="saBranch"]')).toEqual([true])
    open(list, [0])
    expect(off('[data-smartart="saBranch"]')).toEqual([true])
    const chart = { ...list, smartArt: { ...list.smartArt, layout: 'organizationChart' } }
    open(chart, null)
    expect(off('[data-smartart="saBranch"]')).toEqual([true])
    open(chart, [2], 'saBranch')
    expect(off('[data-smartart="saBranch"]')).toEqual([false])
    const entries = [...host.querySelectorAll<HTMLButtonElement>('[data-smartart-branch]')]
    expect(entries.map((b) => b.dataset.smartartBranch)).toEqual([
      'standard',
      'both',
      'leftHanging',
      'rightHanging',
    ])
    expect(entries.map((b) => b.textContent)).toEqual([
      zh.ribbonSmartArtBranchStandard,
      zh.ribbonSmartArtBranchBoth,
      zh.ribbonSmartArtBranchLeftHanging,
      zh.ribbonSmartArtBranchRightHanging,
    ])
    // none is ever shown checked
    for (const b of entries) {
      expect(b.className).not.toContain('active')
      expect(b.hasAttribute('aria-checked')).toBe(false)
    }
    act(() => entries[3]!.click())
    expect(sent).toEqual([['smartart-branch', 'rightHanging']])
  })

  it('Change Colors ends with Recolor Pictures in SmartArt Graphic: checked when on, greyed with no picture', async () => {
    const node = await rendered('vList2')
    const sent: string[] = []
    const open = (smartArt: Partial<DiagramNode['smartArt']>) =>
      act(() =>
        root.render(
          createElement(RibbonSmartArtTab, {
            node: { ...node, smartArt: { ...node.smartArt, ...smartArt } },
            pick: null,
            paneOpen: false,
            accents: ['111111', '222222', '333333', '444444', '555555', '666666'],
            onCommand: (id: string) => sent.push(id),
            insertDrop: 'saColors',
            setInsertDrop: () => {},
            closePanels: () => {},
          } as never),
        ),
      )
    const item = () => host.querySelector<HTMLButtonElement>('[data-smartart-recolor]')!
    open({})
    // the last entry of the drop-down, under the galleries
    expect(host.querySelector('.rb-sa-colors')!.lastElementChild).toBe(item())
    // (no locale is set here: the dictionary the keys are defined in)
    expect(item().textContent).toBe(zh.ribbonSmartArtRecolorPictures)
    expect(item().disabled).toBe(true)
    expect(item().getAttribute('aria-checked')).toBe('false')
    open({ slots: [{ path: [0], x: 0, y: 0, w: 9, h: 9, filled: true }] })
    expect(item().disabled).toBe(false)
    act(() => item().click())
    expect(sent).toEqual(['smartart-recolor-pictures'])
    open({ recolor: true })
    expect(item().disabled).toBe(false)
    expect(item().getAttribute('aria-checked')).toBe('true')
    expect(item().className).toContain('active')
  })

  it('the pane sends text and makes no item: Enter goes to the next line', async () => {
    const node = await rendered('radial9')
    const edit = vi.fn(async (_e: SmartArtEdit) => ({}))
    act(() =>
      root.render(
        createElement(SmartArtTextPane, {
          node,
          pick: null,
          frameRect: () => null,
          onPick: () => {},
          edit,
          focusRequest: null,
          onFocusHandled: () => {},
          queueKey: '0:d',
          onClose: () => {},
        }),
      ),
    )
    const inputs = [...host.querySelectorAll<HTMLInputElement>('.smartart-pane-line input')]
    expect(inputs.map((i) => i.value)).toEqual(['One', 'Two', 'Three'])
    inputs[0]!.focus()
    for (const key of ['Enter', 'Tab'])
      act(() => {
        inputs[0]!.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true }))
      })
    await act(async () => {
      await new Promise((r) => setTimeout(r, 20))
    })
    expect(edit).not.toHaveBeenCalled()
    expect(document.activeElement).toBe(inputs[1])
  })
})
