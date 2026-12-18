import { Schema } from '@tiptap/pm/model'
import { expect, it, vi } from 'vitest'
import {
  connectModelLayout,
  layoutAppearance,
  layoutInputRange,
} from '../src/renderer/model-layout-client'
import { reserveModelLayoutPort } from '../src/renderer/model-layout-port'
import type { ModelLayoutEnvironment } from '../src/renderer/model-layout-environment'
import {
  INITIAL_LAYOUT_BLOCKS,
  type LayoutRequest,
  type LayoutResponse,
  type WireLayout,
} from '../src/renderer/model-layout-protocol'

import { buildBlockPlan } from '../src/renderer/pagination-plan'

const schema = new Schema({
  nodes: {
    doc: { content: 'paragraph+' },
    paragraph: { content: 'text*', attrs: { invisibleMarker: { default: false } } },
    text: {},
  },
})
const para = (text: string) => schema.node('paragraph', null, schema.text(text))
const settings = {
  sections: [],
  geoms: [],
  hfHeights: [],
  endnotes: [],
  noteSeparatorHeight: 0,
  bottomOverhang: 0,
  cuts: {},
}

it('streams the complete initial input and only the modified ordinal interval on the next solve', async () => {
  const a = para('head'),
    b = para('middle'),
    c = para('tail')
  const marker = schema.node('paragraph', { invisibleMarker: true })
  const first = schema.node('doc', null, [a, b, marker, c]),
    next = schema.node('doc', null, [a, para('edited'), marker, c])
  expect(layoutInputRange(first, next)).toEqual({ from: 1, end: 2, remove: 1 })
  let worker: MessagePort | undefined
  const received: LayoutRequest[] = []
  const messages = vi.spyOn(window, 'postMessage').mockImplementation(((
    data: unknown,
    _origin: string,
    ports: Transferable[],
  ) => {
    if (
      typeof data !== 'object' ||
      data === null ||
      !('type' in data) ||
      data.type !== 'docs:connect-layout'
    )
      return
    worker = ports[0] as MessagePort
    const port = worker
    port.onmessage = ({ data }: MessageEvent<LayoutRequest>) => {
      received.push(data)
      if (data.type === 'solve')
        port.postMessage({
          type: 'layout',
          revision: data.revision,
          publication: 1,
          partial: false,
          layout: { blocks: [] } as unknown as WireLayout,
        } satisfies LayoutResponse)
    }
    port.start()
    port.postMessage({ type: 'ready' } satisfies LayoutResponse)
  }) as typeof window.postMessage)
  const client = connectModelLayout({
    environment: {} as ModelLayoutEnvironment,
    appearance: layoutAppearance(document.body, {}),
    fallback: {} as Parameters<typeof connectModelLayout>[0]['fallback'],
    mirrorMargins: false,
  })
  try {
    const published = vi.fn()
    for (const [revision, doc] of [first, next].entries()) {
      await client.paginate(
        {
          doc,
          marginTopPx: 0,
          plans: buildBlockPlan(doc, {
            paraEffective: () => undefined,
            additiveSpacing: false,
            autoSpacingPt: 0,
            showDeleted: false,
          }),
        },
        settings,
        revision,
        false,
        new AbortController().signal,
        published,
      )
    }
    expect(published).toHaveBeenCalledTimes(2)
    const begin = received.filter((m) => m.type === 'begin')
    expect(begin.map((m) => [m.from, m.remove])).toEqual([
      [0, 0],
      [1, 1],
    ])
    expect(received.filter((m) => m.type === 'append').map((m) => m.blocks.length)).toEqual([4, 1])
    expect(received.filter((m) => m.type === 'solve').at(-1)?.following?.index).toBe(3)
    const oldRead = client.page(1, 1, 2)
    client.cancel(1)
    await expect(oldRead).rejects.toMatchObject({ name: 'AbortError' })
  } finally {
    client.destroy()
    worker?.close()
    messages.mockRestore()
  }
})

it('binds a reserved layout runtime once with the latest presentation', async () => {
  let worker: MessagePort | undefined
  type Init = Extract<LayoutRequest, { type: 'init' }>
  let initialize!: (data: Init) => void
  const initialized = new Promise<Init>((resolve) => {
    initialize = resolve
  })
  const messages = vi.spyOn(window, 'postMessage').mockImplementation(((
    _data: unknown,
    _origin: string,
    ports?: Transferable[],
  ) => {
    if (!ports?.length) return
    const port = (worker = ports[0] as MessagePort)
    port.onmessage = ({ data }: MessageEvent<LayoutRequest>) => {
      if (data.type === 'init') initialize(data)
    }
    port.postMessage({ type: 'ready' } satisfies LayoutResponse)
  }) as typeof window.postMessage)
  const layout = reserveModelLayoutPort()
  const presentation = {
    environment: {} as ModelLayoutEnvironment,
    appearance: layoutAppearance(document.body, {}),
    fallback: {} as Parameters<typeof connectModelLayout>[0]['fallback'],
    mirrorMargins: false,
  }
  const client = connectModelLayout(presentation, layout.take())
  try {
    expect(messages).toHaveBeenCalledTimes(1)
    expect(layout.take()).toBeUndefined()
    expect(client.configureBeforeReady({ ...presentation, mirrorMargins: true })).toBe(true)
    expect(await initialized).toMatchObject({ mirrorMargins: true })
    expect(client.configureBeforeReady(presentation)).toBe(false)
  } finally {
    client.destroy()
    worker?.close()
    messages.mockRestore()
  }
})

it('keeps an authored grid edit independent of the unchanged tail on the layout port', async () => {
  const gridSchema = new Schema({
    nodes: {
      doc: { content: 'block+' },
      paragraph: { group: 'block', content: 'text*' },
      table: { group: 'block', attrs: { gridWidthsPx: { default: null } }, content: 'paragraph+' },
      text: {},
    },
  })
  const paragraph = gridSchema.node('paragraph', null, gridSchema.text('Fixture paragraph'))
  const { port1, port2 } = new MessageChannel()
  const received: LayoutRequest[] = []
  const box = { left: 0, top: 0, width: 100, height: 100 }
  const pages = [
    { index: 0, body: { clip: box, content: { canvas: box, blocks: [], decorations: [] } } },
  ]
  port2.onmessage = ({ data }: MessageEvent<LayoutRequest>) => {
    received.push(data)
    if (data.type === 'solve') {
      if (data.revision === 2) {
        for (const [revision, basePublication] of [
          [1, 1],
          [2, 0],
          [2, 1],
        ]) {
          port2.postMessage({
            type: 'grid-paint',
            revision,
            basePublication,
            pages,
          } satisfies LayoutResponse)
        }
      }
      port2.postMessage({
        type: 'layout',
        revision: data.revision,
        publication: data.revision,
        partial: false,
        layout: { blocks: [] } as unknown as WireLayout,
      } satisfies LayoutResponse)
    }
  }
  const client = connectModelLayout(
    {
      environment: {} as ModelLayoutEnvironment,
      appearance: layoutAppearance(document.body, {}),
      fallback: {} as Parameters<typeof connectModelLayout>[0]['fallback'],
      mirrorMargins: false,
    },
    port1,
  )
  port2.postMessage({ type: 'ready' } satisfies LayoutResponse)
  try {
    const published = vi.fn()
    const painted = vi.fn()
    const render = (
      doc: typeof paragraph,
      revision: number,
      grid?: Parameters<typeof client.paginate>[6],
    ) =>
      client.paginate(
        { doc, marginTopPx: 0 },
        settings,
        revision,
        false,
        new AbortController().signal,
        published,
        grid,
        [0],
        painted,
      )
    const table = gridSchema.node('table', null, paragraph)
    const original = gridSchema.node('doc', null, [
      table,
      ...Array.from({ length: 200 }, () => paragraph),
    ])
    const resized = gridSchema.node('table', { gridWidthsPx: [140] }, paragraph)
    const edited = original.copy(original.content.replaceChild(0, resized))
    await render(original, 1)
    const indexedChild = vi.spyOn(original, 'child')
    await render(edited, 2, { previous: original, index: 0, pos: 0 })
    expect(indexedChild).not.toHaveBeenCalled()
    expect(painted).toHaveBeenCalledExactlyOnceWith(pages)
    expect(published).toHaveBeenCalledTimes(2)
    expect(painted.mock.invocationCallOrder[0]).toBeLessThan(published.mock.invocationCallOrder[1])
    expect(
      received.filter((message) => message.type === 'append' && message.revision === 2),
    ).toEqual([{ type: 'append', revision: 2, blocks: [{ gridAttrs: { gridWidthsPx: [140] } }] }])
  } finally {
    client.destroy()
    port2.close()
  }
})

it('holds the remaining document blocks until the opening layout attempt finishes', async () => {
  const { port1, port2 } = new MessageChannel()
  const source = schema.node(
    'doc',
    null,
    Array.from({ length: INITIAL_LAYOUT_BLOCKS + 3 }, (_, i) => para(`block ${i}`)),
  )
  let received = 0
  let resolvePrefix!: () => void
  const prefix = new Promise<void>((resolve) => {
    resolvePrefix = resolve
  })
  port2.onmessage = ({ data }: MessageEvent<LayoutRequest>) => {
    if (data.type === 'append') {
      received += data.blocks.length
      if (received >= INITIAL_LAYOUT_BLOCKS) resolvePrefix()
    }
    if (data.type === 'solve')
      port2.postMessage({
        type: 'layout',
        revision: data.revision,
        publication: 1,
        partial: false,
        layout: { blocks: [] } as unknown as WireLayout,
      } satisfies LayoutResponse)
  }
  const client = connectModelLayout(
    {
      environment: {} as ModelLayoutEnvironment,
      appearance: layoutAppearance(document.body, {}),
      fallback: {} as Parameters<typeof connectModelLayout>[0]['fallback'],
      mirrorMargins: false,
    },
    port1,
  )
  port2.postMessage({ type: 'ready' } satisfies LayoutResponse)
  const layout = client.paginate(
    { doc: source, marginTopPx: 0 },
    settings,
    1,
    true,
    new AbortController().signal,
    vi.fn(),
  )
  void layout.catch(() => {})
  try {
    await prefix
    await new Promise((resolve) => setTimeout(resolve, 10))
    expect(received).toBe(INITIAL_LAYOUT_BLOCKS)
    port2.postMessage({ type: 'opening-complete', revision: 1 } satisfies LayoutResponse)
    await layout
    expect(received).toBe(source.childCount)
  } finally {
    client.destroy()
    port2.close()
  }
})
