// @vitest-environment jsdom
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest'

import { QueriesDialog } from '../src/renderer/QueriesDialog'
import type { WorkbookQueriesResult } from '../src/shared/desktop-api'

let root: Root | null = null
let container: HTMLDivElement | null = null

beforeAll(() => {
  ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
})

afterEach(async () => {
  if (root) await act(async () => root?.unmount())
  container?.remove()
  root = null
  container = null
  document.body.innerHTML = ''
})

async function mount(element: React.ReactElement): Promise<HTMLDivElement> {
  container = document.createElement('div')
  document.body.appendChild(container)
  root = createRoot(container)
  await act(async () => {
    root!.render(element)
    await Promise.resolve()
  })
  return container
}

type Query = WorkbookQueriesResult[number]

const loaded = (name: string, kind: Query['kind']): Query => ({
  name,
  kind,
  source: 'https://example.com/data',
  destination: {
    sheet: 'Sheet1',
    hasTable: false,
    range: 'A1:C13',
    headerRows: 1,
    totalsRows: 0,
    rows: 12,
  },
})

async function open(
  queries: WorkbookQueriesResult,
  refreshable: Array<{ id: string; name: string }>,
) {
  const onRefresh = vi.fn()
  const onClose = vi.fn()
  const container = await mount(
    createElement(QueriesDialog, {
      load: async () => queries,
      onGo: () => null,
      refreshable,
      onRefresh,
      onClose,
    }),
  )
  const refreshButtons = () => [
    ...container.querySelectorAll<HTMLButtonElement>('button.query-refresh'),
  ]
  const notes = () => container.querySelectorAll('p.dialog-note:not(.dialog-error)')
  return { refreshButtons, notes, onRefresh, onClose }
}

describe('QueriesDialog', () => {
  it('ends a query the app can refresh with a Refresh button that runs it and closes the dialog', async () => {
    const { refreshButtons, onRefresh, onClose } = await open(
      [loaded('Prices', 'web')],
      [{ id: 'c1', name: 'Prices' }],
    )
    const buttons = refreshButtons()
    expect(buttons).toHaveLength(1)
    await act(async () => buttons[0]!.click())
    expect(onRefresh).toHaveBeenCalledWith('c1')
    expect(onClose).toHaveBeenCalledTimes(1)
  })

  it('gives the other queries no button and notes that they stay for Excel', async () => {
    const { refreshButtons, notes, onRefresh } = await open([loaded('Mashup', 'powerQuery')], [])
    expect(refreshButtons()).toEqual([])
    expect(notes()).toHaveLength(1)
    expect(onRefresh).not.toHaveBeenCalled()
  })

  it('drops the note once every query can refresh here', async () => {
    const { notes } = await open([loaded('Prices', 'web')], [{ id: 'c1', name: 'Prices' }])
    expect(notes()).toHaveLength(0)
  })

  it('matches a connection by name, and only on a row that has a destination', async () => {
    const connectionOnly: Query = { name: 'Orphan', kind: 'web', source: 'https://example.com/x' }
    const { refreshButtons } = await open(
      [loaded('Other', 'web'), connectionOnly],
      [
        { id: 'c1', name: 'Prices' },
        { id: 'c2', name: 'Orphan' },
      ],
    )
    // 'Other' has no connection of its name; 'Orphan' has no rows to write to
    expect(refreshButtons()).toEqual([])
  })
})
