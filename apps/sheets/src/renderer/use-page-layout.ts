import { useEffect, useRef, useState } from 'react'

import { SET_FROZEN_MUTATION } from './app-constants'
import type { PageLayoutResult } from './PageLayoutView'

/// what the hook reads from the running workbook
export interface PageLayoutRuntime {
  readonly univerAPI: {
    onCommandExecuted(listener: (command: { id?: string }) => void): { dispose(): void } | undefined
    getActiveWorkbook(): {
      getActiveRange(): { getRow(): number; getColumn(): number } | null
    } | null
  }
}

/// how long the sheet must be quiet before the pages are laid out again
export const PAGE_LAYOUT_SETTLE_MS = 400
/// the pause before a layout starts, so a burst of view changes makes one
export const PAGE_LAYOUT_BUILD_DELAY_MS = 150

/**
 * View ▸ Page Layout follows the sheet: a change to cells, rows or page setup
 * lays the pages out again, and the selection is outlined where it prints.
 *
 * One edit reaches the hook twice, as a Univer mutation and as a new journal
 * size, and a page setup change only as the latter; both feed one debounce,
 * so the pages are built once per edit, not once per signal.
 */
export function usePageLayout({
  active,
  getRuntime,
  sheetId,
  journalSize,
  build,
}: {
  readonly active: boolean
  readonly getRuntime: () => PageLayoutRuntime | null
  /// the active sheet: switching sheets lays out the new one
  readonly sheetId: string | null
  /// the edit journal's size: page setup changes show up only here
  readonly journalSize: number
  /// lays the active sheet out; called once per settled change
  readonly build: () => Promise<PageLayoutResult>
}): {
  result: PageLayoutResult | null
  setResult: (result: PageLayoutResult | null) => void
  activeCell: { row: number; column: number } | null
  setActiveCell: (cell: { row: number; column: number } | null) => void
} {
  const [result, setResult] = useState<PageLayoutResult | null>(null)
  const [revision, setRevision] = useState(0)
  const [activeCell, setActiveCell] = useState<{ row: number; column: number } | null>(null)
  const buildRef = useRef(build)
  buildRef.current = build
  const runtimeRef = useRef(getRuntime)
  runtimeRef.current = getRuntime
  const settleRef = useRef<(() => void) | null>(null)

  useEffect(() => {
    if (!active) return
    const runtime = runtimeRef.current()
    if (!runtime) return
    let timer: ReturnType<typeof setTimeout> | undefined
    const settle = () => {
      clearTimeout(timer)
      timer = setTimeout(() => setRevision((n) => n + 1), PAGE_LAYOUT_SETTLE_MS)
    }
    settleRef.current = settle
    const readActive = () => {
      const range = runtime.univerAPI.getActiveWorkbook()?.getActiveRange()
      if (!range) return
      const row = range.getRow()
      const column = range.getColumn()
      setActiveCell((prev) =>
        prev && prev.row === row && prev.column === column ? prev : { row, column },
      )
    }
    readActive()
    const subscription = runtime.univerAPI.onCommandExecuted((command) => {
      const id = command?.id ?? ''
      if (id === 'sheet.operation.set-selections') readActive()
      // a freeze or split changes the view, not the pages
      if (!id.includes('.mutation.') || id === SET_FROZEN_MUTATION) return
      settle()
    })
    return () => {
      clearTimeout(timer)
      settleRef.current = null
      subscription?.dispose?.()
    }
  }, [active])

  // page setup (and every other journaled edit) joins the same debounce;
  // opening the view is not a change, the open itself lays the pages out
  const journalSeen = useRef(journalSize)
  useEffect(() => {
    if (journalSeen.current === journalSize) return
    journalSeen.current = journalSize
    settleRef.current?.()
  }, [journalSize])

  useEffect(() => {
    if (!active) return
    let live = true
    const timer = setTimeout(() => {
      void buildRef.current().then((next) => {
        if (live) setResult(next)
      })
    }, PAGE_LAYOUT_BUILD_DELAY_MS)
    return () => {
      live = false
      clearTimeout(timer)
    }
  }, [active, revision, sheetId])

  return { result, setResult, activeCell, setActiveCell }
}
