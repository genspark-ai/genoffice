import { useCallback, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type { Dispatch, RefObject, SetStateAction } from 'react'

/**
 * The Format Picture pane beside the other panels. Where the document would be
 * left narrower than MIN_BODY_PX, the others step aside while the pane is
 * open: hidden, not closed, so an AI chat or a half-written comment stays as
 * it was, and back when the pane closes. A panel the user opens or closes
 * meanwhile is the user's: it is not hidden again. With nothing left to hide
 * the pane lies over the document instead of squeezing it.
 */
export type SidePanel =
  'ai' | 'nav' | 'comments' | 'styles' | 'citations' | 'selection' | 'zotero' | 'review'

export const MIN_BODY_PX = 400
export const PICTURE_PANE_PX = 296

export interface PanelRoom {
  /** open, but out of the way while the picture pane needs the room */
  hidden: ReadonlySet<SidePanel>
  /** the picture pane lies over the document */
  floating: boolean
}

const NO_PANELS: ReadonlySet<SidePanel> = new Set()
export const ALL_ROOM: PanelRoom = { hidden: NO_PANELS, floating: false }

/** The next step towards a document wide enough to work in, from the width it has now. */
export function settlePanelRoom(
  room: PanelRoom,
  bodyPx: number,
  open: readonly SidePanel[],
  users: ReadonlySet<SidePanel>,
): PanelRoom {
  const beside = room.floating ? bodyPx - PICTURE_PANE_PX : bodyPx
  if (beside >= MIN_BODY_PX) return room.floating ? { ...room, floating: false } : room
  const inTheWay = open.filter((panel) => !room.hidden.has(panel) && !users.has(panel))
  if (inTheWay.length > 0) return { ...room, hidden: new Set([...room.hidden, ...inTheWay]) }
  return room.floating ? room : { ...room, floating: true }
}

/** Keeps the room settled while the pane is open; `body` is the document's column. */
export function usePanelRoom(paneOpen: boolean, body: RefObject<HTMLElement | null>) {
  const [room, setRoom] = useState(ALL_ROOM)
  const roomRef = useRef(room)
  roomRef.current = paneOpen ? room : ALL_ROOM
  const paneOpenRef = useRef(paneOpen)
  paneOpenRef.current = paneOpen
  const usersRef = useRef<Set<SidePanel>>(new Set())
  const openRef = useRef<readonly SidePanel[]>([])

  /** the user reached for this panel: it shows, and is left alone from here on */
  const claim = useCallback((panel: SidePanel) => {
    if (!paneOpenRef.current) return
    usersRef.current.add(panel)
    setRoom((was) => {
      if (!was.hidden.has(panel)) return was
      const hidden = new Set(was.hidden)
      hidden.delete(panel)
      return { ...was, hidden }
    })
  }, [])

  const isHidden = useCallback((panel: SidePanel) => roomRef.current.hidden.has(panel), [])

  const settle = useCallback(() => {
    const width = body.current?.clientWidth
    // no column to measure while the document loads, none in a hidden window
    if (!width && !body.current?.offsetParent) return
    setRoom((was) => settlePanelRoom(was, width ?? 0, openRef.current, usersRef.current))
  }, [body])

  // before paint, so the panels never flash beside the pane
  useLayoutEffect(() => {
    if (!paneOpen) return
    settle()
    const el = body.current
    if (!el) return
    const watch = new ResizeObserver(settle)
    watch.observe(el)
    return () => {
      watch.disconnect()
      usersRef.current = new Set()
      setRoom(ALL_ROOM)
    }
  }, [paneOpen, settle, body])
  useLayoutEffect(() => {
    if (paneOpen) settle()
  }, [paneOpen, room, settle])

  const shown = paneOpen ? room : ALL_ROOM
  return useMemo(() => ({ room: shown, claim, isHidden, openRef }), [shown, claim, isHidden])
}

/**
 * A panel's open state whose setter is also the user reaching for the panel:
 * switching a panel on while it is out of the way brings it back rather than
 * closing it unseen.
 */
export function useSidePanel<T>(
  panel: SidePanel,
  initial: T | (() => T),
  closed: T,
  room: Pick<ReturnType<typeof usePanelRoom>, 'claim' | 'isHidden'>,
): [T, Dispatch<SetStateAction<T>>] {
  const [value, setValue] = useState(initial)
  const { claim, isHidden } = room
  const set = useCallback(
    (next: SetStateAction<T>) => {
      const hidden = isHidden(panel)
      claim(panel)
      setValue((was) =>
        typeof next === 'function' ? (next as (was: T) => T)(hidden ? closed : was) : next,
      )
    },
    [panel, closed, claim, isHidden],
  )
  return [value, set]
}
