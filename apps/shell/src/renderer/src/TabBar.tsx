import { FileBadge } from './file-badge'
import { VoiceTabButton } from './voice/shell-entry'
import { useCallback, useEffect, useLayoutEffect, useRef, useState } from 'react'
import type {
  CSSProperties,
  MouseEvent as ReactMouseEvent,
  PointerEvent as ReactPointerEvent,
  ReactElement,
} from 'react'
import type { TabsApi, TabSummary } from '../../shared/tabs-api'
import { TEAR_OFF_SLACK, insertionIndexForX, isBeyondBand } from '../../shared/tab-drag-geometry'
import {
  HOVER_CARD_DELAY_MS,
  HOVER_CARD_ICON_DELAY_MS,
  HOVER_CARD_LEAVE_MS,
} from '../../shared/tab-hover-card'
import { tabFolderLabels } from '../../shared/tab-names'
import { judgePress } from '../../shared/tab-press'
import {
  TAB_ELLIPSIS_ROOM,
  TAB_ICON_WIDTH,
  TAB_MAX_WIDTH,
  TAB_NATURAL_CHROME,
  TAB_NEW_BUTTON_SPACE,
  fitTabName,
  holdAfterClose,
  layoutTabStrip,
  stripIndexForSlot,
  type StripLayout,
  type StripTab,
} from '../../shared/tab-strip-layout'
import { notifyFilesChanged } from './file-events'
import { useI18n } from './locale'

declare global {
  interface Window {
    aiOfficeTabs: TabsApi
  }
}

/**
 * Formats hover tooltip for document tab:
 * - Tabs with a saved filePath show the full title on line 1, and the full absolute path on line 2.
 * - Untitled or Home/Help tabs without a filePath show the title alone.
 */
export function formatTabTooltip(tab: TabSummary): string {
  return tab.filePath ? `${tab.title}\n${tab.filePath}` : tab.title
}

function DocIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 240 240" fill="none" aria-hidden="true">
      <rect width="240" height="240" rx="48" fill="#3276CD" />
      <path
        d="M183.373 72H172.927C168.749 72 165.267 74.4 164.57 78C149.946 136.8 150.642 135 149.946 139.8C149.946 139.2 149.946 138.6 149.249 137.4C148.553 134.4 149.946 137.4 133.232 78C131.839 74.4 129.053 72 124.875 72H115.822C111.643 72 108.161 74.4 107.465 78C90.7509 137.4 90.7509 135.6 90.0544 139.8V137.4C89.358 134.4 80.3047 93.6 76.8227 78C75.4299 74.4 72.6442 72 68.4658 72H56.6268C51.0556 72 46.8771 76.8 48.2699 81C53.8412 100.8 67.073 147 71.2514 162.6C72.6442 166.2 76.1263 168 79.6083 168H97.0185C101.197 168 104.679 166.2 105.375 162.6L117.911 120L120 114L122.089 120C122.089 120 130.446 150 134.625 162.6C135.321 165.6 138.803 168 142.285 168H159.695C163.177 168 166.659 166.2 168.052 162.6C181.98 113.4 188.944 91.2 191.73 81C193.123 76.8 188.944 72 183.373 72Z"
        fill="#fff"
      />
    </svg>
  )
}

function SheetIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 240 240" fill="none" aria-hidden="true">
      <rect width="240" height="240" rx="48" fill="#4FA16B" />
      <path
        d="M96.3863 61.8047C98.5543 61.8052 100.377 63.1591 101.332 65.1562L101.367 65.2148C114.487 90.1591 110.279 82.597 118.664 100.758L120.445 104.637L121.98 100.641C125.532 91.3552 127.882 85.7897 138.621 65.2031L137.031 64.373L138.632 65.2031L138.656 65.1562C139.61 63.1599 141.434 61.8064 143.601 61.8047H160.933C164.595 61.8047 167.33 65.8991 165.75 69.5977L165.375 70.3242L165.339 70.3828C160.568 79.1142 153.7 91.1365 148.019 101.062C145.182 106.02 142.633 110.459 140.8 113.695C139.885 115.311 139.148 116.643 138.632 117.586C138.378 118.052 138.169 118.436 138.023 118.723C137.951 118.864 137.877 119.002 137.824 119.121C137.799 119.178 137.772 119.259 137.742 119.344C137.727 119.386 137.704 119.452 137.683 119.531C137.669 119.588 137.625 119.77 137.625 120V120.469L137.859 120.879L165.351 169.629L165.375 169.676C167.682 173.542 164.837 178.195 160.933 178.195H143.601C141.455 178.194 139.917 177.443 139.007 176.086L138.656 175.477L138.621 175.418L131.425 161.473C126.778 152.195 128.26 153.91 121.945 139.289L120.316 135.504L118.652 139.277C115.953 145.392 114.95 148.635 109.089 160.395L101.367 175.406L101.332 175.477C100.498 177.217 98.8376 178.195 96.3863 178.195H79.6519C75.0237 178.195 72.3782 173.434 74.6246 169.676L74.6363 169.629L102.14 120.879L102.632 120L102.14 119.121L74.6832 70.4648C73.747 68.4964 73.8839 66.2974 74.8003 64.6172C75.6999 62.9712 77.3618 61.8048 79.6519 61.8047H96.3863Z"
        fill="#fff"
      />
    </svg>
  )
}

function PdfIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 240 240" fill="none" aria-hidden="true">
      <rect width="240" height="240" rx="48" fill="#EF4444" />
      <path
        d="M102.719 63.0153C105.738 52.1477 126.265 50.9398 128.68 66.6374C131.699 75.6938 127.472 90.7878 125.661 100.448C130.491 113.127 137.133 122.183 147.397 128.22C158.264 127.013 179.395 125.202 186.641 132.447C192.678 138.485 191.471 155.389 175.774 155.389C166.717 155.389 153.434 151.767 141.963 145.126C129.284 147.541 114.19 152.974 100.907 157.804C70.7196 209.727 53.2104 186.181 55.0216 176.521C57.4366 164.446 73.7385 154.786 85.8136 148.749C91.8511 137.277 100.907 117.957 106.944 103.466C102.718 86.5617 100.304 72.6754 102.719 63.0153ZM85.2149 158.437C81.5921 161.456 70.1214 171.117 67.1026 179.569C67.1026 179.569 73.7436 176.55 85.2149 158.437ZM116.605 113.718C112.378 124.586 107.548 136.662 101.511 146.925C111.171 142.699 122.039 137.869 134.718 134.85C127.473 130.02 121.435 122.775 116.605 113.718ZM180.613 143.932C183.028 142.121 179.406 137.291 158.275 139.102C177.595 147.555 180.613 143.932 180.613 143.932ZM116.013 64.2419C114.805 64.2436 114.806 80.5436 117.221 88.9958C120.239 83.5616 120.843 64.2421 116.013 64.2419Z"
        fill="#fff"
      />
    </svg>
  )
}

function HelpIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 240 240" fill="none" aria-hidden="true">
      <rect width="240" height="240" rx="48" fill="#7C5CE0" />
      <path
        d="M120 176c-6.6 0-12-5.2-12-11.6 0-6.5 5.4-11.7 12-11.7s12 5.2 12 11.7c0 6.4-5.4 11.6-12 11.6zm-9.6-34.9c0-16.2 19.2-19.1 19.2-30.4 0-5.6-4.4-9.3-10.6-9.3-6.5 0-11 3.4-13.3 8.7-1.5 3.5-5.1 5.4-8.9 4.6l-8.7-1.8c-4.7-1-7.6-5.7-6.2-10.2C86.5 88.7 99.6 79 119.6 79c20.7 0 34.3 12.3 34.3 29.6 0 23.7-24.4 26.6-24.4 39.4 0 2.5-2.1 4.4-4.7 4.4h-10.1c-2.6 0-4.7-1.9-4.7-4.4z"
        fill="#fff"
      />
    </svg>
  )
}

const IS_MAC = navigator.platform.toLowerCase().includes('mac')

function HomeIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 24 24" fill="none" aria-hidden="true">
      <path
        d="M9.06163 4.82633L3.23911 9.92134C2.7398 10.3583 3.07458 11.1343 3.76238 11.1343C4.18259 11.1343 4.52324 11.4489 4.52324 11.8371V15.0806C4.52324 17.871 4.52324 19.2662 5.46176 20.1331C6.40029 21 7.91082 21 10.9319 21H13.0681C16.0892 21 17.5997 21 18.5382 20.1331C19.4768 19.2662 19.4768 17.871 19.4768 15.0806V11.8371C19.4768 11.4489 19.8174 11.1343 20.2376 11.1343C20.9254 11.1343 21.2602 10.3583 20.7609 9.92134L14.9383 4.82633C13.5469 3.60878 12.8512 3 12 3C11.1488 3 10.4531 3.60878 9.06163 4.82633Z"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M12 16.0011H12.0105"
        stroke="currentColor"
        strokeWidth="2.57143"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function SlideIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 240 240" fill="none" aria-hidden="true">
      <rect width="240" height="240" rx="48" fill="#D33922" />
      <path
        d="M130.5 72C152.5 72 167 87.75 167 109.898C167 154.195 122.5 147.797 111 147.797V175.852C111 179.297 108.5 181.758 105 181.758H90C86.5 181.758 84 179.297 84 175.852V77.9062C84 74.4609 86.5 72 90 72H130.5ZM111 124.664H124.5C129 124.664 132.5 123.188 135 120.727C140 114.82 140 104.484 135.5 99.0703C133 96.1172 129.5 95.1328 125 95.1328H111V124.664Z"
        fill="#fff"
      />
    </svg>
  )
}

/* same artwork as the home screen's file-md.svg asset */
function MarkdownIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 240 240" fill="none" aria-hidden="true">
      <rect width="240" height="240" rx="48" fill="#9A6EE8" />
      <path
        d="M30.5 81.5Q30.5 76 36 76L53.5 76Q57.5 76 59.06 79.68L79.72 128.28Q80.5 130.12 81.28 128.28L101.94 79.68Q103.5 76 107.5 76L125 76Q130.5 76 130.5 81.5L130.5 158.5Q130.5 164 125 164L114.5 164Q109 164 109 158.5L109 114.91Q109 113.41 108.41 114.79L89.06 160.32Q87.5 164 83.5 164L77.5 164Q73.5 164 71.94 160.32L52.59 114.79Q52 113.41 52 114.91L52 158.5Q52 164 46.5 164L36 164Q30.5 164 30.5 158.5ZM147 76L168.5 76C193.1 76 209.5 93.6 209.5 120C209.5 146.4 193.1 164 168.5 164L147 164Q141.5 164 141.5 158.5L141.5 81.5Q141.5 76 147 76ZM163 145.5L169 145.5C179.8 145.5 187 135.3 187 120C187 104.7 179.8 94.5 169 94.5L163 94.5Z"
        fill="#fff"
      />
    </svg>
  )
}

function HtmlIcon() {
  return (
    <svg width="16" height="16" viewBox="0 0 240 240" fill="none" aria-hidden="true">
      <rect width="240" height="240" rx="48" fill="#0FA3A3" />
      <path
        d="M92 72L44 120L92 168M148 72L196 120L148 168"
        stroke="#fff"
        strokeWidth="20"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

const KIND_ICON: Record<TabSummary['kind'], ReactElement> = {
  home: <HomeIcon />,
  docs: <DocIcon />,
  sheets: <SheetIcon />,
  slides: <SlideIcon />,
  pdf: <PdfIcon />,
  markdown: <MarkdownIcon />,
  html: <HtmlIcon />,
  whiteboard: <FileBadge ext="whiteboard" size={18} />,
  help: <HelpIcon />,
}

// width of .tab-bar-drag-gutter
const DRAG_GUTTER_PX = 48
// .tab-strip's padding, either side
const STRIP_PADDING = 8
// Home around its label: two 12px insets, the 16px icon and the 6px gap
const HOME_CHROME = 46
// how long after the last resize step the tab widths go back to easing
const RESIZE_SETTLE_MS = 200

let nameMeasurer: CanvasRenderingContext2D | null | undefined
const nameWidths = new Map<string, number>()

/**
 * Width of a tab name as the strip draws it. The widths are worked out before
 * anything is laid out (tab-strip-layout.ts), so the name is measured on a
 * canvas with the strip's own font rather than read back from the DOM.
 */
function nameWidth(text: string, font: string): number {
  const key = `${font}\n${text}`
  const known = nameWidths.get(key)
  if (known !== undefined) return known
  if (nameMeasurer === undefined) nameMeasurer = document.createElement('canvas').getContext('2d')
  if (!nameMeasurer) return text.length * 8
  nameMeasurer.font = font
  const width = nameMeasurer.measureText(text).width
  if (nameWidths.size > 6000) nameWidths.clear()
  nameWidths.set(key, width)
  return width
}

/** .tab-item's own type: 13px at weight 400 in the interface family */
const stripFont = (): string => `400 13px ${getComputedStyle(document.body).fontFamily}`

/** the document tabs as the width rules take them (tab-strip-layout.ts); Home is not one of them */
function stripTabsOf(tabs: readonly TabSummary[], renamingId: string | null): StripTab[] {
  const font = stripFont()
  return tabs
    .filter((tab) => tab.kind !== 'home')
    .map((tab) => ({
      id: tab.id,
      natural:
        renamingId === tab.id
          ? TAB_MAX_WIDTH
          : // the whiteboard badge is 18px where every other icon is 16
            Math.ceil(
              TAB_NATURAL_CHROME + nameWidth(tab.title, font) + (tab.kind === 'whiteboard' ? 2 : 0),
            ) + 1,
      active: tab.active,
      wide: renamingId === tab.id,
    }))
}

/** what a held strip was held for: the room, and which tabs there are and which is current */
const stripStateKey = (stripWidth: number, tabs: readonly TabSummary[]): string =>
  `${stripWidth}|${tabs.map((tab) => (tab.active ? `${tab.id}*` : tab.id)).join(',')}`

// how long a rename waits for its tab to become the current one
const RENAME_SWITCH_MS = 1500

// the Markdown app also edits plain text and JSON as source; those are not Markdown files
const PLAIN_TEXT_EXTS = new Set(['txt', 'json'])

export function tabIcon(tab: Pick<TabSummary, 'kind' | 'filePath'>): ReactElement {
  const ext = tab.filePath ? fileExtension(tab.filePath).toLowerCase() : ''
  if (tab.kind === 'markdown' && PLAIN_TEXT_EXTS.has(ext)) return <FileBadge ext={ext} size={16} />
  return KIND_ICON[tab.kind]
}

/**
 * Extension of a path's last segment, without the dot ('' when it has none).
 * Read off the basename: a dot in a directory name is not an extension, and
 * taking 'v2\Notes' from C:\Users\me.v2\Notes built a rename target that
 * renameFile could not resolve.
 */
export function fileExtension(filePath: string): string {
  const name = filePath.slice(Math.max(filePath.lastIndexOf('\\'), filePath.lastIndexOf('/')) + 1)
  const dot = name.lastIndexOf('.')
  return dot > -1 ? name.slice(dot + 1) : ''
}

// a trailing dot counts: "note." must reach the shell's own rejection, not become "note..md"
function hasExtension(name: string): boolean {
  return name.lastIndexOf('.') > -1
}

/** An extensionless name keeps the current extension; a typed one is taken verbatim (note.md -> note.txt). */
export function renamedFileName(currentPath: string, typedName: string): string {
  if (hasExtension(typedName)) return typedName
  const ext = fileExtension(currentPath)
  return ext ? `${typedName}.${ext}` : typedName
}

export function TabBar() {
  const { t } = useI18n()
  const [tabs, setTabs] = useState<TabSummary[]>([])
  const stripRef = useRef<HTMLDivElement>(null)

  // Double-click a file tab to rename the underlying file inline (Home's row
  // rename, one tab over): the input prefills the base name, Enter/blur commits
  // through the same renameFile IPC (title syncs via tabManager.renameTabFile),
  // Escape cancels. Home tabs and untitled documents cannot be renamed.
  const [renaming, setRenaming] = useState<{ id: string; value: string } | null>(null)
  const renamingRef = useRef(renaming)
  renamingRef.current = renaming
  const tabsRef = useRef(tabs)
  tabsRef.current = tabs
  // a rename asked for on a tab that is not the current one: it opens once the tab is
  const pendingRenameRef = useRef<{ id: string; at: number } | null>(null)
  /**
   * Open the inline rename box on a file tab (double-click, or "Rename" in the
   * tab menu). The box needs room to type in, and only the current tab is sure
   * of it — a background tab may be an icon, or collapsed into the tab list —
   * so a tab that is not current is switched to first.
   */
  const beginRename = (tab: TabSummary) => {
    if (tab.id === 'home' || !tab.filePath) return
    if (!tab.active) {
      pendingRenameRef.current = { id: tab.id, at: performance.now() }
      void window.aiOfficeTabs.activate(tab.id)
      return
    }
    pendingRenameRef.current = null
    // whole name, extension included: only the shell may change an extension
    setRenaming({ id: tab.id, value: tab.title })
  }
  const beginRenameRef = useRef(beginRename)
  beginRenameRef.current = beginRename
  useEffect(
    () =>
      window.aiOfficeTabs.onStartRename?.((id) => {
        const tab = tabsRef.current.find((candidate) => candidate.id === id)
        if (tab) beginRenameRef.current(tab)
      }),
    [],
  )
  const commitRename = () => {
    const r = renamingRef.current
    renamingRef.current = null
    setRenaming(null)
    if (!r) return
    const tab = tabsRef.current.find((tb) => tb.id === r.id)
    const value = r.value.trim()
    if (!tab?.filePath || !value) return
    const newName = renamedFileName(tab.filePath, value)
    if (newName === tab.title) return
    void window.aiOffice.renameFile(tab.filePath, newName).then((result) => {
      if (!result.ok) window.alert(result.error ?? t('renameFailed'))
      // Home shares this renderer and only re-pulls on window focus, which the
      // rename input already holds: tell it the recents / folder rows moved.
      else notifyFilesChanged()
    })
  }

  // Chrome-style drag-to-reorder: the grabbed tab tracks the pointer 1:1 while
  // its neighbours slide aside live; the final order is committed on release.
  // Leaving the strip vertically tears the tab off into its own window, which
  // then follows the still-held pointer; coming back over the strip docks it.
  interface DragInfo {
    pointerId: number
    id: string
    /** place among the drawn tabs (Home is 0) */
    from: number
    startX: number
    /** viewport-x left edge + width of every drawn tab, sampled at drag start */
    lefts: number[]
    widths: number[]
    /** space between two tabs, in the same units */
    gap: number
    /** the last place the grabbed tab may take */
    last: number
    /** the widths this geometry was sampled under */
    layoutKey: string
    /** the strip's vertical band, sampled at drag start (tear-off threshold) */
    stripTop: number
    stripBottom: number
    target: number
    started: boolean
    /** tear-off requested, main has not answered yet */
    tearing: boolean
    /** the tab is a window now; moves steer it, release lets it go */
    torn: boolean
  }
  const dragRef = useRef<DragInfo | null>(null)
  const [dragVisual, setDragVisual] = useState<{
    id: string
    dx: number
    from: number
    target: number
    /** how far a neighbour steps aside: the grabbed tab's width and the gap */
    shift: number
  } | null>(null)
  // a detached window is being dragged over the strip: insertion indicator x
  // (strip-relative) — the main process asks, this strip answers with the slot
  const [dockX, setDockX] = useState<number | null>(null)

  const tabRects = () =>
    Array.from(stripRef.current?.querySelectorAll<HTMLElement>('.tab-item') ?? [], (el) => {
      const r = el.getBoundingClientRect()
      return { left: r.left, width: r.width }
    })

  const finishDrag = (pointerId: number, commit: boolean) => {
    const drag = dragRef.current
    if (!drag || pointerId !== drag.pointerId) return
    dragRef.current = null
    // sampling the drag geometry held the width easing off
    if (stripRef.current) delete stripRef.current.dataset.resizing
    if (drag.torn) {
      // release: the window under the pointer stays where it is and takes focus
      void window.aiOfficeTabs.endTornDrag()
      return
    }
    // released while main is still creating the window: the tearOff callback
    // sees no drag and ends the drag itself
    if (drag.tearing) return
    if (!drag.started) return
    setDragVisual(null)
    if (commit && drag.target !== drag.from) {
      // optimistic local reorder so clearing the transforms causes no flash;
      // the main-process broadcast arrives with the identical order
      setTabs((prev) => {
        // look the tab up by id — the list may have changed mid-drag (e.g.
        // Cmd+W), which would make the indices captured at pointer-down stale
        const fromIdx = prev.findIndex((tb) => tb.id === drag.id)
        if (fromIdx < 0) return prev
        const next = [...prev]
        const [moved] = next.splice(fromIdx, 1)
        next.splice(Math.min(Math.max(drag.target, 1), next.length), 0, moved)
        return next
      })
      void window.aiOfficeTabs.reorder(drag.id, drag.target)
    }
  }

  // ---- closing with the mouse: the strip holds still until the pointer leaves ----
  //
  // Chrome's rule. Re-measuring the tabs the moment one closes moves the next
  // close button away from the pointer, and closing five in a row turns into
  // aiming five times. So after a close made with the mouse the strip keeps its
  // widths and lets the next tab come under the pointer (holdAfterClose says
  // how); it is laid out afresh when the pointer leaves the bar, or the tabs
  // change in any other way. A close from the keyboard re-measures at once.
  const [held, setHeld] = useState<{ layout: StripLayout; key: string } | null>(null)
  const pendingCloseRef = useRef<{
    id: string
    byButton: boolean
    wasActive: boolean
    before: StripLayout
  } | null>(null)
  const layoutRef = useRef<StripLayout | null>(null)
  const stripWidthRef = useRef(0)
  const pointerInBarRef = useRef(false)
  /** close a tab from the strip itself: its ×, or a middle click on it */
  const closeWithPointer = (tab: TabSummary, byButton: boolean): void => {
    const before = layoutRef.current
    pendingCloseRef.current = before
      ? { id: tab.id, byButton, wasActive: tab.active, before }
      : null
    void window.aiOfficeTabs.close(tab.id).then(() => {
      // still there: the close was called off (a save prompt was cancelled)
      if (
        pendingCloseRef.current?.id === tab.id &&
        tabsRef.current.some((candidate) => candidate.id === tab.id)
      )
        pendingCloseRef.current = null
    })
  }
  const releaseHold = useCallback((): void => setHeld(null), [])
  useEffect(() => {
    window.addEventListener('blur', releaseHold)
    return () => window.removeEventListener('blur', releaseHold)
  }, [releaseHold])

  useEffect(() => {
    void window.aiOfficeTabs.list().then(setTabs)
    return window.aiOfficeTabs.onChanged((next) => {
      const closing = pendingCloseRef.current
      if (closing && !next.some((tab) => tab.id === closing.id)) {
        pendingCloseRef.current = null
        const layout = pointerInBarRef.current
          ? holdAfterClose(
              closing.before,
              closing.id,
              closing.byButton,
              closing.wasActive,
              stripTabsOf(next, null),
            )
          : null
        setHeld(layout && { layout, key: stripStateKey(stripWidthRef.current, next) })
      }
      setTabs(next)
    })
  }, [])

  // a rename that had to switch tabs first opens once its tab is the current one
  useEffect(() => {
    const pending = pendingRenameRef.current
    if (!pending) return
    const tab = tabs.find((candidate) => candidate.id === pending.id)
    if (!tab || performance.now() - pending.at > RENAME_SWITCH_MS) pendingRenameRef.current = null
    else if (tab.active) beginRenameRef.current(tab)
  }, [tabs])

  // document tabs are sibling WebContentsViews: they see neither this press
  // nor a focus change, so relay it for them to dismiss open popovers
  useEffect(() => {
    const notify = (): void => window.aiOfficeTabs.notifyChromePressed?.()
    document.addEventListener('pointerdown', notify, true)
    return () => document.removeEventListener('pointerdown', notify, true)
  }, [])

  // if the dragged tab is closed mid-drag (e.g. Cmd+W) its element unmounts
  // and pointerup/pointercancel never fire — clear the drag state ourselves
  useEffect(() => {
    const drag = dragRef.current
    // a torn-off tab leaves the list by design and its drag goes on
    if (drag && !drag.torn && !drag.tearing && !tabs.some((t) => t.id === drag.id)) {
      dragRef.current = null
      setDragVisual(null)
    }
  }, [tabs])

  // A detached window dragged over this strip: place the insertion indicator
  // at the slot under the pointer and tell main which slot that is.
  useEffect(() => {
    return window.aiOfficeTabs.onDockPreview?.((preview) => {
      const strip = stripRef.current
      if (!preview || !strip) {
        setDockX(null)
        return
      }
      const rects = tabRects()
      const index = insertionIndexForX(rects, preview.x)
      window.aiOfficeTabs.reportDockIndex(
        stripIndexForSlot(index, rects.length, drawnRef.current.lastPlaceId !== null),
      )
      const stripLeft = strip.getBoundingClientRect().left - strip.scrollLeft
      const slot = rects[index]
      const last = rects[rects.length - 1]
      const edge = slot ? slot.left : last ? last.left + last.width : preview.x
      setDockX(Math.round(edge - stripLeft))
    })
  }, [])

  /** pointer moves during a drag, delivered to the strip (it holds the capture) */
  const handleDragMove = (event: ReactPointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current
    if (!drag || event.pointerId !== drag.pointerId) return
    if (drag.torn) {
      window.aiOfficeTabs.dragTornWindow(event.screenX, event.screenY)
      // back over the strip: the window folds back into a tab at the pointer's slot
      if (!isBeyondBand(event.clientY, drag.stripTop, drag.stripBottom, 0)) {
        dragRef.current = null
        const rects = tabRects()
        void window.aiOfficeTabs.dockTornWindow(
          stripIndexForSlot(
            insertionIndexForX(rects, event.clientX),
            rects.length,
            drawnRef.current.lastPlaceId !== null,
          ),
        )
      }
      return
    }
    if (drag.tearing) return
    let dx = event.clientX - drag.startX
    // 4px dead zone so plain clicks never wiggle the tab
    if (!drag.started) {
      if (Math.abs(dx) < 4 && Math.abs(event.clientY - (drag.stripTop + drag.stripBottom) / 2) < 4)
        return
      // re-sample geometry the moment the drag really starts — the
      // pointer-down activation re-renders and could have moved tabs
      if (!sampleDrag(drag)) return
      drag.started = true
      // a strip held after a close is let go: a drag works on settled widths
      releaseHold()
    } else if (drag.layoutKey !== drawnRef.current.key && !sampleDrag(drag)) {
      // the widths changed under a drag in progress (the activation landed
      // late, or a tab closed) and the grabbed tab is no longer drawn
      return
    }
    // far enough above or below the strip: tear the tab off into its own window
    if (isBeyondBand(event.clientY, drag.stripTop, drag.stripBottom, TEAR_OFF_SLACK)) {
      drag.tearing = true
      const { screenX, screenY, pointerId } = event
      void window.aiOfficeTabs.tearOff(drag.id, screenX, screenY).then((ok) => {
        const current = dragRef.current
        if (!current || current.pointerId !== pointerId) {
          // released meanwhile: let the window go (it exists only when ok)
          if (ok) void window.aiOfficeTabs.endTornDrag()
          return
        }
        current.tearing = false
        if (!ok) return
        current.torn = true
        setDragVisual(null)
      })
      return
    }
    // keep the tab inside the strip; slot 0 (Home) is off limits, and so is
    // the last place while it holds a tab picked from the tab list
    const last = drag.last
    const minDx = drag.lefts[1] - drag.lefts[drag.from]
    const maxDx =
      drag.lefts[last] + drag.widths[last] - drag.widths[drag.from] - drag.lefts[drag.from]
    dx = Math.min(Math.max(dx, minDx), Math.max(minDx, maxDx))
    // Chrome's rule: swap once the grabbed tab's leading edge crosses
    // a neighbour's midpoint (the clamped center can only ever *touch*
    // the first slot's midpoint, so edge-based tests have no dead spot)
    const draggedLeft = drag.lefts[drag.from] + dx
    const draggedRight = draggedLeft + drag.widths[drag.from]
    let target = drag.from
    for (let i = 1; i < drag.from; i++) {
      if (draggedLeft < drag.lefts[i] + drag.widths[i] / 2) {
        target = i
        break
      }
    }
    for (let i = last; i > drag.from; i--) {
      if (draggedRight > drag.lefts[i] + drag.widths[i] / 2) {
        target = i
        break
      }
    }
    drag.target = target
    setDragVisual({
      id: drag.id,
      dx,
      from: drag.from,
      target,
      shift: drag.widths[drag.from] + drag.gap,
    })
  }

  // ---- widths: the strip never scrolls, every tab is sized here (tab-strip-layout.ts) ----

  // the strip's content box in its own CSS px (clientWidth ignores the interface scale)
  const [stripWidth, setStripWidth] = useState(0)
  useLayoutEffect(() => {
    const strip = stripRef.current
    if (!strip) return
    let settle: ReturnType<typeof setTimeout> | undefined
    const measure = (): void => {
      setStripWidth(strip.clientWidth - 2 * STRIP_PADDING)
      // tabs follow a window resize at once; easing is for tabs opening, closing and changing hands
      strip.dataset.resizing = ''
      clearTimeout(settle)
      settle = setTimeout(() => {
        if (!dragRef.current) delete strip.dataset.resizing
      }, RESIZE_SETTLE_MS)
    }
    measure()
    const observer = new ResizeObserver(measure)
    observer.observe(strip)
    return () => {
      observer.disconnect()
      clearTimeout(settle)
    }
  }, [])

  // the tab picked from the tab list keeps the last place until another one takes it
  const [lastPlaceId, setLastPlaceId] = useState<string | null>(null)
  const font = stripFont()
  const home = tabs.find((tab) => tab.kind === 'home')
  stripWidthRef.current = stripWidth
  // a strip held after a close stands only for the state it was held in: any
  // other change to the tabs, the room or a rename lays the strip out afresh
  const holding = held !== null && !renaming && held.key === stripStateKey(stripWidth, tabs)
  if (held && !holding) setHeld(null)
  const layout = holding
    ? held.layout
    : layoutTabStrip({
        available: stripWidth - TAB_NEW_BUTTON_SPACE - 1,
        homeFull: Math.ceil(HOME_CHROME + nameWidth(home?.title ?? '', font)) + 1,
        homeIcon: TAB_ICON_WIDTH,
        tabs: stripTabsOf(tabs, renaming?.id ?? null),
        lastPlaceId,
      })
  layoutRef.current = layout
  // derived from the layout itself, so it settles in the same pass
  if (layout.lastPlaceId !== lastPlaceId) setLastPlaceId(layout.lastPlaceId)

  // the active tab's file feeds the version history button (versioning PR)
  const activeTab = tabs.find((tab) => tab.active) ?? null
  /** the tabs on the strip in the order they are drawn: Home, then the shown documents */
  const drawn: Array<{
    tab: TabSummary
    width: number
    iconOnly: boolean
    hoverClose: boolean
    /** how far the tab has drawn its insets in (tabbar.css --tab-tight) */
    tight: number
    /** the name as the tab shows it: whole, or cut at a whole character */
    name: string
  }> = []
  // How long the pointer rests on each tab before its card comes. A tab has a
  // card when the card says more than the tab does: its name is cut, it is an
  // icon, or another open tab has the same name. An icon's card comes sooner.
  const cardDelays = new Map<string, number>()
  const namesakes = tabFolderLabels(tabs)
  if (home) {
    drawn.push({
      tab: home,
      width: layout.homeWidth,
      iconOnly: layout.homeCollapsed,
      hoverClose: false,
      tight: 0,
      name: home.title,
    })
    if (layout.homeCollapsed) cardDelays.set(home.id, HOVER_CARD_ICON_DELAY_MS)
  }
  for (const shown of layout.shown) {
    const tab = tabs.find((candidate) => candidate.id === shown.id)
    if (!tab) continue
    // A name short of room is handed to the tab already cut (fitTabName): the
    // extension goes first, then whole characters from the end. A background
    // name in two or three characters' room carries no "…" — the mark would
    // cost one of them; the current tab, and a name with room to spare, do.
    let name = tab.title
    // the whiteboard badge is 18px where every other icon is 16
    const room = shown.nameRoom - (tab.kind === 'whiteboard' ? 2 : 0)
    if (shown.mode === 'full' && renaming?.id !== tab.id)
      name = fitTabName(
        tab.title,
        room - 0.25,
        (text) => nameWidth(text, font),
        tab.active || room >= TAB_ELLIPSIS_ROOM,
      )
    // a first character wider than the room (an emoji) leaves the icon alone
    const iconOnly = shown.mode === 'icon' || name === ''
    drawn.push({
      tab,
      width: shown.width,
      iconOnly,
      hoverClose: shown.closeOnHover,
      tight: shown.tight,
      name,
    })
    if (iconOnly) cardDelays.set(tab.id, HOVER_CARD_ICON_DELAY_MS)
    else if (nameWidth(tab.title, font) > room || namesakes.has(tab.id))
      cardDelays.set(tab.id, HOVER_CARD_DELAY_MS)
  }
  // A rename box needs a tab with room for it, which is why a rename switches
  // to its tab first (beginRename). Should the tab stop being the current one
  // while the box is open and end up an icon, or in the list, the box closes.
  const renamingDrawn = renaming ? drawn.find((item) => item.tab.id === renaming.id) : undefined
  const renameHasRoom = !renaming || (renamingDrawn !== undefined && !renamingDrawn.iconOnly)
  useEffect(() => {
    if (renameHasRoom) return
    renamingRef.current = null
    setRenaming(null)
  }, [renameHasRoom])

  const drawnRef = useRef({
    ids: [] as string[],
    key: '',
    lastPlaceId: null as string | null,
    cardDelays,
  })
  drawnRef.current = {
    ids: drawn.map((item) => item.tab.id),
    key: drawn.map((item) => `${item.tab.id}:${item.width}`).join('|'),
    lastPlaceId: layout.lastPlaceId,
    cardDelays,
  }

  /**
   * Take the drag geometry from the strip as it now stands: where the grabbed
   * tab is drawn, every drawn tab's rectangle, and how far it may travel. False
   * when the grabbed tab is not on the strip.
   */
  const sampleDrag = (drag: DragInfo): boolean => {
    const strip = stripRef.current
    const from = drawnRef.current.ids.indexOf(drag.id)
    if (!strip || from < 1) return false
    // a width change still easing would be measured part-way: end it first
    strip.dataset.resizing = ''
    const rects = tabRects()
    const lastDrawn = rects.length - 1
    const { lastPlaceId: picked } = drawnRef.current
    drag.from = from
    drag.target = from
    drag.lefts = rects.map((r) => r.left)
    drag.widths = rects.map((r) => r.width)
    drag.gap = rects.length > 1 ? rects[1]!.left - (rects[0]!.left + rects[0]!.width) : 0
    // the tab picked from the list holds the last place; the others reorder ahead of it
    drag.last = picked !== null && picked !== drag.id ? lastDrawn - 1 : lastDrawn
    drag.layoutKey = drawnRef.current.key
    return true
  }

  // ---- hover card: the whole name, once the pointer rests on a tab that does not show it ----
  //
  // The card is a window the main process shows (the editors cover anything
  // this page draws below the strip); the strip only says when. It waits for
  // the pointer to rest — less long on a tab that is its icon alone — changes
  // at once from one tab to the next, and goes the moment anything is pressed.
  // A pointer crossing the strip rests nowhere, so nothing flickers on the way.
  // Only real pointer movement arms it, so a tab that slides under a resting
  // pointer (a keyboard switch) shows nothing.
  const cardAvailable = typeof window.aiOfficeTabs.showHoverCard === 'function'
  const hoverRef = useRef({
    /** the tab the pointer was last seen on */
    over: undefined as string | undefined,
    shown: false,
    showTimer: undefined as number | undefined,
    hideTimer: undefined as number | undefined,
  })
  const hideCard = useCallback((): void => {
    const hover = hoverRef.current
    window.clearTimeout(hover.showTimer)
    window.clearTimeout(hover.hideTimer)
    if (!hover.shown) return
    hover.shown = false
    window.aiOfficeTabs.hideHoverCard?.()
  }, [])
  const trackHover = (event: ReactPointerEvent<HTMLDivElement>): void => {
    if (!cardAvailable || dragRef.current) return
    const hover = hoverRef.current
    const element = (event.target as HTMLElement).closest<HTMLElement>('.tab-item')
    const id = element?.dataset.tabId
    if (id === hover.over) return
    hover.over = id
    window.clearTimeout(hover.showTimer)
    window.clearTimeout(hover.hideTimer)
    const delay = id ? drawnRef.current.cardDelays.get(id) : undefined
    if (!element || !id || delay === undefined || renamingRef.current?.id === id) {
      // between two tabs, on "+", or on a tab that shows its whole name: time
      // to reach the next tab before the card goes
      if (hover.shown) hover.hideTimer = window.setTimeout(hideCard, HOVER_CARD_LEAVE_MS)
      return
    }
    const show = (): void => {
      const tab = tabsRef.current.find((candidate) => candidate.id === id)
      if (!tab || !element.isConnected || hoverRef.current.over !== id) return
      const rect = element.getBoundingClientRect()
      hoverRef.current.shown = true
      window.aiOfficeTabs.showHoverCard(id, rect.left, rect.right)
    }
    // already up for a neighbour: change at once; otherwise wait for the pointer to rest
    if (hover.shown) show()
    else hover.showTimer = window.setTimeout(show, delay)
  }
  const leaveStrip = (): void => {
    hoverRef.current.over = undefined
    hideCard()
  }
  // ---- presses: a double-click belongs to the tab its first press landed on ----
  //
  // Pressing a background tab makes it the current one, and the current tab is
  // wider: the strip re-arranges between the two presses of a double-click. The
  // second press can then fall on that tab's own ×, on a neighbour, or on "+" —
  // and a double-click meant to rename the tab closed it instead. So the second
  // press is never taken for what happens to be under the pointer by then: it
  // goes to the tab the first press chose. (A run of presses that began on a ×
  // is a run of closes, and stays one.)
  const pressRef = useRef({
    pointerType: 'mouse',
    pointerId: 1,
    /** the tab whose body the first press of this multi-click landed on */
    tabId: null as string | null,
    /** this press was handed to that tab: the click it ends in is not for what is under it */
    swallow: false,
  })
  /** any press on the bar takes the card down, and the pressed tab does not bring it back */
  const pressBar = (event: ReactPointerEvent<HTMLDivElement>): void => {
    pressRef.current.pointerType = event.pointerType
    pressRef.current.pointerId = event.pointerId
    hoverRef.current.over = (event.target as HTMLElement).closest<HTMLElement>('.tab-item')?.dataset
      .tabId
    hideCard()
  }
  /** runs ahead of every handler on the bar: where a multi-click began, and whose its later presses are */
  const guardPress = (event: ReactMouseEvent<HTMLDivElement>): void => {
    if (event.button !== 0) return
    const press = pressRef.current
    const target = event.target as HTMLElement
    const { began, verdict } = judgePress(press.tabId, {
      count: event.detail,
      tabId: target.closest<HTMLElement>('.tab-item')?.dataset.tabId ?? null,
      onClose: target.closest('.tab-close') !== null,
      inRename: target.closest('.tab-rename-input') !== null,
    })
    press.tabId = began
    press.swallow = verdict.kind === 'redirect'
    if (verdict.kind !== 'redirect') return
    event.preventDefault()
    event.stopPropagation()
    if (!verdict.rename) return
    const tab = tabsRef.current.find((candidate) => candidate.id === verdict.tabId)
    if (tab) beginRename(tab)
  }
  const guardClick = (event: ReactMouseEvent<HTMLDivElement>): void => {
    if (!pressRef.current.swallow) return
    event.preventDefault()
    event.stopPropagation()
  }
  /** a press on a tab: it becomes the current one at once, and may turn into a drag */
  const pressTab = (tab: TabSummary, index: number, pointerId: number, clientX: number): void => {
    // Chrome-style: pressing a tab activates it immediately, so
    // activation never depends on the click that a drag would eat
    if (!tab.active) void window.aiOfficeTabs.activate(tab.id)
    if (tab.id === 'home') return
    const strip = stripRef.current
    if (!strip) return
    const rects = tabRects()
    const band = strip.getBoundingClientRect()
    dragRef.current = {
      pointerId,
      id: tab.id,
      from: index,
      startX: clientX,
      lefts: rects.map((r) => r.left),
      widths: rects.map((r) => r.width),
      gap: 0,
      last: rects.length - 1,
      // sampled again, settled, the moment the drag really starts
      layoutKey: '',
      stripTop: band.top,
      stripBottom: band.bottom,
      target: index,
      started: false,
      tearing: false,
      torn: false,
    }
    strip.setPointerCapture(pointerId)
  }
  // the card points at one tab in one place: when the strip rearranges, it goes
  const drawnKey = drawnRef.current.key
  useEffect(() => hideCard(), [drawnKey, hideCard])
  useEffect(() => hideCard, [hideCard])

  // With the strip full the gutter is the only place that drags the window, and a
  // blank 48px is hard to find (genoffice#2930): it shows a grip while that is so.
  // Full means some tab is already cut, or less than a gutter's width of blank
  // is left between the last tab and the strip's end ("+" sits in that blank).
  const stripFull =
    stripWidth > 0 && (layout.squeezed || stripWidth - layout.used + STRIP_PADDING < DRAG_GUTTER_PX)
  const collapsedCount = layout.hidden.length
  // The number beside the list button is how many tabs are open (Home is not
  // one): the button opens the list of all of them, so a number there reads as
  // their total. It is shown only while some of them are not on the strip.
  const openCount = layout.shown.length + collapsedCount
  const tabCount = t('tabListCount', { n: openCount, m: collapsedCount })

  return (
    <div
      className="tab-bar"
      onPointerDownCapture={pressBar}
      onMouseDownCapture={guardPress}
      onClickCapture={guardClick}
      onPointerEnter={() => {
        pointerInBarRef.current = true
      }}
      onPointerLeave={() => {
        pointerInBarRef.current = false
        releaseHold()
      }}
    >
      <div className="tab-bar-drag-spacer" />
      {!IS_MAC && (
        <button
          className="tab-app-menu-btn"
          title={t('appMenu')}
          aria-label={t('appMenu')}
          onClick={(event) => {
            const rect = event.currentTarget.getBoundingClientRect()
            void window.aiOfficeTabs.showAppMenu(Math.round(rect.left), Math.round(rect.bottom))
          }}
        >
          <svg width="18" height="18" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <path
              d="M4 7h16M4 12h16M4 17h16"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
            />
          </svg>
        </button>
      )}
      <div
        className={`tab-strip ${dragVisual ? 'dragging' : ''} ${dockX !== null ? 'dock-target' : ''}`}
        ref={stripRef}
        // held after a close: widths change at once, so the next × is there for the next press
        data-holding={holding ? '' : undefined}
        // the strip, not the grabbed tab, owns the pointer capture: a torn-off
        // tab's element unmounts mid-gesture, and the moves must keep coming
        onPointerMove={(event) => {
          trackHover(event)
          handleDragMove(event)
        }}
        onPointerLeave={leaveStrip}
        onPointerUp={(event) => finishDrag(event.pointerId, true)}
        onPointerCancel={(event) => finishDrag(event.pointerId, false)}
        onLostPointerCapture={(event) => finishDrag(event.pointerId, false)}
      >
        {dockX !== null && (
          <div className="tab-dock-indicator" style={{ left: dockX }} aria-hidden="true" />
        )}
        {drawn.map(({ tab, width, iconOnly, hoverClose, tight, name }, index) => {
          // live transforms: the grabbed tab tracks the pointer; tabs between
          // the origin and the current target slide aside by the grabbed width
          const style: CSSProperties & { '--tab-tight'?: number } = { width }
          if (tight > 0) style['--tab-tight'] = Number(tight.toFixed(3))
          if (dragVisual) {
            if (dragVisual.id === tab.id) {
              style.transform = `translateX(${dragVisual.dx}px)`
            } else if (dragVisual.target <= index && index < dragVisual.from) {
              style.transform = `translateX(${dragVisual.shift}px)`
            } else if (dragVisual.from < index && index <= dragVisual.target) {
              style.transform = `translateX(-${dragVisual.shift}px)`
            }
          }
          return (
            <div
              key={tab.id}
              data-tab-id={tab.id}
              data-docs-drop-tab-id={tab.kind === 'docs' ? tab.id : undefined}
              className={`tab-item ${tab.kind === 'home' ? 'tab-home' : ''} ${tab.active ? 'active' : ''} ${tab.dormant ? 'tab-dormant' : ''} ${tab.loading ? 'tab-loading' : ''} ${iconOnly ? 'tab-icon-only' : ''} ${hoverClose ? 'tab-hover-close' : ''} ${dragVisual?.id === tab.id ? 'drag-source' : ''}`}
              // long file names are cut in the strip — the hover card has the
              // whole name; without it (a preload that predates the card) the
              // plain tooltip has the name and where the file is
              title={
                cardAvailable
                  ? undefined
                  : tab.dormant
                    ? `${formatTabTooltip(tab)} (${t('tabSleeping')})`
                    : formatTabTooltip(tab)
              }
              style={style}
              onContextMenu={(event) => {
                event.preventDefault()
                if (tab.id === 'home') return
                void window.aiOfficeTabs.showTabMenu(
                  tab.id,
                  Math.round(event.clientX),
                  Math.round(event.clientY),
                )
              }}
              onAuxClick={(event) => {
                if (event.button !== 1 || !tab.closable) return
                event.preventDefault()
                closeWithPointer(tab, false)
              }}
              onMouseDown={(event) => {
                // middle button: stop Chromium's autoscroll on the scrollable
                // strip so the tab is still under the pointer at auxclick
                if (event.button === 1) {
                  event.preventDefault()
                  return
                }
                if (event.button !== 0) return
                if ((event.target as HTMLElement).closest('.tab-close')) return
                if ((event.target as HTMLElement).closest('.tab-rename-input')) return
                // The second press of a double-click that began on this tab
                // renames it (guardPress has already turned away a second press
                // meant for another tab). The strip captures the pointer for
                // dragging, which retargets the derived dblclick to the strip,
                // and pointer events carry no click count — hence the mousedown.
                const press = pressRef.current
                if (
                  event.detail === 2 &&
                  press.tabId === tab.id &&
                  tab.id !== 'home' &&
                  tab.filePath
                ) {
                  // the input mounts and autofocuses inside this dispatch; the
                  // default mousedown focus step would blur it straight away
                  event.preventDefault()
                  beginRename(tab)
                  return
                }
                // a mouse press is taken here, where its click count is known;
                // touch and pen are taken on pointerdown (their mousedown comes
                // only after the finger lifts)
                if (press.pointerType === 'mouse')
                  pressTab(tab, index, press.pointerId, event.clientX)
              }}
              onPointerDown={(event) => {
                if (event.button !== 0 || event.pointerType === 'mouse') return
                if ((event.target as HTMLElement).closest('.tab-close')) return
                if ((event.target as HTMLElement).closest('.tab-rename-input')) return
                pressTab(tab, index, event.pointerId, event.clientX)
              }}
            >
              {/* highlight plate behind the content — hover capsule / active white body */}
              <span className="tab-plate" aria-hidden="true" />
              <span className="tab-icon">{tabIcon(tab)}</span>
              {renaming?.id === tab.id && !iconOnly ? (
                <input
                  className="tab-rename-input"
                  autoFocus
                  value={renaming.value}
                  aria-label={t('rename')}
                  spellCheck={false}
                  onClick={(event) => event.stopPropagation()}
                  onDoubleClick={(event) => event.stopPropagation()}
                  onPointerDown={(event) => event.stopPropagation()}
                  onChange={(event) => setRenaming({ id: tab.id, value: event.target.value })}
                  onKeyDown={(event) => {
                    // Enter that confirms an IME candidate is not a commit (Home's rename does the same)
                    if (event.nativeEvent.isComposing) return
                    if (event.key === 'Enter') commitRename()
                    else if (event.key === 'Escape') {
                      renamingRef.current = null
                      setRenaming(null)
                    }
                  }}
                  onBlur={commitRename}
                />
              ) : (
                <>
                  {/* the strip draws as much of the name as fits, or none of it;
                      a screen reader gets the whole name, and only that one */}
                  <span className="tab-full-name">{tab.title}</span>
                  <span className="tab-title" aria-hidden="true">
                    {name}
                  </span>
                </>
              )}
              {/* a background tab too narrow for its icon, one character and the
                  button keeps the button off: it is closed once current, by
                  middle click, or from its menu */}
              {tab.closable && !iconOnly && (tab.active || hoverClose) && (
                <button
                  className="tab-close"
                  title={t('closeTab')}
                  aria-label={t('closeTab')}
                  onClick={(event) => {
                    event.stopPropagation()
                    closeWithPointer(tab, true)
                  }}
                >
                  ×
                </button>
              )}
            </div>
          )
        })}
        <button
          className="tab-new-btn"
          title={t('newTab')}
          aria-label={t('newTab')}
          onClick={(event) => {
            const rect = event.currentTarget.getBoundingClientRect()
            void window.aiOfficeTabs.showNewMenu(Math.round(rect.left), Math.round(rect.bottom))
          }}
        >
          <svg width="14" height="14" viewBox="0 0 24 24" aria-hidden="true">
            <path
              d="M12 4.286v15.429M4.286 12h15.429"
              fill="none"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </button>
      </div>
      <div className={`tab-bar-drag-gutter${stripFull ? ' tab-bar-drag-gutter-grip' : ''}`} />
      {/* version history for the active tab's file — the explicit entry point
          for every app (the tab context menu carries the same action); the
          docs app keeps its own ribbon button and full pane (2026-12-24) */}
      {activeTab?.filePath && (
        <button
          className="tab-versions-btn"
          title={t('versionsTitle')}
          aria-label={t('versionsTitle')}
          onClick={() => window.genofficeVersions.toggle()}
        >
          {/* clock with a rewind arrow: version history */}
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" aria-hidden="true">
            <path
              d="M12 7.5v4.5l3.2 1.9"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
            <path
              d="M20.5 12a8.5 8.5 0 1 1-2.6-6.1"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
            />
            <path
              d="M18.4 2.6v3.6h-3.6"
              stroke="currentColor"
              strokeWidth="1.5"
              strokeLinecap="round"
              strokeLinejoin="round"
            />
          </svg>
        </button>
      )}
      <VoiceTabButton />
      <button
        className={`tab-overflow-btn${collapsedCount > 0 ? ' tab-overflow-btn-count' : ''}`}
        title={collapsedCount > 0 ? tabCount : t('tabList')}
        aria-label={collapsedCount > 0 ? `${t('tabList')}: ${tabCount}` : t('tabList')}
        onClick={(event) => {
          const rect = event.currentTarget.getBoundingClientRect()
          void window.aiOfficeTabs.showMenu(
            Math.round(rect.left),
            Math.round(rect.bottom),
            layout.hidden,
          )
        }}
      >
        {/* window-with-tab-bar glyph: slanted tab cells above a full-width
            header divider (from design asset tab.svg) */}
        <svg width="20" height="20" viewBox="0 0 24 24" fill="none" aria-hidden="true">
          <path
            d="M21 4H3C2.44772 4 2 4.44772 2 5V19C2 19.5523 2.44772 20 3 20H21C21.5523 20 22 19.5523 22 19V5C22 4.44772 21.5523 4 21 4Z"
            stroke="currentColor"
            strokeWidth="1.5"
            strokeLinejoin="round"
          />
          <path
            d="M11.5 9.5H22M11.5 9.5L9.5 4M17.5 9.5L15.5 4M2 19V8.5M22 19V8.5M4.5 20H19.5"
            stroke="currentColor"
            strokeWidth="1.5"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
        {/* some tabs are only in this list: say how many tabs there are in all */}
        {collapsedCount > 0 && <span className="tab-overflow-count">{openCount}</span>}
      </button>
      <div className="tab-bar-caption-spacer" />
    </div>
  )
}
