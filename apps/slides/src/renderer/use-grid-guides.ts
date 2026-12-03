import { useCallback, useRef, useState } from 'react'
import type { DeckViewSettings, InheritedGuides, ViewGuide } from '../shared/ipc'

export const NO_INHERITED_GUIDES: InheritedGuides = { layout: [], master: [] }

/** PowerPoint opens a deck that lists no guides with one through each centre */
const CENTRE_GUIDES: ViewGuide[] = [
  { axis: 'v', pos: 0.5 },
  { axis: 'h', pos: 0.5 },
]
/** a twelfth of an inch on a 13.33in slide */
const DEFAULT_SPACING = 76200 / 12192000

// Gridlines, Guides on/off and Smart Guides are not in the file: PowerPoint keeps them with the app
const APP_KEY = 'ai-slides-grid-prefs'

interface AppPrefs {
  showGrid: boolean
  showGuides: boolean
  smartGuides: boolean
}

function loadPrefs(): AppPrefs {
  try {
    const raw = JSON.parse(localStorage.getItem(APP_KEY) ?? '{}') as Partial<AppPrefs>
    return {
      showGrid: raw.showGrid === true,
      showGuides: raw.showGuides === true,
      smartGuides: raw.smartGuides !== false,
    }
  } catch {
    return { showGrid: false, showGuides: false, smartGuides: true }
  }
}

function savePrefs(prefs: AppPrefs): void {
  try {
    localStorage.setItem(APP_KEY, JSON.stringify(prefs))
  } catch {
    /* a full store only loses the preference */
  }
}

/** How far past the last guide of its orientation PowerPoint puts a new one: 12.5 pt. */
export const GUIDE_STEP_EMU = 158750

/**
 * A new guide goes `step` (a fraction of the slide's width or height) past
 * the last guide of its orientation; the first one goes through the centre.
 */
export function newGuidePosition(
  guides: readonly ViewGuide[],
  axis: 'v' | 'h',
  step: number,
): number {
  const last = guides.filter((g) => g.axis === axis).at(-1)
  return last ? Math.min(1, last.pos + step) : 0.5
}

/** grid lines closer than this on screen are thinned out to every 2nd, 3rd… */
const MIN_SCREEN_STEP = 8

/** the distance between drawn grid lines in slide pixels */
export function gridDrawStep(stepPx: number, zoom: number): number {
  if (!(stepPx > 0)) return 0
  const every = Math.max(1, Math.ceil(MIN_SCREEN_STEP / (stepPx * Math.max(zoom, 0.01))))
  return stepPx * every
}

export interface GridOptions {
  snapToGrid: boolean
  gridSpacingEmu: number
  showGrid: boolean
  showGuides: boolean
  smartGuides: boolean
}

const DEFAULT_KEY = 'ai-slides-grid-default'

/** Set as Default: the snap and spacing new blank decks start with; null keeps the template's. Per install. */
export function defaultNewGrid(): { snapToGrid: boolean; gridSpacingEmu: number } | null {
  try {
    const v = JSON.parse(localStorage.getItem(DEFAULT_KEY) ?? 'null') as {
      snapToGrid?: unknown
      gridSpacingEmu?: unknown
    } | null
    if (
      v &&
      typeof v.snapToGrid === 'boolean' &&
      typeof v.gridSpacingEmu === 'number' &&
      v.gridSpacingEmu > 0
    )
      return { snapToGrid: v.snapToGrid, gridSpacingEmu: v.gridSpacingEmu }
  } catch {
    /* unreadable entry: new decks keep the template's grid */
  }
  return null
}

export function saveDefaultNewGrid(grid: { snapToGrid: boolean; gridSpacingEmu: number }): void {
  try {
    localStorage.setItem(DEFAULT_KEY, JSON.stringify(grid))
  } catch {
    /* a full store only loses the default */
  }
}

export interface GridGuides {
  showGrid: boolean
  showGuides: boolean
  smartGuides: boolean
  snapToGrid: boolean
  /** fraction of the slide's width */
  gridSpacing: number
  gridSpacingEmu: number
  guides: ViewGuide[]
  /** reads the open deck's settings */
  reload: () => void
  /** a guide being dragged: shown, not yet written */
  previewGuides: (guides: ViewGuide[]) => void
  commitGuides: (guides: ViewGuide[]) => void
  /** `pos` puts the guide where it was dropped; without it the guide goes `step` past the last one */
  addGuide: (axis: 'v' | 'h', pos?: number, step?: number) => void
  deleteGuide: (index: number) => void
  setGuideColor: (index: number, color: string) => void
  /** turns Guides on, as adding one does */
  revealGuides: () => void
  toggleGrid: () => void
  toggleGuides: () => void
  toggleSmartGuides: () => void
  toggleSnapToGrid: () => void
  applyOptions: (options: GridOptions) => void
}

/** Grid and Guides: what the file keeps goes to the deck, the rest to the app's own store */
export function useGridGuides(onChanged: () => void): GridGuides {
  const [prefs, setPrefs] = useState<AppPrefs>(loadPrefs)
  const [view, setView] = useState<Omit<DeckViewSettings, 'guides'>>({
    showGuides: null,
    snapToGrid: false,
    gridSpacing: DEFAULT_SPACING,
    gridSpacingEmu: 76200,
  })
  const [guides, setGuides] = useState<ViewGuide[]>(CENTRE_GUIDES)
  const loadRef = useRef(0)
  const changedRef = useRef(onChanged)
  changedRef.current = onChanged
  const viewRef = useRef(view)
  viewRef.current = view
  const guidesRef = useRef(guides)
  guidesRef.current = guides

  const reload = useCallback(() => {
    const load = ++loadRef.current
    void window.slidesApi
      .getViewSettings()
      .catch(() => null)
      .then((s) => {
        if (loadRef.current !== load || !s) return
        const { guides: fromFile, ...rest } = s
        setView(rest)
        setGuides(fromFile ?? CENTRE_GUIDES)
      })
  }, [])

  const write = useCallback((op: Parameters<typeof window.slidesApi.setViewSettings>[0]) => {
    void window.slidesApi
      .setViewSettings(op)
      .catch(() => false)
      .then((changed) => {
        if (changed) changedRef.current()
      })
  }, [])

  const commitGuides = useCallback(
    (next: ViewGuide[]) => {
      setGuides(next)
      write({ guides: next })
    },
    [write],
  )

  const updatePrefs = useCallback((patch: Partial<AppPrefs>) => {
    setPrefs((p) => {
      const next = { ...p, ...patch }
      savePrefs(next)
      return next
    })
  }, [])

  // an older file that carries the flag opens the way it says; from then on the choice is the app's
  const showGuides = view.showGuides ?? prefs.showGuides
  const setShowGuides = (on: boolean) => {
    setView((v) => ({ ...v, showGuides: null }))
    updatePrefs({ showGuides: on })
  }

  return {
    showGrid: prefs.showGrid,
    smartGuides: prefs.smartGuides,
    showGuides,
    snapToGrid: view.snapToGrid,
    gridSpacing: view.gridSpacing,
    gridSpacingEmu: view.gridSpacingEmu,
    guides,
    reload,
    previewGuides: setGuides,
    commitGuides,
    addGuide: (axis, pos, step = 0) => {
      const next = [
        ...guidesRef.current,
        { axis, pos: pos ?? newGuidePosition(guidesRef.current, axis, step) },
      ]
      setGuides(next)
      setShowGuides(true)
      write({ guides: next })
    },
    deleteGuide: (index) => commitGuides(guidesRef.current.filter((_, i) => i !== index)),
    setGuideColor: (index, color) =>
      commitGuides(guidesRef.current.map((g, i) => (i === index ? { ...g, color } : g))),
    revealGuides: () => setShowGuides(true),
    toggleGrid: () => updatePrefs({ showGrid: !prefs.showGrid }),
    toggleSmartGuides: () => updatePrefs({ smartGuides: !prefs.smartGuides }),
    toggleGuides: () => setShowGuides(!showGuides),
    toggleSnapToGrid: () => {
      const snapToGrid = !viewRef.current.snapToGrid
      setView((v) => ({ ...v, snapToGrid }))
      write({ snapToGrid })
    },
    applyOptions: ({ snapToGrid, gridSpacingEmu, showGrid, showGuides: guidesOn, smartGuides }) => {
      const now = viewRef.current
      const ratio = now.gridSpacingEmu > 0 ? now.gridSpacing / now.gridSpacingEmu : 0
      setView((v) => ({
        ...v,
        snapToGrid,
        gridSpacingEmu,
        gridSpacing: ratio > 0 ? gridSpacingEmu * ratio : v.gridSpacing,
      }))
      write({ snapToGrid, gridSpacingEmu })
      setView((v) => ({ ...v, showGuides: null }))
      updatePrefs({ showGrid, showGuides: guidesOn, smartGuides })
    },
  }
}
