/**
 * Print dialog modeled on PowerPoint's print sheet: live page preview on the left
 * (the exact pages that will print, built by the shared print-html assembly),
 * range / layout / orientation / framing options on the right. "Print" hands the
 * assembled pages to the system print dialog.
 */
import React, { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { useEscOverlay } from '../esc-overlay'
import type { HandoutPick } from '../../shared/handout-page'
import type { RenderSlide } from '@genoffice/pptx-render'
import { useI18n } from '../i18n/locale'
import {
  buildPrintDocumentHtml,
  defaultPrintOrientation,
  isHandoutLayout,
  printPageCount,
  type PrintLayout,
  type PrintOrientation,
} from '../../shared/print-html'
import { renderSlidesToPngBase64 } from '../export-render'
import { outlineOf } from '../outline'
import { notesMathOf } from '../notes-math'
import type { NotesMath } from '../../shared/notes-math'
import type { CustomShow } from '../slideshow-utils'
import type {
  NotesPageFrames,
  HandoutPageTexts,
  NotesPageText,
  PrintDuplex,
  PrinterInfo,
  PrinterOption,
} from '../../shared/ipc'

type RangeMode = 'all' | 'range' | 'selected' | 'show'

const IS_MAC = navigator.platform.toLowerCase().includes('mac')
/** the escape hatch: hand the job to the OS print dialog instead of printing here */
const PRINT_SYSTEM_DIALOG = '\u0000system-dialog'
const PRINT_DUPLEX_MODES: PrintDuplex[] = ['simplex', 'longEdge', 'shortEdge']

export function PrintDialog({
  slides,
  images,
  current,
  selectedSlides,
  customShows,
  handoutPerPage,
  content,
  covered,
  onHeaderFooter,
  onClose,
  setStatus,
}: {
  /** The whole deck, hidden pages included (the hidden toggle filters at print time) */
  slides: RenderSlide[]
  images: Map<string, HTMLImageElement>
  /** Current page index: what "selected slides" prints when no thumbnail is picked */
  current: number
  /** the slides picked in the thumbnail list */
  selectedSlides: readonly number[]
  customShows: readonly CustomShow[]
  /** changes identity whenever an edit has landed in what is printed: the one thing the preview is rebuilt from */
  content: object
  /** the Header and Footer dialog is open over this one: it stands aside and leaves Escape to it */
  covered: boolean
  onHeaderFooter: () => void
  /** Slides Per Page picked on the Handout Master this session; null when none was */
  handoutPerPage: HandoutPick | null
  onClose: () => void
  setStatus: (s: string) => void
}) {
  useEscOverlay(true)
  const { t } = useI18n()
  const [notes, setNotes] = useState<string[]>([])
  const [notesMaths, setNotesMaths] = useState<NotesMath[][]>([])
  const [notesFrames, setNotesFrames] = useState<NotesPageFrames | null>(null)
  const [notesTexts, setNotesTexts] = useState<NotesPageText[][]>([])
  const [handoutTexts, setHandoutTexts] = useState<HandoutPageTexts | null>(null)
  // a choice made while the pages are still rendering is not replaced by the deck's own
  const picked = useRef({ layout: false })
  const [layout, setLayout] = useState<PrintLayout>('full')
  const [rangeMode, setRangeMode] = useState<RangeMode>('all')
  const [rangeFrom, setRangeFrom] = useState('1')
  const [rangeTo, setRangeTo] = useState(String(slides.length))
  const [showId, setShowId] = useState(customShows[0]?.id ?? '')
  // what was picked by hand; until then each layout shows PowerPoint's own start
  const [pickedOrientation, setOrientation] = useState<PrintOrientation | null>(null)
  const [pickedFrame, setFrame] = useState<boolean | null>(null)
  const [slideNumbers, setSlideNumbers] = useState(true)
  const [includeHidden, setIncludeHidden] = useState(false)
  const [handoutLandscape, setHandoutLandscape] = useState(false)
  const [printing, setPrinting] = useState(false)
  // the printer section: '' = the OS default, a name = that queue, SYSTEM = the OS dialog
  const [printers, setPrinters] = useState<PrinterInfo[]>([])
  const [printDevice, setPrintDevice] = useState(IS_MAC ? PRINT_SYSTEM_DIALOG : '')
  const [printCopies, setPrintCopies] = useState(1)
  const [printCollate, setPrintCollate] = useState(true)
  const [printDuplex, setPrintDuplex] = useState<PrintDuplex>('simplex')
  const [driverOptions, setDriverOptions] = useState<PrinterOption[]>([])
  const [driverChoices, setDriverChoices] = useState<Record<string, string>>({})
  // The slides as pictures, with the addresses the preview shows them by: made together, for
  // one set of slides, and let go together when the next set replaces them or the dialog closes.
  const [bitmaps, setBitmaps] = useState<{
    slides: RenderSlide[]
    pngs: string[]
    urls: string[]
  } | null>(null)
  const bitmapsRef = useRef(bitmaps)
  bitmapsRef.current = bitmaps
  useEffect(
    () => () => {
      for (const url of bitmapsRef.current?.urls ?? []) URL.revokeObjectURL(url)
    },
    [],
  )
  // pictures of other slides than the ones on hand are not shown or printed
  const pngs = bitmaps?.slides === slides ? bitmaps.pngs : null
  const urls = bitmaps?.slides === slides ? bitmaps.urls : null
  // Only the newest printer-options request may fill the dropdowns: a slow
  // answer for an earlier queue must not land after a later selection's.
  const driverOptionsRequest = useRef(0)
  const frameRef = useRef<HTMLIFrameElement | null>(null)
  const paneRef = useRef<HTMLDivElement | null>(null)
  const dialogRef = useRef<HTMLDivElement>(null)
  const previouslyFocused = useRef<HTMLElement | null>(null)

  // Focus the first field on mount; return focus to the opener on unmount
  useEffect(() => {
    previouslyFocused.current = document.activeElement as HTMLElement | null
    const root = dialogRef.current
    if (root && !root.contains(document.activeElement)) {
      root.querySelector<HTMLElement>('input, textarea, select, button')?.focus()
    }
    return () => {
      previouslyFocused.current?.focus?.()
    }
  }, [])

  // One offscreen render of the whole deck on open (print quality, 2x); the same
  // bitmaps feed the preview (as blob URLs) and the print job (as base64).
  useEffect(() => {
    let alive = true
    // the bitmaps stand while the slides are the ones they were made from; the texts are read again
    const stale = bitmapsRef.current?.slides !== slides
    void (async () => {
      try {
        const rendered = stale ? await renderSlidesToPngBase64(slides, images) : null
        const noteTexts = await Promise.all(slides.map((_s, i) => window.slidesApi.getNotes(i)))
        const noteEquations = await Promise.all(
          slides.map((_s, i) => window.slidesApi.getNotesEquations(i)),
        )
        const frames = await window.slidesApi.notesPageFrames()
        const texts = await window.slidesApi.notesPageTexts(slides.map((_s, i) => i))
        const handout = await window.slidesApi.handoutSetup()
        const handoutPages = await window.slidesApi.handoutPageTexts(slides.length)
        if (!alive) return
        setNotesTexts(texts)
        setHandoutTexts(handoutPages)
        // the deck's handout setup is where the dialog starts
        setHandoutLandscape(handout?.orientation === 'landscape')
        // this session's pick on the Handout Master, else what the file's print properties name
        const perPage = handoutPerPage ?? handout?.slidesPerPage
        if (perPage && perPage !== 1 && !picked.current.layout)
          setLayout(perPage === 'outline' ? 'outline' : `handout${perPage}`)
        // a deck without a notes master prints its notes pages as it always has
        setNotesFrames(frames?.fromMaster ? frames.frames : null)
        setNotes(noteTexts)
        setNotesMaths(noteEquations.map(notesMathOf))
        if (!rendered) return
        for (const url of bitmapsRef.current?.urls ?? []) URL.revokeObjectURL(url)
        setBitmaps({
          slides,
          pngs: rendered,
          urls: rendered.map((b64) =>
            URL.createObjectURL(
              new Blob([Uint8Array.from(atob(b64), (c) => c.charCodeAt(0))], { type: 'image/png' }),
            ),
          ),
        })
      } catch (err) {
        if (alive) setStatus(t('appPrintFailed', { error: String(err) }))
      }
    })()
    return () => {
      alive = false
    }
    // `content` says an edit landed; nothing else rebuilds the preview
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [content])

  useEffect(() => {
    if (covered) return
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation()
        onClose()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [onClose, covered])

  useEffect(() => {
    let alive = true
    window.slidesApi
      .listPrinters()
      .then((list) => {
        if (alive) setPrinters(list)
      })
      .catch(() => undefined)
    return () => {
      alive = false
    }
  }, [])

  // an upright sheet unless the handout master is turned; slides start across the page
  const orientation =
    pickedOrientation ??
    (handoutLandscape && (isHandoutLayout(layout) || layout === 'outline')
      ? 'landscape'
      : defaultPrintOrientation(layout))
  const frameAllowed = layout === 'full' || isHandoutLayout(layout)
  const frame = frameAllowed && (pickedFrame ?? isHandoutLayout(layout))
  const numbered = isHandoutLayout(layout) && slideNumbers
  const hasHidden = slides.some((s) => s.hidden)

  /** 0-based deck indices selected by the range options (before the hidden filter); null = not a range */
  const rangeIndices = useMemo<number[] | null>(() => {
    if (rangeMode === 'all') return slides.map((_s, i) => i)
    if (rangeMode === 'selected') {
      const picks = selectedSlides.filter((i) => i >= 0 && i < slides.length)
      return picks.length
        ? [...picks].sort((a, b) => a - b)
        : current < slides.length
          ? [current]
          : []
    }
    if (rangeMode === 'show')
      return (customShows.find((show) => show.id === showId)?.slideIndices ?? []).filter(
        (i) => i >= 0 && i < slides.length,
      )
    const from = Number(rangeFrom)
    const to = Number(rangeTo)
    if (
      !Number.isInteger(from) ||
      !Number.isInteger(to) ||
      from < 1 ||
      to > slides.length ||
      from > to
    )
      return null
    return Array.from({ length: to - from + 1 }, (_v, k) => from - 1 + k)
  }, [rangeMode, rangeFrom, rangeTo, showId, customShows, selectedSlides, slides, current])

  const selected = useMemo(
    () => (rangeIndices ?? []).filter((i) => (includeHidden && hasHidden) || !slides[i].hidden),
    [rangeIndices, includeHidden, hasHidden, slides],
  )
  const rangeInvalid = rangeMode === 'range' && rangeIndices === null
  const outline = useMemo(
    () =>
      layout === 'outline'
        ? selected.map((i) => ({ number: i + 1, ...outlineOf(slides[i]) }))
        : undefined,
    [layout, selected, slides],
  )
  const pageCount = printPageCount(
    selected.length,
    layout,
    outline && { items: outline, orientation },
  )

  const previewHtml = useMemo(() => {
    if (!urls || selected.length === 0) return null
    const first = slides[selected[0]]
    return buildPrintDocumentHtml({
      srcs: selected.map((i) => urls[i]!),
      ratio: first.widthPx / first.heightPx,
      layout,
      notes: selected.map((i) => notes[i] ?? ''),
      notesMaths: selected.map((i) => notesMaths[i] ?? []),
      notesFrames,
      notesTexts: selected.map((i) => notesTexts[i] ?? []),
      handoutTexts,
      orientation,
      frame,
      ...(numbered ? { numbers: selected.map((i) => i + 1) } : {}),
      ...(outline ? { outline } : {}),
      preview: true,
    })
  }, [
    urls,
    selected,
    slides,
    layout,
    notes,
    notesMaths,
    notesFrames,
    notesTexts,
    handoutTexts,
    orientation,
    frame,
    numbered,
    outline,
  ])

  /** Scale the preview document so one page fits the pane width (iframe body zoom) */
  const applyZoom = useCallback(() => {
    const doc = frameRef.current?.contentDocument
    const pane = paneRef.current
    const page = doc?.querySelector('.page') as HTMLElement | null
    if (!doc || !pane || !page) return
    doc.body.style.zoom = ''
    const pageW = page.getBoundingClientRect().width
    if (pageW > 0) doc.body.style.zoom = String(Math.min((pane.clientWidth - 44) / pageW, 1))
  }, [])

  useEffect(() => {
    const pane = paneRef.current
    if (!pane) return
    const ro = new ResizeObserver(applyZoom)
    ro.observe(pane)
    return () => ro.disconnect()
  }, [applyZoom])

  const doPrint = async () => {
    if (!pngs || selected.length === 0 || printing) return
    setPrinting(true)
    try {
      const first = slides[selected[0]]
      const job =
        printDevice === PRINT_SYSTEM_DIALOG
          ? undefined
          : {
              deviceName: printDevice,
              copies: printCopies,
              collate: printCollate,
              duplex: printDuplex,
              driverOptions: driverOptions
                .filter(
                  (g) =>
                    driverChoices[g.name] !== undefined && driverChoices[g.name] !== g.defaultValue,
                )
                .map((g) => ({ name: g.name, value: driverChoices[g.name]! })),
            }
      const r = await window.slidesApi.printSlides({
        pngsBase64: selected.map((i) => pngs[i]),
        widthPx: first.widthPx,
        heightPx: first.heightPx,
        layout,
        ...(layout === 'notes'
          ? {
              notes: selected.map((i) => notes[i] ?? ''),
              notesMaths: selected.map((i) => notesMaths[i] ?? []),
              notesFrames,
              notesTexts: selected.map((i) => notesTexts[i] ?? []),
            }
          : {}),
        orientation,
        ...(isHandoutLayout(layout) || layout === 'outline' ? { handoutTexts } : {}),
        ...(frame ? { frame: true } : {}),
        ...(numbered ? { numbers: selected.map((i) => i + 1) } : {}),
        ...(outline ? { outline } : {}),
        ...(job ? { job } : {}),
      })
      if (r.ok) onClose()
      else if (r.error) setStatus(t('appPrintFailed', { error: r.error }))
      // ok=false without an error = canceled in the system dialog: keep the dialog open
    } finally {
      setPrinting(false)
    }
  }

  const layouts: Array<[PrintLayout, string]> = [
    ['full', t('appPrintLayoutFull')],
    ['handout2', t('appPrintLayoutHandout2')],
    ['handout3', t('appPrintLayoutHandout3')],
    ['handout4', t('appPrintLayoutHandout4')],
    ['handout6', t('appPrintLayoutHandout6')],
    ['handout9', t('appPrintLayoutHandout9')],
    ['notes', t('appPrintLayoutNotes')],
    ['outline', t('appPrintLayoutOutline')],
  ]

  return (
    <div
      className="modal-backdrop"
      style={covered ? { display: 'none' } : undefined}
      onClick={onClose}
    >
      <div
        ref={dialogRef}
        className="modal print-dialog"
        role="dialog"
        aria-modal="true"
        aria-label={t('appPrintTitle')}
        onClick={(e) => e.stopPropagation()}
      >
        <h2>{t('appPrintTitle')}</h2>
        <div className="print-dialog-body">
          <div className="print-preview-pane" ref={paneRef}>
            {previewHtml ? (
              <iframe
                ref={frameRef}
                title={t('appPrintTitle')}
                sandbox="allow-same-origin"
                srcDoc={previewHtml}
                onLoad={applyZoom}
              />
            ) : (
              <div className="print-preview-empty">
                {pngs ? t('appPrintNoPages') : t('appPrintRendering')}
              </div>
            )}
          </div>
          <div className="print-options">
            <fieldset>
              <legend>{t('appPrintRange')}</legend>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'all'}
                  onChange={() => setRangeMode('all')}
                />
                {t('appPrintRangeAll')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  value="range"
                  checked={rangeMode === 'range'}
                  onChange={() => setRangeMode('range')}
                />
                {t('appPrintRangeCustom')}
              </label>
              <div className={`print-range-fromto ${rangeInvalid ? 'invalid' : ''}`}>
                <label>
                  {t('appPrintRangeFrom')}
                  <input
                    type="text"
                    inputMode="numeric"
                    name="print-from"
                    value={rangeFrom}
                    onFocus={() => setRangeMode('range')}
                    onChange={(e) => setRangeFrom(e.target.value)}
                  />
                </label>
                <label>
                  {t('appPrintRangeTo')}
                  <input
                    type="text"
                    inputMode="numeric"
                    name="print-to"
                    value={rangeTo}
                    onFocus={() => setRangeMode('range')}
                    onChange={(e) => setRangeTo(e.target.value)}
                  />
                </label>
              </div>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  value="selected"
                  checked={rangeMode === 'selected'}
                  onChange={() => setRangeMode('selected')}
                />
                {t('appPrintRangeCurrent')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  value="show"
                  disabled={customShows.length === 0}
                  checked={rangeMode === 'show'}
                  onChange={() => setRangeMode('show')}
                />
                {t('appPrintRangeShows')}
              </label>
              <select
                className="print-select"
                name="print-show"
                aria-label={t('appPrintRangeShows')}
                disabled={customShows.length === 0}
                value={showId}
                onChange={(e) => {
                  setShowId(e.target.value)
                  setRangeMode('show')
                }}
              >
                {customShows.map((show) => (
                  <option key={show.id} value={show.id}>
                    {show.name}
                  </option>
                ))}
              </select>
            </fieldset>
            <fieldset>
              <legend>{t('appPrintLayoutGroup')}</legend>
              {layouts.map(([k, label]) => (
                <label key={k} className="print-radio">
                  <input
                    type="radio"
                    name="print-layout"
                    value={k}
                    checked={layout === k}
                    onChange={() => {
                      picked.current.layout = true
                      setLayout(k)
                    }}
                  />
                  {label}
                </label>
              ))}
            </fieldset>
            <fieldset>
              <legend>{t('appPrintOrientation')}</legend>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-orientation"
                  value="portrait"
                  checked={orientation === 'portrait'}
                  onChange={() => setOrientation('portrait')}
                />
                {t('appPrintPortrait')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-orientation"
                  value="landscape"
                  checked={orientation === 'landscape'}
                  onChange={() => setOrientation('landscape')}
                />
                {t('appPrintLandscape')}
              </label>
            </fieldset>
            <fieldset>
              <label className="print-radio">
                <input
                  type="checkbox"
                  name="print-hidden"
                  disabled={!hasHidden}
                  checked={includeHidden && hasHidden}
                  onChange={(e) => setIncludeHidden(e.target.checked)}
                />
                {t('appPrintHidden')}
              </label>
              <label className="print-radio">
                <input
                  type="checkbox"
                  name="print-frame"
                  disabled={!frameAllowed}
                  checked={frame}
                  onChange={(e) => setFrame(e.target.checked)}
                />
                {t('appPrintFrame')}
              </label>
              <label className="print-radio">
                <input
                  type="checkbox"
                  name="print-numbers"
                  disabled={!isHandoutLayout(layout)}
                  checked={numbered}
                  onChange={(e) => setSlideNumbers(e.target.checked)}
                />
                {t('appPrintSlideNumbers')}
              </label>
              <button type="button" name="print-header-footer" onClick={onHeaderFooter}>
                {t('appPrintHeaderFooter')}
              </button>
            </fieldset>
            <fieldset>
              <legend>{t('appPrintPrinter')}</legend>
              <select
                className="print-select"
                value={printDevice}
                onChange={(e) => {
                  const device = e.target.value
                  setPrintDevice(device)
                  setDriverChoices({})
                  setDriverOptions([])
                  // Bumped on every switch (including the system-dialog entry),
                  // so a pending request for an earlier queue can never fill the
                  // groups of the queue selected now.
                  const request = ++driverOptionsRequest.current
                  if (device && device !== PRINT_SYSTEM_DIALOG && IS_MAC) {
                    void window.slidesApi
                      .printerOptions(device)
                      .then((groups) => {
                        if (request === driverOptionsRequest.current) setDriverOptions(groups)
                      })
                      .catch(() => {
                        if (request === driverOptionsRequest.current) setDriverOptions([])
                      })
                  }
                }}
              >
                <option value="">{t('appPrintDefaultPrinter')}</option>
                {printers.map((p) => (
                  <option key={p.name} value={p.name}>
                    {p.displayName}
                  </option>
                ))}
                <option value={PRINT_SYSTEM_DIALOG}>{t('appPrintSystemDialog')}</option>
              </select>
              {printDevice !== PRINT_SYSTEM_DIALOG && (
                <>
                  <div className="print-copies-row">
                    <label>
                      {t('appPrintCopies')}
                      <input
                        type="number"
                        className="print-range-input"
                        min={1}
                        max={999}
                        value={printCopies}
                        onChange={(e) =>
                          setPrintCopies(
                            Math.min(999, Math.max(1, Math.round(Number(e.target.value)) || 1)),
                          )
                        }
                      />
                    </label>
                    <label className="print-radio">
                      <input
                        type="checkbox"
                        checked={printCollate}
                        disabled={printCopies < 2}
                        onChange={(e) => setPrintCollate(e.target.checked)}
                      />
                      {t('appPrintCollate')}
                    </label>
                  </div>
                  <label className="print-radio">
                    {t('appPrintDuplex')}
                    <select
                      className="print-select"
                      value={printDuplex}
                      onChange={(e) => setPrintDuplex(e.target.value as PrintDuplex)}
                    >
                      {PRINT_DUPLEX_MODES.map((m) => (
                        <option key={m} value={m}>
                          {t(
                            m === 'simplex'
                              ? 'appPrintDuplexOff'
                              : m === 'longEdge'
                                ? 'appPrintDuplexLong'
                                : 'appPrintDuplexShort',
                          )}
                        </option>
                      ))}
                    </select>
                  </label>
                  {driverOptions.map((group) => (
                    <label key={group.name} className="print-radio">
                      {group.translation}
                      <select
                        className="print-select"
                        value={driverChoices[group.name] ?? group.defaultValue ?? group.values[0]}
                        onChange={(e) =>
                          setDriverChoices((c) => ({ ...c, [group.name]: e.target.value }))
                        }
                      >
                        {group.values.map((v) => (
                          <option key={v} value={v}>
                            {v}
                          </option>
                        ))}
                      </select>
                    </label>
                  ))}
                </>
              )}
            </fieldset>
            <div className="print-page-count">
              {selected.length > 0 ? t('appPrintPageCount', { n: pageCount }) : ''}
            </div>
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('appSettingsCancel')}</button>
          <button
            className="primary"
            disabled={!pngs || selected.length === 0 || printing}
            onClick={() => void doPrint()}
          >
            {printing ? t('appPrintProgress') : t('appPrintTitle')}
          </button>
        </div>
      </div>
    </div>
  )
}
