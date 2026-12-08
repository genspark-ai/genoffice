import { useEffect, useLayoutEffect, useRef, useState, type ReactElement } from 'react'
import type { MeasurementUnit } from '@genoffice/ui/measurement'
import { useMeasurementUnit } from '@genoffice/ui/use-measurement-unit'

import { useI18n } from './i18n/locale'
import { pageGrid, parseCellRef, rulerTicks } from './page-layout-view'
import type { PrintPage } from './print-paginate'

/// One laid-out sheet for the view: the print pipeline's pages and the paper
/// they are on.
export interface PageLayoutBuild {
  readonly html: string
  readonly pages: readonly PrintPage[]
  readonly paper: { readonly widthIn: number; readonly heightIn: number }
  readonly margins: {
    readonly left: number
    readonly right: number
    readonly top: number
    readonly bottom: number
  }
}

export type PageLayoutResult =
  | { readonly ok: true; readonly build: PageLayoutBuild }
  | { readonly ok: false; readonly message: string }

/// The page desk's colours come from the app's theme tokens; the pages
/// themselves stay white paper, as printed.
const TOKENS = [
  '--sheets-page-layout-bg',
  '--sheets-page-shadow',
  '--sheets-ruler-bg',
  '--sheets-ruler-margin',
  '--sheets-ruler-ink',
  '--accent',
  '--accent-soft',
] as const

function tokenValues(): Record<(typeof TOKENS)[number], string> {
  const style = getComputedStyle(document.documentElement)
  return Object.fromEntries(
    TOKENS.map((name) => [name, style.getPropertyValue(name).trim()]),
  ) as Record<(typeof TOKENS)[number], string>
}

/**
 * View ▸ Page Layout: the active sheet as printed pages, over the grid. A
 * click selects a cell (edit it in the formula bar), a double-click goes back
 * to Normal on it, and the header or footer band opens Header & Footer.
 */
export function PageLayoutView({
  result,
  zoomPercent,
  showRuler,
  showGridlines,
  activeCell,
  getCanvas,
  onSelectCell,
  onOpenCell,
  onEditHeaderFooter,
}: {
  /// null while the first layout is being made
  readonly result: PageLayoutResult | null
  readonly zoomPercent: number
  readonly showRuler: boolean
  /// View ▸ Gridlines: drawn on the pages for the screen only, as Excel does
  readonly showGridlines: boolean
  readonly activeCell: { row: number; column: number } | null
  /// the grid canvas the view covers, leaving the formula bar and sheet tabs free
  readonly getCanvas: () => HTMLElement | null
  readonly onSelectCell: (row: number, column: number) => void
  readonly onOpenCell: (row: number, column: number) => void
  readonly onEditHeaderFooter: () => void
}): ReactElement {
  const { t } = useI18n()
  // the ruler reads in the app-wide unit (Settings ▸ General)
  const unit = useMeasurementUnit()
  const frameRef = useRef<HTMLIFrameElement>(null)
  const [box, setBox] = useState<{ left: number; top: number; width: number; height: number }>({
    left: 0,
    top: 0,
    width: 0,
    height: 0,
  })
  const scrollRef = useRef<{ left: number; top: number }>({ left: 0, top: 0 })
  const handlers = useRef({ onSelectCell, onOpenCell, onEditHeaderFooter })
  handlers.current = { onSelectCell, onOpenCell, onEditHeaderFooter }
  const labels = { header: t('appPageLayoutAddHeader'), footer: t('appPageLayoutAddFooter') }

  // follow the grid canvas: the ribbon, the AI panel and the window move it
  useLayoutEffect(() => {
    const measure = () => {
      const canvas = getCanvas()
      if (!canvas) return
      const rect = canvas.getBoundingClientRect()
      setBox((prev) =>
        prev.left === rect.left &&
        prev.top === rect.top &&
        prev.width === rect.width &&
        prev.height === rect.height
          ? prev
          : { left: rect.left, top: rect.top, width: rect.width, height: rect.height },
      )
    }
    measure()
    const canvas = getCanvas()
    const observer = new ResizeObserver(measure)
    if (canvas) observer.observe(canvas)
    window.addEventListener('resize', measure)
    const timer = window.setInterval(measure, 500)
    return () => {
      observer.disconnect()
      window.removeEventListener('resize', measure)
      window.clearInterval(timer)
    }
  }, [getCanvas])

  const build = result?.ok ? result.build : null

  // dress the printed pages for the screen once the frame has them
  useEffect(() => {
    const frame = frameRef.current
    if (!frame || !build) return
    const dress = () => {
      const doc = frame.contentDocument
      if (!doc?.body) return
      const tokens = tokenValues()
      let style = doc.getElementById('pl-screen')
      if (!style) {
        style = doc.createElement('style')
        style.id = 'pl-screen'
        doc.head.appendChild(style)
      }
      style.textContent = screenCss(tokens, zoomPercent, showRuler, showGridlines)
      const cells = pageGrid(build.pages)
      const pages = [...doc.querySelectorAll<HTMLElement>('body > .page')]
      pages.forEach((page, index) => {
        const cell = cells[index]
        if (cell) {
          page.style.gridRow = String(cell.row)
          page.style.gridColumn = String(cell.column)
        }
        if (page.dataset.dressed === '1') return
        page.dataset.dressed = '1'
        const printed = [...page.querySelectorAll<HTMLElement>('.hf')]
        page.append(
          hfZone(
            doc,
            'header',
            build.margins.top,
            !printed.some((hf) => hf.style.top !== ''),
            labels.header,
          ),
          hfZone(
            doc,
            'footer',
            build.margins.bottom,
            !printed.some((hf) => hf.style.bottom !== ''),
            labels.footer,
          ),
        )
      })
      for (const page of pages) dressRulers(page, unit, build)
      doc.scrollingElement?.scrollTo(scrollRef.current.left, scrollRef.current.top)
    }
    const onScroll = () => {
      const scroller = frame.contentDocument?.scrollingElement
      if (scroller) scrollRef.current = { left: scroller.scrollLeft, top: scroller.scrollTop }
    }
    const cellAt = (target: EventTarget | null) =>
      parseCellRef((target as Element | null)?.closest?.('[data-rc]')?.getAttribute('data-rc'))
    const onClick = (event: MouseEvent) => {
      const target = event.target as Element | null
      if (target?.closest?.('.pl-hf')) {
        handlers.current.onEditHeaderFooter()
        return
      }
      const cell = cellAt(target)
      if (cell) handlers.current.onSelectCell(cell.row, cell.column)
    }
    const onDoubleClick = (event: MouseEvent) => {
      const cell = cellAt(event.target)
      if (cell) handlers.current.onOpenCell(cell.row, cell.column)
    }
    const wire = () => {
      dress()
      const doc = frame.contentDocument
      doc?.addEventListener('scroll', onScroll)
      doc?.addEventListener('click', onClick)
      doc?.addEventListener('dblclick', onDoubleClick)
    }
    if (
      frame.contentDocument?.readyState === 'complete' &&
      frame.contentDocument.body?.childElementCount
    )
      wire()
    frame.addEventListener('load', wire)
    return () => {
      frame.removeEventListener('load', wire)
      const doc = frame.contentDocument
      doc?.removeEventListener('scroll', onScroll)
      doc?.removeEventListener('click', onClick)
      doc?.removeEventListener('dblclick', onDoubleClick)
    }
    // labels are read when the pages are dressed; `t` must stay out of the deps
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [build, zoomPercent, showRuler, showGridlines, unit])

  // the active cell, outlined where it prints (title rows can print it twice)
  useEffect(() => {
    const doc = frameRef.current?.contentDocument
    if (!doc) return
    doc.querySelectorAll('.pl-sel').forEach((element) => element.classList.remove('pl-sel'))
    if (!activeCell) return
    doc
      .querySelectorAll(`[data-rc="${activeCell.row}:${activeCell.column}"]`)
      .forEach((element) => element.classList.add('pl-sel'))
  }, [activeCell, build])

  return (
    <div
      className="page-layout-view"
      style={{ left: box.left, top: box.top, width: box.width, height: box.height }}
      data-testid="page-layout-view"
    >
      {build ? (
        <iframe
          ref={frameRef}
          title={t('appPageLayoutView')}
          // as the print preview: the pages are file content, never run as script
          sandbox="allow-same-origin"
          srcDoc={build.html}
          className="page-layout-frame"
        />
      ) : (
        <p className="page-layout-message">
          {result && !result.ok ? result.message : t('appPageLayoutLoading')}
        </p>
      )}
    </div>
  )
}

/// The screen gridlines on the white paper: paper colour, like the printed
/// gridline, so the page reads the same in either theme.
const SCREEN_GRIDLINE = '#dadada'

function screenCss(
  tokens: Record<(typeof TOKENS)[number], string>,
  zoomPercent: number,
  showRuler: boolean,
  showGridlines: boolean,
): string {
  const gap = showRuler ? 34 : 24
  return `
html, body { background: ${tokens['--sheets-page-layout-bg']} !important; }
body { display: grid; gap: ${gap}px; padding: ${gap + 6}px; justify-content: start;
  align-items: start; zoom: ${zoomPercent / 100}; }
.page { box-shadow: ${tokens['--sheets-page-shadow']}; overflow: visible !important; }
.pl-hf { position: absolute; left: 0; right: 0; z-index: 2; cursor: pointer;
  display: flex; align-items: center; justify-content: center;
  font: 11px -apple-system, 'Segoe UI', sans-serif; color: transparent; }
.pl-hf:hover { background: ${tokens['--accent-soft']}; }
.pl-hf.empty:hover { color: ${tokens['--sheets-ruler-ink']}; }
.pl-ruler { position: absolute; display: ${showRuler ? 'block' : 'none'};
  background: ${tokens['--sheets-ruler-bg']}; overflow: hidden; z-index: 1; }
.pl-ruler-h { left: 0; top: -20px; width: 100%; height: 16px; }
.pl-ruler-v { top: 0; left: -20px; height: 100%; width: 16px; }
.pl-margin { position: absolute; background: ${tokens['--sheets-ruler-margin']}; }
.pl-tick { position: absolute; background: ${tokens['--sheets-ruler-ink']}; }
.pl-num { position: absolute; font: 9px -apple-system, 'Segoe UI', sans-serif;
  color: ${tokens['--sheets-ruler-ink']}; line-height: 1; }
[data-rc] { cursor: cell; }
${showGridlines ? `td:not([style*="box-shadow"]) > [data-rc] { box-shadow: inset -1px -1px 0 ${SCREEN_GRIDLINE}; }` : ''}
.pl-sel { outline: 2px solid ${tokens['--accent']}; outline-offset: -2px; }
`
}

function hfZone(
  doc: Document,
  kind: 'header' | 'footer',
  heightIn: number,
  empty: boolean,
  label: string,
): HTMLElement {
  const zone = doc.createElement('div')
  zone.className = `pl-hf pl-hf-${kind}${empty ? ' empty' : ''}`
  zone.style[kind === 'header' ? 'top' : 'bottom'] = '0'
  zone.style.height = `${Math.max(heightIn, 0.2)}in`
  zone.textContent = empty ? label : ''
  return zone
}

/** Draws a page's rulers, again when the measurement unit they read in changed. */
export function dressRulers(
  page: HTMLElement,
  unit: MeasurementUnit,
  build: Pick<PageLayoutBuild, 'paper' | 'margins'>,
): void {
  if (page.dataset.rulerUnit === unit) return
  page.dataset.rulerUnit = unit
  page.querySelectorAll(':scope > .pl-ruler').forEach((strip) => strip.remove())
  const doc = page.ownerDocument
  page.append(
    ruler(doc, 'h', unit, build.paper.widthIn, build.margins.left, build.margins.right),
    ruler(doc, 'v', unit, build.paper.heightIn, build.margins.top, build.margins.bottom),
  )
}

function ruler(
  doc: Document,
  axis: 'h' | 'v',
  unit: MeasurementUnit,
  lengthIn: number,
  startMarginIn: number,
  endMarginIn: number,
): HTMLElement {
  const strip = doc.createElement('div')
  strip.className = `pl-ruler pl-ruler-${axis}`
  const along = axis === 'h' ? 'left' : 'top'
  const size = axis === 'h' ? 'width' : 'height'
  const across = axis === 'h' ? 'height' : 'width'
  for (const [from, length] of [
    [0, startMarginIn],
    [lengthIn - endMarginIn, endMarginIn],
  ] as const) {
    const margin = doc.createElement('div')
    margin.className = 'pl-margin'
    margin.style[along] = `${from}in`
    margin.style[size] = `${length}in`
    margin.style[across] = '100%'
    margin.style[axis === 'h' ? 'top' : 'left'] = '0'
    strip.append(margin)
  }
  for (const tick of rulerTicks(unit, lengthIn, startMarginIn)) {
    const mark = doc.createElement('div')
    mark.className = 'pl-tick'
    mark.style[along] = `${tick.atIn}in`
    mark.style[size] = '1px'
    mark.style[across] = tick.major ? '6px' : '3px'
    mark.style[axis === 'h' ? 'bottom' : 'right'] = '0'
    strip.append(mark)
    if (tick.label) {
      const number = doc.createElement('span')
      number.className = 'pl-num'
      number.textContent = tick.label
      number.style[along] = `calc(${tick.atIn}in + 2px)`
      number.style[axis === 'h' ? 'top' : 'left'] = '1px'
      strip.append(number)
    }
  }
  return strip
}
