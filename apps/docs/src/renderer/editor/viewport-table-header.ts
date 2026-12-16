import { displayedCanvasScale } from '../canvas-scale'
import type { LayoutBox } from './viewport-fragments'

const dynamicContent =
  'table, img, svg, canvas, video, audio, iframe, object, input, button, .ProseMirror-widget, [data-node-view-wrapper], [id]'

export interface ViewportTableHeaderCopy {
  readonly element: HTMLElement
  /** Returns false if the rendered grid no longer belongs to this copy. */
  update(view: HTMLElement, table: Element): boolean
  destroy(): void
}

export interface TableHeaderGeometry {
  widths: readonly number[]
  heights: readonly number[]
}

function headerGrid(source: HTMLTableElement) {
  if (source.tBodies.length !== 1 || source.tHead || source.tFoot) return
  const grid = source.querySelector(':scope > colgroup')
  if (!grid?.children.length) return
  const rows = Array.from(source.tBodies[0].rows)
  const firstBody = rows.findIndex((row) => row.dataset.repeatHeader !== '1')
  // Retain the first body row as border context for the last repeated row.
  if (firstBody < 1 || firstBody + 1 >= rows.length) return
  const leading = rows.slice(0, firstBody + 1)
  if (
    leading.some((row, i) =>
      Array.from(row.cells).some((cell) => !cell.rowSpan || cell.rowSpan + i > leading.length),
    )
  )
    return
  return { grid, leading, columns: Array.from(grid.children) }
}

function measureHeaderGrid(
  { columns, leading }: NonNullable<ReturnType<typeof headerGrid>>,
  scale: number,
): TableHeaderGeometry | undefined {
  const widths = columns.map((column) => column.getBoundingClientRect().width / scale)
  if (widths.some((width) => !(width > 0))) return
  const heights = leading.map((row) => row.getBoundingClientRect().height / scale)
  if (heights.some((height) => !(height > 0))) return
  return { widths, heights }
}

/** Capture the header tracks while the natural table is already measured. */
export function measureTableHeader(source: HTMLTableElement): TableHeaderGeometry | undefined {
  const grid = headerGrid(source)
  if (grid && getComputedStyle(source).tableLayout === 'fixed') return measureHeaderGrid(grid, 1)
}

/** Preserve the measured grid and the neighboring row for collapsed borders.
 * The replica owns header ink only. Its body need not extend to the last page. */
function projectHeader(source: HTMLTableElement, measured?: TableHeaderGeometry) {
  const context = headerGrid(source)
  if (!context) return
  const { grid, leading, columns } = context
  const currentScale = () => displayedCanvasScale(source.closest('.doc-zoom'))
  const geometry =
    measured?.widths.length === columns.length && measured.heights.length === leading.length
      ? measured
      : getComputedStyle(source).tableLayout === 'fixed'
        ? measureHeaderGrid(context, currentScale())
        : undefined
  if (!geometry) return
  const { widths, heights } = geometry
  const table = source.cloneNode(false) as HTMLTableElement
  const tableGrid = grid.cloneNode(true) as HTMLElement
  widths.forEach((width, i) => {
    const col = tableGrid.children[i] as HTMLElement
    col.style.setProperty('width', `${width}px`, 'important')
  })
  const tbody = source.tBodies[0].cloneNode(false) as HTMLTableSectionElement
  function cloneRow(row: HTMLTableRowElement, index: number) {
    const clone = row.cloneNode(true) as HTMLTableRowElement
    clone.style.setProperty('height', `${heights[index]}px`, 'important')
    return clone
  }
  leading.forEach((row, index) => tbody.append(cloneRow(row, index)))
  table.style.setProperty('height', 'auto', 'important')
  table.append(tableGrid, tbody)
  return { table, leading, widths, columns, heights, currentScale, cloneRow }
}

/**
 * An inert header shares the editable table's measured grid. Tables whose
 * widths or row spans depend on the full body retain their native context.
 */
export function copyViewportTableHeader(
  view: HTMLElement,
  table: Element,
  canvas: LayoutBox,
  box: LayoutBox,
  measured?: TableHeaderGeometry,
): ViewportTableHeaderCopy | undefined {
  if (
    table.tagName !== 'TABLE' ||
    table.parentElement !== view ||
    table.hasAttribute('id') ||
    (table as HTMLElement).style.position !== 'absolute' ||
    // Media, widgets and nested views can have behavior or a paint state
    // that cannot be reproduced by cloning their DOM.
    table.querySelector(dynamicContent)
  )
    return
  const paper = view.cloneNode(false) as HTMLElement
  paper.classList.remove('ProseMirror-focused')
  paper.setAttribute('contenteditable', 'false')
  paper.removeAttribute('tabindex')
  const source = table as HTMLTableElement
  const projection = projectHeader(source, measured)
  const replica = projection?.table ?? (source.cloneNode(true) as HTMLTableElement)
  replica.style.setProperty('top', `${box.top - canvas.top}px`, 'important')
  replica.style.setProperty('left', `${box.left - canvas.left}px`, 'important')
  paper.append(replica)
  // Match the positioning and painting context of the live viewport surface.
  const root = view.ownerDocument.createElement('div')
  root.style.cssText = 'position:relative;isolation:isolate;margin-inline:auto'
  root.style.width = `${canvas.width}px`
  root.append(paper)
  const dirty = new Set<HTMLTableRowElement>()
  let changedGrid = false
  const record = (mutations: MutationRecord[]) => {
    for (const { target } of mutations) {
      const el = target.nodeType === 1 ? (target as Element) : target.parentElement
      const row = el?.closest<HTMLTableRowElement>('tr')
      if (row?.closest('table') === source && row.rowIndex !== -1) dirty.add(row)
      // Row insertion/removal and grid/placement changes require a new copy.
      else changedGrid = true
    }
  }
  const Observer = view.ownerDocument.defaultView?.MutationObserver
  const observer = Observer && new Observer(record)
  observer?.observe(source, {
    attributes: true,
    characterData: true,
    childList: true,
    subtree: true,
  })
  return {
    element: root,
    update(currentView, currentTable) {
      if (
        !observer ||
        currentView !== view ||
        currentTable !== source ||
        source.parentElement !== view
      )
        return false
      record(observer.takeRecords())
      if (changedGrid) return false
      if (projection && dirty.size) {
        const scale = projection.currentScale()
        if (
          projection.leading.some(
            (row, i) =>
              source.rows[i] !== row ||
              Math.abs(row.getBoundingClientRect().height / scale - projection.heights[i]) > 0.05 ||
              Array.from(row.cells).some(
                (cell) => !cell.rowSpan || cell.rowSpan + i > projection.leading.length,
              ),
          ) ||
          projection.columns.some(
            (col, i) =>
              Math.abs(col.getBoundingClientRect().width / scale - projection.widths[i]) > 0.05,
          )
        )
          return false
      }
      for (const row of dirty) {
        if (row.rowIndex < 0 || row.matches('[id]') || row.querySelector(dynamicContent))
          return false
      }
      for (const row of dirty) {
        const copy = replica.rows[row.rowIndex]
        if (copy) copy.replaceWith(projection?.cloneRow(row, row.rowIndex) ?? row.cloneNode(true))
      }
      dirty.clear()
      return true
    },
    destroy() {
      observer?.disconnect()
      dirty.clear()
    },
  }
}
