import type { LayoutBox } from './viewport-fragments'

const dynamicContent =
  'table, img, svg, canvas, video, audio, iframe, object, input, button, .ProseMirror-widget, [data-node-view-wrapper], [id]'

export interface ViewportTableHeaderCopy {
  readonly element: HTMLElement
  /** Returns false if the rendered grid no longer belongs to this copy. */
  update(view: HTMLElement, table: Element): boolean
  destroy(): void
}

/**
 * A repeated header is inert, so a plain native table needs no second
 * EditorView. Copy the already rendered table, keeping its grid and body
 * rows because they can determine the header's widths and borders.
 */
export function copyViewportTableHeader(
  view: HTMLElement,
  table: Element,
  canvas: LayoutBox,
  box: LayoutBox,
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
  const replica = table.cloneNode(true) as HTMLTableElement
  replica.style.setProperty('top', `${box.top - canvas.top}px`, 'important')
  replica.style.setProperty('left', `${box.left - canvas.left}px`, 'important')
  paper.append(replica)
  // Match the positioning and painting context of the live viewport surface.
  const root = view.ownerDocument.createElement('div')
  root.style.cssText = 'position:relative;isolation:isolate;margin-inline:auto'
  root.style.width = `${canvas.width}px`
  root.append(paper)
  const source = table as HTMLTableElement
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
      for (const row of dirty)
        if (row.rowIndex < 0 || row.matches('[id]') || row.querySelector(dynamicContent))
          return false
      // Editable ProseMirror DOM already identifies which rows actually
      // changed. Keep the established grid and all other rows in place.
      for (const row of dirty) replica.rows[row.rowIndex].replaceWith(row.cloneNode(true))
      dirty.clear()
      return true
    },
    destroy() {
      observer?.disconnect()
      dirty.clear()
    },
  }
}
