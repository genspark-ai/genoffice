import { useEffect, useRef, useState } from 'react'
import { useDismissablePopover } from '@genoffice/ui'
import type { Page } from '../shared/board'
import type { TFunc } from './i18n/locale'
import { Icon } from './icons'

interface Props {
  pages: readonly Page[]
  shown: string
  nameOf: (page: Page) => string
  t: TFunc
  onShow: (id: string) => void
  onAdd: () => void
  onRename: (id: string, name: string) => void
  onDuplicate: (id: string) => void
  onRemove: (id: string) => void
  /** the page takes the place of the page `onto` */
  onMove: (id: string, onto: string) => void
}

/** The board's pages as tabs under the canvas: one press shows a page, and each can be renamed, copied, moved and deleted. */
export function PageTabs({
  pages,
  shown,
  nameOf,
  t,
  onShow,
  onAdd,
  onRename,
  onDuplicate,
  onRemove,
  onMove,
}: Props) {
  const [menu, setMenu] = useState<{ id: string; start: number }>()
  const [renaming, setRenaming] = useState<string>()
  const [dragged, setDragged] = useState<string>()
  const strip = useRef<HTMLDivElement>(null)
  const popup = useRef<HTMLDivElement>(null)
  const dropped = useRef(false)
  useDismissablePopover(menu !== undefined, () => setMenu(undefined), {
    inside: () => [popup.current],
    escape: true,
  })
  // the page on screen is in view among the tabs, however it came to be shown
  useEffect(() => {
    strip.current?.querySelector('[aria-selected="true"]')?.scrollIntoView({ block: 'nearest' })
  }, [shown, pages.length])

  const openMenu = (id: string, tab: HTMLElement) => {
    const bar = strip.current?.parentElement
    const box = tab.getBoundingClientRect()
    const edge = bar?.getBoundingClientRect()
    const rtl = bar ? getComputedStyle(bar).direction === 'rtl' : false
    onShow(id)
    setMenu({
      id,
      start: edge ? (rtl ? edge.right - box.right : box.left - edge.left) : 0,
    })
  }
  const at = menu ? pages.findIndex((page) => page.id === menu.id) : -1
  const act = (run: (id: string) => void) => () => {
    if (menu) run(menu.id)
    setMenu(undefined)
  }

  return (
    <nav className="page-tabs chrome" aria-label={t('panelPages')}>
      <button
        className="icon-button page-add"
        type="button"
        data-tip={t('pageAdd')}
        aria-label={t('pageAdd')}
        onClick={onAdd}
      >
        <svg width="12" height="12" viewBox="0 0 12 12" aria-hidden="true">
          <path d="M6 1.5v9M1.5 6h9" fill="none" stroke="currentColor" strokeWidth="1.2" />
        </svg>
      </button>
      <div className="page-tab-strip" role="tablist" ref={strip}>
        {pages.map((page) =>
          renaming === page.id ? (
            <input
              className="page-tab-name"
              key={page.id}
              aria-label={t('pageRename')}
              defaultValue={page.name ?? ''}
              placeholder={nameOf(page)}
              maxLength={100}
              autoFocus
              onFocus={(event) => event.target.select()}
              onBlur={(event) => {
                // the field also loses focus as Escape takes it away
                if (!dropped.current) onRename(page.id, event.target.value)
                dropped.current = false
                setRenaming(undefined)
              }}
              onKeyDown={(event) => {
                event.stopPropagation()
                if (event.key === 'Enter') event.currentTarget.blur()
                else if (event.key === 'Escape') {
                  dropped.current = true
                  setRenaming(undefined)
                }
              }}
            />
          ) : (
            <button
              className="page-tab"
              key={page.id}
              type="button"
              role="tab"
              aria-selected={page.id === shown}
              draggable
              onClick={() => onShow(page.id)}
              onDoubleClick={() => setRenaming(page.id)}
              onContextMenu={(event) => {
                event.preventDefault()
                openMenu(page.id, event.currentTarget)
              }}
              onDragStart={(event) => {
                event.dataTransfer.effectAllowed = 'move'
                setDragged(page.id)
              }}
              onDragOver={(event) => {
                if (dragged && dragged !== page.id) event.preventDefault()
              }}
              onDrop={(event) => {
                event.preventDefault()
                if (dragged) onMove(dragged, page.id)
                setDragged(undefined)
              }}
              onDragEnd={() => setDragged(undefined)}
            >
              <span className="page-tab-text" dir="auto">
                {nameOf(page)}
              </span>
            </button>
          ),
        )}
      </div>
      {menu && at >= 0 && (
        <div
          className="panel context-menu page-menu"
          role="menu"
          ref={popup}
          style={{ insetInlineStart: Math.max(4, menu.start) }}
        >
          <button className="panel-row" role="menuitem" onClick={act((id) => setRenaming(id))}>
            <Icon name="editText" />
            {t('pageRename')}
          </button>
          <button className="panel-row" role="menuitem" onClick={act(onDuplicate)}>
            <Icon name="duplicate" />
            {t('menuDuplicate')}
          </button>
          <button
            className="panel-row"
            role="menuitem"
            disabled={at === 0}
            onClick={act((id) => onMove(id, pages[at - 1].id))}
          >
            <Icon name="pagePrevious" />
            {t('pageMoveBack')}
          </button>
          <button
            className="panel-row"
            role="menuitem"
            disabled={at === pages.length - 1}
            onClick={act((id) => onMove(id, pages[at + 1].id))}
          >
            <Icon name="pageNext" />
            {t('pageMoveForward')}
          </button>
          <button
            className="panel-row"
            role="menuitem"
            disabled={pages.length < 2}
            onClick={act(onRemove)}
          >
            <Icon name="delete" />
            {t('pageDelete')}
          </button>
        </div>
      )}
    </nav>
  )
}
