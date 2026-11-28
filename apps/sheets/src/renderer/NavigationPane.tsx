import { useMemo, useState, type ReactElement } from 'react'
import { useI18n, type StringKey } from './i18n/locale'
import { filterNavigation, type NavItem, type NavItemKind, type NavSheet } from './navigation-tree'

const KIND_LABEL: Record<NavItemKind, StringKey> = {
  table: 'appNavTable',
  name: 'appNavName',
  chart: 'appNavChart',
  picture: 'appNavPicture',
  shape: 'appNavShape',
}

const KIND_GLYPH: Record<NavItemKind, string> = {
  table: '▦',
  name: '⌗',
  chart: '▥',
  picture: '▣',
  shape: '◇',
}

/// View ▸ Navigation: the workbook's sheets and what is on each, a click away.
/// A sheet row activates the sheet; an item row selects its range (a table,
/// a named range) or the cell a drawing sits on.
export function NavigationPane({
  tree,
  activeSheetId,
  onSheet,
  onItem,
  onClose,
}: {
  readonly tree: readonly NavSheet[]
  readonly activeSheetId: string | null
  readonly onSheet: (sheetId: string) => void
  readonly onItem: (sheetId: string, item: NavItem) => void
  readonly onClose: () => void
}): ReactElement {
  const { t } = useI18n()
  const [query, setQuery] = useState('')
  // sheets start expanded, like Excel's pane; the user folds what they do not need
  const [collapsed, setCollapsed] = useState<ReadonlySet<string>>(new Set())
  const shown = useMemo(() => filterNavigation(tree, query), [tree, query])
  const itemLabel = (item: NavItem): string =>
    item.label || `${t(KIND_LABEL[item.kind])} ${item.ordinal ?? ''}`.trim()

  return (
    <section className="watch-window nav-pane" role="dialog" aria-label={t('appNavigation')}>
      <header>
        <span className="watch-title">{t('appNavigation')}</span>
        <button className="watch-close" data-tip={t('appClose')} onClick={onClose}>
          ✕
        </button>
      </header>
      <input
        className="nav-pane-search"
        type="search"
        value={query}
        placeholder={t('appNavSearch')}
        aria-label={t('appNavSearch')}
        onChange={(event) => setQuery(event.target.value)}
      />
      <div className="nav-pane-list" role="tree">
        {shown.length === 0 && <p className="watch-empty">{t('appNavNoMatch')}</p>}
        {shown.map((sheet) => {
          const open = query.trim() !== '' || !collapsed.has(sheet.id)
          return (
            <div key={sheet.id} role="treeitem" aria-expanded={open}>
              <div className={`nav-pane-sheet${sheet.id === activeSheetId ? ' active' : ''}`}>
                <button
                  className="nav-pane-twisty"
                  aria-label={open ? t('appNavCollapse') : t('appNavExpand')}
                  disabled={sheet.items.length === 0}
                  onClick={() =>
                    setCollapsed((prev) => {
                      const next = new Set(prev)
                      if (next.has(sheet.id)) next.delete(sheet.id)
                      else next.add(sheet.id)
                      return next
                    })
                  }
                >
                  {sheet.items.length === 0 ? '' : open ? '▾' : '▸'}
                </button>
                <button
                  className="nav-pane-row"
                  disabled={sheet.hidden}
                  data-tip={sheet.hidden ? t('appNavHiddenSheet') : sheet.name}
                  onClick={() => onSheet(sheet.id)}
                >
                  <span className="nav-pane-name">{sheet.name}</span>
                  {sheet.hidden && <small>{t('appNavHidden')}</small>}
                </button>
              </div>
              {open &&
                sheet.items.map((item) => (
                  <button
                    key={`${item.kind}:${item.label}:${item.ordinal ?? ''}`}
                    className="nav-pane-row nav-pane-item"
                    disabled={sheet.hidden}
                    data-tip={t(KIND_LABEL[item.kind])}
                    onClick={() => onItem(sheet.id, item)}
                  >
                    <span className="nav-pane-glyph" aria-hidden="true">
                      {KIND_GLYPH[item.kind]}
                    </span>
                    <span className="nav-pane-name">{itemLabel(item)}</span>
                  </button>
                ))}
            </div>
          )
        })}
      </div>
    </section>
  )
}
