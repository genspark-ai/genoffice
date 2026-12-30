import { Fragment, type ReactElement, type ReactNode } from 'react'

/// One entry of a ribbon menu. `checked` marks a state the entry toggles or a
/// choice in force, with a drawn tick in the menu's check column.
export interface MenuOption {
  readonly value: string
  readonly label: string
  readonly icon?: ReactNode
  readonly checked?: boolean
  readonly disabled?: boolean
  /// a divider stands above this entry
  readonly sep?: boolean
  /// the entry opens a block of this name
  readonly head?: string
}

/// How a menu lays its entries out, sized in styles.css. The first four are
/// galleries of tiles; the others are lists with taller rows for their pictures.
export type MenuLook =
  | 'tables'
  | 'cell-styles'
  | 'themes'
  | 'charts'
  | 'theme-colors'
  | 'theme-fonts'
  | 'margins'
  | 'orientation'
  | 'papers'
  | 'layouts'
  | 'sparklines'

/// Galleries, and whether a tile writes its name under the picture. A tile
/// that does not still has it as tooltip and accessible name.
const GALLERY_NAMES: Partial<Record<MenuLook, boolean>> = {
  tables: false,
  'cell-styles': false,
  themes: true,
  charts: false,
}

/// The open list of a ribbon menu, shared by MenuSelect, SplitMenu, the large
/// split buttons and the font boxes.
export function MenuDrop({
  label,
  value = '',
  options,
  onPick,
  look,
}: {
  readonly label: string
  /// the current choice, on the grey plate ('' = none)
  readonly value?: string
  readonly options: readonly MenuOption[]
  readonly onPick: (value: string) => void
  readonly look?: MenuLook | undefined
}): ReactElement {
  const checks = options.some((option) => option.checked !== undefined)
  const named = look && GALLERY_NAMES[look]
  const looks = look ? `${named === undefined ? '' : ' menu-gallery'} menu-look-${look}` : ''
  return (
    <div
      className={`menu-select-drop layout-menu layout-menu-scroll${looks}`}
      role="listbox"
      aria-label={label}
    >
      {options.map((option) => {
        const selected = value !== '' && option.value === value
        return (
          <Fragment key={option.value}>
            {option.sep && <div className="rb-menu-sep" role="presentation" />}
            {option.head && (
              <div className="layout-menu-head" role="presentation">
                {option.head}
              </div>
            )}
            <button
              type="button"
              role="option"
              aria-selected={selected}
              {...(option.checked !== undefined ? { 'aria-checked': option.checked } : {})}
              {...(named === false ? { 'aria-label': option.label, 'data-tip': option.label } : {})}
              disabled={option.disabled}
              className={selected || option.checked ? 'active' : ''}
              onClick={() => onPick(option.value)}
            >
              {checks && (
                <span className="menu-option-check" aria-hidden="true">
                  {option.checked && (
                    <svg viewBox="0 0 12 12" width="12" height="12">
                      <path d="M2.75 6.25 5 8.5l4.25-5" />
                    </svg>
                  )}
                </span>
              )}
              {option.icon && (
                <span className="menu-option-icon" aria-hidden="true">
                  {option.icon}
                </span>
              )}
              {named === undefined && option.label}
              {named && <span className="menu-tile-name">{option.label}</span>}
            </button>
          </Fragment>
        )
      })}
    </div>
  )
}
