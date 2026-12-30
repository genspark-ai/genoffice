import type { TableBorderMode } from '../editor/table-borders'
import { useI18n, type StringKey } from '../i18n/locale'
import { RbMenuCommand } from './ribbon-command'
import { WordIcon, type WordIconName } from './word-icons'

/** The Borders menu, in its order and blocks */
const BLOCKS: ReadonlyArray<ReadonlyArray<TableBorderMode>> = [
  ['bottom', 'top', 'left', 'right'],
  ['none', 'all', 'outer', 'inner'],
  ['insideH', 'insideV', 'tl2br', 'tr2bl'],
]

/** the sides each choice draws round a paragraph; the others need cells to lie between */
export const PARAGRAPH_BORDER_SIDES: Partial<Record<TableBorderMode, string | null>> = {
  bottom: 'b',
  top: 't',
  left: 'l',
  right: 'r',
  none: null,
  all: 'tblr',
  outer: 'tblr',
}

/** Home > Borders: the lines of the paragraph, or of the selected cells when `inTable` */
export function BordersMenu({
  items,
  inTable,
  gridlines,
  onPick,
  onClose,
}: {
  items: Record<TableBorderMode, { label: StringKey; icon: WordIconName }>
  inTable: boolean
  gridlines: boolean
  onPick: (mode: TableBorderMode) => void
  onClose: () => void
}) {
  const { t } = useI18n()
  return (
    <div data-rb-panel="" className="layout-menu rb-icon-menu borders-menu">
      {BLOCKS.map((modes) => [
        ...modes.map((mode) => (
          <button
            key={mode}
            data-border={mode}
            disabled={!inTable && !(mode in PARAGRAPH_BORDER_SIDES)}
            // command-exempt: borders the paragraph or the selected cells, which no one command covers
            onClick={() => onPick(mode)}
          >
            <WordIcon name={items[mode].icon} size={16} />
            {t(items[mode].label)}
          </button>
        )),
        <div key={`${modes[0]}-sep`} className="rb-menu-sep" />,
      ])}
      <RbMenuCommand cmd="insert-horizontal-line" onRun={onClose}>
        <WordIcon name="horizontalLine" />
        {/* the dialog's button carries an ellipsis; here the line goes in at once */}
        {t('ribbonBsHorizontalLine').replace(/…$/, '')}
      </RbMenuCommand>
      <div className="rb-menu-sep" />
      <RbMenuCommand cmd="table-gridlines" active={gridlines} onRun={onClose}>
        <WordIcon name="tableGridlines" size={16} />
        {t('ribbonViewGridlines')}
      </RbMenuCommand>
      <RbMenuCommand cmd="format-borders-shading" onRun={onClose}>
        <WordIcon name="borderOuter" size={16} />
        {t('appBordersAndShading')}
      </RbMenuCommand>
    </div>
  )
}
