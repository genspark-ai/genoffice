import { Fragment } from 'react'
import { useI18n } from '../i18n/locale'
import { CHART_CATEGORIES, type ChartPresetDef } from '../insert-presets'
import { ChartKindThumb } from './ChartTypeDialog'
import { Tile } from './tile-galleries'

/** Insert ▸ Chart: headings and tiles are all children of the one scrolling grid */
export function ChartTiles({ onPick }: { onPick: (kind: ChartPresetDef['kind']) => void }) {
  const { t } = useI18n()
  return (
    <div className="rb-menu rb-menu-wide rb-tiles rb-tiles-chart">
      {CHART_CATEGORIES.map((category) => (
        <Fragment key={category.title}>
          <div className="rb-menu-cat">{t(category.title)}</div>
          {category.groups.map((group) => (
            <Fragment key={group.title}>
              <div className="rb-menu-subhead">{t(group.title)}</div>
              {group.kinds.map(([kind, label]) => (
                <Tile key={kind} name={t(label)} onClick={() => onPick(kind)}>
                  <ChartKindThumb kind={kind} />
                </Tile>
              ))}
            </Fragment>
          ))}
        </Fragment>
      ))}
    </div>
  )
}
