import type { CtxItem } from './components/ContextMenu'
import { t } from './i18n/locale'
import type { PathPointMenuRow } from './motion-path-edit'

const PATH_POINT_LABEL = {
  add: 'appCtxPathAddPoint',
  delete: 'appCtxPathDeletePoint',
  open: 'appCtxPathOpen',
  close: 'appCtxPathClose',
  smooth: 'appCtxPathSmoothPoint',
  straight: 'appCtxPathStraightPoint',
  corner: 'appCtxPathCornerPoint',
} as const

/** PowerPoint's menu on a motion path in Edit Points, in its order. */
export function pathPointMenuItems(
  rows: PathPointMenuRow[],
  exit: () => void,
): Array<CtxItem | null> {
  return [
    ...rows.map((row) =>
      row.id === 'rule'
        ? null
        : {
            label: t(PATH_POINT_LABEL[row.id]),
            disabled: !!row.disabled,
            ...(row.checked ? { checked: true } : {}),
            onClick: row.run,
          },
    ),
    null,
    { label: t('appCtxPathExitEditPoint'), onClick: exit },
  ]
}
