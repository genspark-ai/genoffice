import type { AddChartOp } from './ipc'

type UiChartKind = AddChartOp['kind']
type HorizontalBarKind =
  | 'barH'
  | 'barHStacked'
  | 'barHPercentStacked'
  | 'barH3D'
  | 'barH3DStacked'
  | 'barH3DPercentStacked'

const HORIZONTAL = {
  barH: 'bar',
  barHStacked: 'barStacked',
  barHPercentStacked: 'barPercentStacked',
  barH3D: 'bar3D',
  barH3DStacked: 'bar3DStacked',
  barH3DPercentStacked: 'bar3DPercentStacked',
} as const

export const isHorizontalBarKind = (kind: UiChartKind | undefined): kind is HorizontalBarKind =>
  kind != null && kind in HORIZONTAL

/** The engine kind of a gallery entry: a horizontal bar is its column kind with the bar direction set */
export const engineChartKind = <K extends UiChartKind>(
  kind: K,
): Exclude<K, HorizontalBarKind> | (typeof HORIZONTAL)[HorizontalBarKind] =>
  isHorizontalBarKind(kind) ? HORIZONTAL[kind] : (kind as Exclude<K, HorizontalBarKind>)
