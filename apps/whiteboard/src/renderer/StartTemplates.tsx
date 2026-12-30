import type { ReactNode } from 'react'
import { darkPageColor } from '@genoffice/ui/dark-page-color'
import type { StringKey, TFunc } from './i18n/locale'
import { FL_STACK, Icon } from './icons'

export type StartTemplate = 'brainstorm' | 'flowchart' | 'mindmap' | 'kanban'
export type TemplateKind = StartTemplate | 'retro' | 'plan' | 'swimlane' | 'orgchart'

// the colours the templates put on the board: what is drawn here is a picture of the board
const YELLOW = '#fef08a'
const PINK = '#fecdd3'
const BLUE = '#bfdbfe'
const GREEN = '#bbf7d0'
const PURPLE = '#e9d5ff'

type Paint = (color: string) => string
const note = (paint: Paint, color: string, x: number, y: number, width = 26, height = 22) => (
  <rect key={`${x} ${y}`} x={x} y={y} width={width} height={height} rx="1" fill={paint(color)} />
)

const columns = (width: number, ...at: number[]) => (
  <g className="start-lines">
    {at.map((x) => (
      <rect key={x} x={x} y="11" width={width} height="58" rx="2" />
    ))}
  </g>
)

const PICTURES: Record<TemplateKind, (paint: Paint) => ReactNode> = {
  brainstorm: (paint) => [
    note(paint, YELLOW, 14, 14),
    note(paint, BLUE, 47, 14),
    note(paint, GREEN, 80, 14),
    note(paint, PINK, 14, 43),
    note(paint, YELLOW, 47, 43),
    note(paint, PURPLE, 80, 43),
  ],
  kanban: (paint) => (
    <>
      {columns(29, 11, 45.5, 80)}
      {note(paint, YELLOW, 15, 21, 21, 13)}
      {note(paint, YELLOW, 15, 38, 21, 13)}
      {note(paint, BLUE, 49.5, 21, 21, 13)}
      {note(paint, GREEN, 84, 21, 21, 13)}
    </>
  ),
  retro: (paint) => (
    <>
      {columns(29, 11, 45.5, 80)}
      {note(paint, YELLOW, 15, 17, 21, 22)}
      {note(paint, BLUE, 49.5, 17, 21, 22)}
      {note(paint, GREEN, 84, 17, 21, 22)}
    </>
  ),
  plan: (paint) => (
    <>
      {columns(22, 10, 36, 62, 88)}
      {note(paint, YELLOW, 13, 17, 16, 16)}
      {note(paint, BLUE, 39, 17, 16, 16)}
      {note(paint, GREEN, 65, 17, 16, 16)}
      {note(paint, PINK, 91, 17, 16, 16)}
    </>
  ),
  flowchart: () => (
    <g className="start-lines">
      <path d="M36 39.5h10M61 26v-1h25M61 53v2h25" />
      <rect x="10" y="31" width="26" height="17" rx="8.5" />
      <path className="solid" d="M61 26l15 13.5L61 53 46 39.5z" />
      <rect x="86" y="17" width="25" height="16" />
      <rect x="86" y="47" width="25" height="16" />
    </g>
  ),
  swimlane: (paint) => (
    <g className="start-lines">
      <rect x="9" y="10" width="102" height="60" />
      <path d="M21 10v60M9 30h102M9 50h102M46 20h10v20h6M82 40h13.5v15" />
      <rect x="27" y="15" width="19" height="10" rx="5" />
      <rect x="62" y="35" width="20" height="10" style={{ fill: paint(BLUE) }} />
      <rect x="86" y="55" width="19" height="10" />
    </g>
  ),
  orgchart: (paint) => (
    <g className="start-lines">
      <path d="M60 22v12M22 34v-6h76v6M22 46v12M98 46v12" />
      <rect x="46" y="10" width="28" height="12" rx="3" style={{ fill: paint(BLUE) }} />
      <rect x="10" y="34" width="24" height="12" rx="3" />
      <rect x="48" y="34" width="24" height="12" rx="3" />
      <rect x="86" y="34" width="24" height="12" rx="3" />
      <rect x="10" y="58" width="24" height="12" rx="3" />
      <rect x="86" y="58" width="24" height="12" rx="3" />
    </g>
  ),
  mindmap: (paint) => (
    <g className="start-lines">
      <path d="M44 40C34 40 40 20 30 20M44 40C34 40 40 60 30 60M76 40c10 0 4-22 14-22M76 40h14M76 40c10 0 4 22 14 22" />
      <rect x="44" y="31" width="32" height="18" rx="5" style={{ fill: paint(BLUE) }} />
      <rect x="9" y="14" width="21" height="12" rx="3" />
      <rect x="9" y="54" width="21" height="12" rx="3" />
      <rect x="90" y="12" width="21" height="12" rx="3" />
      <rect x="90" y="34" width="21" height="12" rx="3" />
      <rect x="90" y="56" width="21" height="12" rx="3" />
    </g>
  ),
}

/** Every template, in the order the Templates panel lists them. */
export const TEMPLATES = [
  ['brainstorm', 'tplBrainstorm'],
  ['kanban', 'tplKanban'],
  ['retro', 'tplRetro'],
  ['plan', 'tplPlan'],
  ['flowchart', 'tplFlowchart'],
  ['swimlane', 'tplSwimlane'],
  ['orgchart', 'tplOrgChart'],
  ['mindmap', 'tplMindMap'],
] as const satisfies readonly (readonly [TemplateKind, StringKey])[]

const CARDS: { kind: StartTemplate; label: StringKey }[] = [
  { kind: 'brainstorm', label: 'tplBrainstorm' },
  { kind: 'flowchart', label: 'tplFlowchart' },
  { kind: 'mindmap', label: 'tplMindMap' },
  { kind: 'kanban', label: 'tplKanban' },
]

/** A template drawn small, in the colours it has on the board, light or dark. */
export function TemplatePicture({
  kind,
  dark,
  className,
}: {
  kind: TemplateKind
  dark: boolean
  className: string
}) {
  return (
    <svg className={className} viewBox="0 0 120 80" aria-hidden="true">
      {PICTURES[kind]((color) => (dark ? darkPageColor(color) : color))}
    </svg>
  )
}

/** What an empty page offers to begin with; it takes no press meant for the board around it. */
export function StartTemplates({
  t,
  dark,
  onPick,
  onAll,
  onClose,
}: {
  t: TFunc
  dark: boolean
  onPick(kind: StartTemplate): void
  onAll(): void
  onClose(): void
}) {
  return (
    <section className="start-templates chrome" aria-label={t('startTitle')}>
      <div className="start-box">
        <button
          className="icon-button start-close"
          type="button"
          aria-label={t('dismiss')}
          data-tip={t('dismiss')}
          onClick={onClose}
        >
          <Icon name="close" size={FL_STACK} />
        </button>
        <h2>{t('startTitle')}</h2>
        <div className="start-cards">
          {CARDS.map(({ kind, label }) => (
            <button className="start-card" type="button" key={kind} onClick={() => onPick(kind)}>
              <TemplatePicture className="start-picture" kind={kind} dark={dark} />
              <span>{t(label)}</span>
            </button>
          ))}
        </div>
        <button className="start-all" type="button" data-opens="templates" onClick={onAll}>
          {t('startAll')}
        </button>
      </div>
    </section>
  )
}
