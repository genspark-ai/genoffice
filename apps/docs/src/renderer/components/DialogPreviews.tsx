/** The samples Word draws in its dialogs: pictures of the dialog's present values, nothing to operate. */
import { useLayoutEffect, useRef, type CSSProperties } from 'react'
import type { FieldTableLeader, SectionSettings } from '@genoffice/docx-engine'
import type { IndexTablesKind, TableSpec } from '../editor/index-tables'
import type { TableFormat } from '../editor/table-formats'
import { useI18n } from '../i18n/locale'
import type { StyleMap } from '../style-gallery'
import {
  NEIGHBOUR_LENGTH,
  pageNumberSide,
  pageSamples,
  paragraphSampleStyle,
  repeatPhrase,
  type Bar,
  type ParagraphSample,
} from './dialog-preview'
import type { PageNumberAlign, PageNumberPlace } from './PageNumbersDialog'
import { sampleLineStyle, tableSample } from './table-preview'

const bars = (list: Bar[], className: string) =>
  list.map((b, i) => (
    <rect key={`${className}${i}`} className={className} x={b.x} y={b.y} width={b.w} height={b.h} />
  ))

/** Whole lines rarely fill the box: what is left over goes above and below in equal parts. */
function centerLines(box: HTMLElement, lines: HTMLElement) {
  lines.style.translate = ''
  const { left, right } = box.getBoundingClientRect()
  const { top, bottom } = lines.getBoundingClientRect()
  const range = document.createRange()
  const shown = Array.from(lines.querySelectorAll('p')).flatMap((p) => {
    // the text alone: the box of a paragraph that goes on reaches down to the edge
    if (p.firstChild) range.selectNodeContents(p.firstChild)
    // a line that did not fit stands in the next column, outside the box
    return Array.from(range.getClientRects?.() ?? []).filter(
      (r) => r.width > 0 && r.right > left && r.left < right && r.top >= top - 1,
    )
  })
  if (!shown.length) return
  const above = Math.min(...shown.map((r) => r.top)) - top
  const below = bottom - Math.max(...shown.map((r) => r.bottom))
  if (below > above) lines.style.translate = `0 ${(below - above) / 2}px`
}

/** the paragraph in its own words between grey neighbours */
export function ParagraphPreview({
  sample,
  text,
  look,
  alone,
  className = '',
}: {
  sample: ParagraphSample
  /** what the paragraph says; an empty one shows sample text */
  text?: string
  /** its font and color */
  look?: CSSProperties
  /** without its neighbours: the sample is about the characters */
  alone?: boolean
  className?: string
}) {
  const { t } = useI18n()
  const box = useRef<HTMLDivElement>(null)
  const lines = useRef<HTMLDivElement>(null)
  useLayoutEffect(() => {
    if (box.current && lines.current) centerLines(box.current, lines.current)
  })
  return (
    <div
      ref={box}
      className={`dlg-sheet para-preview ${className}`}
      role="img"
      aria-label={t('ribbonPbPreview')}
    >
      <div ref={lines} className="para-preview-lines" aria-hidden="true">
        {!alone && (
          <div className="para-preview-near para-preview-above">
            <p>{repeatPhrase(t('appSamplePrevious'), NEIGHBOUR_LENGTH.above)}</p>
          </div>
        )}
        <p
          dir={sample.rtl ? 'rtl' : undefined}
          style={{ ...look, ...paragraphSampleStyle(sample) }}
        >
          {text || repeatPhrase(t('appSampleText'), NEIGHBOUR_LENGTH.above)}
        </p>
        {!alone && (
          <p className="para-preview-near">
            {repeatPhrase(t('appSampleFollowing'), NEIGHBOUR_LENGTH.below)}
          </p>
        )}
      </div>
    </div>
  )
}

/** pages of the section to scale; `numbers` puts a page number on them */
export function PagePreview({
  section,
  pages = [1],
  mirror,
  plain,
  width = 132,
  height = 132,
  numbers,
}: {
  section: SectionSettings
  pages?: number[]
  mirror?: boolean
  /** even lines instead of paragraphs */
  plain?: boolean
  width?: number
  height?: number
  numbers?: { place: PageNumberPlace; align: PageNumberAlign; onFirst: boolean }
}) {
  const { t } = useI18n()
  // one px on each side for the paper's edge
  const box = { width: width - 2, height: height - 2 }
  return (
    <div className="dlg-page" role="img" aria-label={t('ribbonPbPreview')}>
      <svg viewBox={`-1 -1 ${width} ${height}`} width={width} height={height} aria-hidden="true">
        {pageSamples(section, pages, box, mirror, plain).map((page) => {
          const side = numbers && pageNumberSide(numbers.align, page.pageNo)
          const inset = (section.marginLeft / section.pageWidth) * page.w
          const band = (section.marginTop / section.pageHeight) * page.h
          return (
            <g key={page.pageNo}>
              <rect
                className="dlg-page-paper"
                x={page.x - 0.5}
                y={page.y - 0.5}
                width={page.w + 1}
                height={page.h + 1}
              />
              {page.gutter && bars([page.gutter], 'dlg-page-gutter')}
              {bars(page.lines, 'dlg-page-line')}
              {bars(page.rules, 'dlg-sheet-ink')}
              {numbers && (numbers.onFirst || page.pageNo !== 1) && (
                <text
                  className="dlg-page-number"
                  x={
                    side === 'left'
                      ? page.x + inset
                      : side === 'right'
                        ? page.x + page.w - inset
                        : page.x + page.w / 2
                  }
                  y={numbers.place === 'header' ? page.y + band / 2 : page.y + page.h - band / 2}
                  textAnchor={side === 'left' ? 'start' : side === 'right' ? 'end' : 'middle'}
                  dominantBaseline="central"
                >
                  {page.pageNo}
                </text>
              )}
            </g>
          )
        })}
      </svg>
    </div>
  )
}

const LEADERS: Record<FieldTableLeader, string> = {
  none: '',
  dot: '.',
  hyphen: '-',
  underscore: '_',
}

/** sample entries of an index or table as the options and the format would set them */
export function TablePreview({
  kind,
  spec,
  format,
  styles,
  hint,
}: {
  kind: IndexTablesKind
  spec: TableSpec
  format: TableFormat
  styles: StyleMap
  /** what the table is, said in words */
  hint: string
}) {
  const { t } = useI18n()
  const { lines, pageSep, columns } = tableSample(kind, spec, t)
  return (
    <div className="dlg-sheet it-preview" role="img" aria-label={t('ribbonPbPreview')} title={hint}>
      <div className="it-preview-page" aria-hidden="true">
        <div style={{ columnCount: columns }}>
          {lines.map((line, i) => {
            const page = line.noPage || line.pageNo === undefined ? '' : String(line.pageNo)
            const tab = page && pageSep === undefined
            return (
              <div
                key={i}
                className="it-preview-line"
                style={sampleLineStyle(kind, format, line, styles)}
              >
                <span>
                  {line.textRuns?.map((run, n) =>
                    run.italic ? <i key={n}>{run.text}</i> : <span key={n}>{run.text}</span>,
                  ) ?? line.text}
                  {page && !tab && `${pageSep}${page}`}
                </span>
                {tab && (
                  <>
                    <span className="it-preview-leader">{LEADERS[spec.leader].repeat(120)}</span>
                    <span className="it-preview-no">{page}</span>
                  </>
                )}
              </div>
            )
          })}
        </div>
      </div>
    </div>
  )
}
