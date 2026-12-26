/** The sample entries of Index and Tables, made by the code that writes the real tables. */
import type { CSSProperties } from 'react'
import type { FieldTableLine } from '@genoffice/docx-engine'
import { indexLines } from '../commands/reference-commands'
import {
  authoritiesOptionsOf,
  captionBody,
  figuresOptionsOf,
  indexHeadingPattern,
  indexOptionsOf,
  indexPageSep,
  tocPlan,
  type IndexTablesKind,
  type TableSpec,
} from '../editor/index-tables'
import { documentStyleId, formatStyleUpserts, type TableFormat } from '../editor/table-formats'
import type { TFunc } from '../i18n/locale'
import { defaultParagraphStyleId, styleLabel, type StyleMap } from '../style-gallery'
import { CITATION_CATEGORY_LABELS } from './MarkCitationDialog'

export type SampleLine = FieldTableLine & { level: number }

export interface TableSample {
  lines: SampleLine[]
  /** what joins an entry to its page; undefined when the page stands behind the right tab */
  pageSep?: string
  columns: number
}

const PASSIM_SAMPLE = [2, 4, 6, 8, 10]

export function tableSample(kind: IndexTablesKind, spec: TableSpec, t: TFunc): TableSample {
  if (kind === 'index') {
    const options = indexOptionsOf(spec)
    const pageSep = options.rightAlign ? undefined : indexPageSep(spec.instr)
    const table = t('ribbonTable')
    const marks = [
      { term: t('ribbonBookmark'), page: 2 },
      { term: t('ribbonFooter'), page: 6 },
      { term: t('ribbonHeader'), page: 4 },
      { term: t('ribbonPicture'), page: 3 },
      { term: t('ribbonPicture'), page: 7 },
      { term: `${table}:${t('ribbonColumns')}`, page: 5 },
      { term: `${table}:${t('ribbonMailingsLabelRows')}`, page: 8 },
    ]
    const headings = { pattern: indexHeadingPattern(spec.instr), accented: options.accented }
    return {
      lines: indexLines(marks, options.runIn, pageSep, headings),
      pageSep,
      columns: Math.min(4, options.columns),
    }
  }

  if (kind === 'authorities') {
    const options = authoritiesOptionsOf(spec)
    const lines: SampleLine[] = []
    for (const category of options.category ? [options.category] : [1, 2]) {
      const labelKey = CITATION_CATEGORY_LABELS[category]
      if (labelKey) lines.push({ text: t(labelKey), level: 1, style: 'TOAHeading', noPage: true })
      const cite = (n: number, pageNo: string): SampleLine => {
        const text = `${t('ribbonToaLong')} ${n}`
        return {
          text,
          level: 2,
          style: 'TableofAuthorities',
          pageNo,
          ...(options.keepFormatting && n === 1 ? { textRuns: [{ text, italic: true }] } : {}),
        }
      }
      lines.push(cite(1, '3, 7'), cite(2, options.passim ? 'passim' : PASSIM_SAMPLE.join(', ')))
    }
    return { lines, columns: 1 }
  }

  const plan = tocPlan(spec.instr)
  if (kind === 'figures') {
    const options = figuresOptionsOf(spec)
    const label = options.label || t('ribbonCaptionFigure')
    const whole = options.includeLabel || !!options.style || !!options.entryId
    const lines = [1, 3, 4, 7, 9].map((pageNo, i) => {
      const text = `${label} ${i + 1}: ${t('ribbonGroupText')}`
      return {
        text: whole ? text : captionBody(text, label),
        level: 1,
        style: 'TableofFigures',
        noPage: !options.pageNumbers,
        pageNo,
      }
    })
    return { lines, pageSep: plan.pageSep, columns: 1 }
  }

  const entries: Array<{ text: string; level: number }> = []
  if (plan.headings || plan.outline)
    for (let level = plan.from; level <= plan.to; level++)
      entries.push({ text: t('ribbonStyleHeadingN', { n: level }), level })
  for (const { name, level } of plan.styles) entries.push({ text: styleLabel({ name }, t), level })
  return {
    lines: entries.map(({ text, level }, i) => ({
      text,
      level,
      style: `TOC${level}`,
      noPage: plan.noPage(level),
      pageNo: 2 * i + 1,
    })),
    pageSep: plan.pageSep,
    columns: 1,
  }
}

/** px of the sample per point of the document */
const PX_PER_PT = 0.9
const px = (twips: number) => Math.min(14, Math.max(0, (twips / 20) * PX_PER_PT))

/** a line's look: the entry style as the document has it, under what the chosen format makes of it */
export function sampleLineStyle(
  kind: IndexTablesKind,
  format: TableFormat,
  line: SampleLine,
  styles: StyleMap,
): CSSProperties {
  const styleId = documentStyleId(line.style ?? '', styles)
  const own = styles.get(styleId)?.display
  const base = styles.get(defaultParagraphStyleId(styles) ?? '')?.display
  const up = formatStyleUpserts(kind, format, styles, undefined).find((s) => s.styleId === styleId)
  const r = up?.rPr
  const p = up?.pPr
  const caps = r ? (r.caps ? 'all' : r.smallCaps ? 'small' : 'none') : (own?.caps ?? 'none')
  // a size the format clears falls back to the default paragraph style's
  const half = r ? (r.sizeHalfPoints ?? base?.sizeHalfPoints) : own?.sizeHalfPoints
  const align = p ? p.align : own?.align
  // without an indent of its own an entry steps in by its level, as on the page
  const indent = line.indent ?? own?.indentLeftTwips
  return {
    fontSize: Math.min(14, Math.max(8, ((half ?? 24) / 2) * PX_PER_PT)),
    fontWeight: (r ? r.bold : own?.bold) ? 700 : 400,
    fontStyle: (r ? r.italic : own?.italic) ? 'italic' : 'normal',
    textDecoration: (r ? r.underline : own?.underline) ? 'underline' : 'none',
    textTransform: caps === 'all' ? 'uppercase' : 'none',
    fontVariant: caps === 'small' ? 'small-caps' : 'normal',
    justifyContent: align === 'center' ? 'center' : align === 'right' ? 'flex-end' : 'flex-start',
    marginTop: px((p ? p.spaceBeforeTwips : own?.spaceBeforeTwips) ?? 0),
    marginBottom: px((p ? p.spaceAfterTwips : own?.spaceAfterTwips) ?? 0),
    paddingInlineStart:
      indent !== undefined
        ? Math.min(60, Math.max(0, (indent / 20) * PX_PER_PT))
        : `${1.5 * (Math.min(line.level, 4) - 1)}em`,
  }
}
