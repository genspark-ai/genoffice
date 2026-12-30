import { PAGE_MARK, type HeaderFooter, type HfParagraph, type Run } from '@genoffice/docx-engine'
import { t, type StringKey } from '../i18n/locale'

/**
 * The built-in headers and footers of Insert > Header / Footer. Like the cover
 * pages they are made of what a paragraph itself can carry (shading, borders,
 * tab stops, page fields), so the file holds exactly what the page shows.
 */
export type HfDesignKind = 'header' | 'footer'

export interface HfDesign {
  id: string
  nameKey: StringKey
  /** `width`: the text column in twips, which the tab stops divide */
  paras: (kind: HfDesignKind, width: number) => HfParagraph[]
}

const NAVY = '1F3864'
const BLUE = '2B579A'
const TEAL = '1C7C74'
const GRAY = '595959'
const RUST = 'B45F2B'

// every paragraph states its spacing: the document's Normal must not open the strip up
const line = (runs: Run[], format: Omit<HfParagraph, 'runs'> = {}): HfParagraph => ({
  spaceBefore: 0,
  spaceAfter: 0,
  lineSpacing: 1,
  lineRule: 'auto',
  ...format,
  runs,
})
const rightStop = (width: number): HfParagraph['tabStops'] => [{ pos: width, val: 'right' }]
const typeHere = () => `[${t('ribbonHfTypeHere')}]`
const title = () => `[${t('editorCoverTitle')}]`
const author = () => `[${t('editorCoverAuthor')}]`
const page = (look: Partial<Run> = {}): Run => ({ ...look, text: PAGE_MARK })

export const HF_DESIGNS: readonly HfDesign[] = [
  { id: 'blank', nameKey: 'ribbonHfBlank', paras: () => [line([{ text: typeHere() }])] },
  {
    id: 'blank-three',
    nameKey: 'ribbonHfBlankThree',
    paras: (_kind, width) => [
      line([{ text: `${typeHere()}\t${typeHere()}\t${typeHere()}` }], {
        tabStops: [{ pos: Math.round(width / 2), val: 'center' }, ...rightStop(width)!],
      }),
    ],
  },
  {
    id: 'austin',
    nameKey: 'ribbonHfAustin',
    paras: (kind) =>
      kind === 'header'
        ? [
            line([{ text: title(), color: BLUE, sizeHalfPoints: 20 }], {
              align: 'center',
              borders: 'b',
              borderLines: { b: { color: BLUE, szPt: 0.75, spacePt: 4 } },
            }),
          ]
        : [
            line([page({ color: BLUE, sizeHalfPoints: 20 })], {
              align: 'center',
              borders: 't',
              borderLines: { t: { color: BLUE, szPt: 0.75, spacePt: 4 } },
            }),
          ],
  },
  {
    id: 'badge',
    nameKey: 'editorCoverBadge',
    paras: (kind) => {
      const look = { color: 'FFFFFF', shading: RUST, bold: true }
      return [
        line([{ ...look, text: '\u00a0\u00a0' }, page(look), { ...look, text: '\u00a0\u00a0' }], {
          align: kind === 'header' ? 'right' : 'center',
        }),
      ]
    },
  },
  {
    id: 'banded',
    nameKey: 'editorCoverBanded',
    paras: (kind) => [
      line(
        [
          kind === 'header'
            ? { text: title(), color: 'FFFFFF', bold: true, caps: 'all' }
            : page({ color: 'FFFFFF', bold: true }),
        ],
        { align: 'center', shadingFill: NAVY },
      ),
    ],
  },
  {
    id: 'facet',
    nameKey: 'editorCoverFacet',
    paras: (kind, width) => [
      line(
        kind === 'header'
          ? [{ text: title(), color: TEAL, bold: true }]
          : [{ text: `${author()}\t`, color: GRAY }, page({ color: TEAL, bold: true })],
        {
          shadingFill: 'E3F1EF',
          borders: kind === 'header' ? 'b' : 't',
          borderLines: { [kind === 'header' ? 'b' : 't']: { color: TEAL, szPt: 3, spacePt: 1 } },
          ...(kind === 'footer' ? { tabStops: rightStop(width) } : {}),
        },
      ),
    ],
  },
  {
    id: 'grid',
    nameKey: 'ribbonHfGrid',
    paras: (kind, width) => [
      line(
        [
          { text: `${kind === 'header' ? title() : author()}\t`, color: GRAY },
          page({ color: GRAY, bold: true }),
        ],
        {
          tabStops: rightStop(width),
          borders: 'tb',
          borderLines: {
            t: { color: 'A6A6A6', szPt: 0.5, spacePt: 3 },
            b: { color: 'A6A6A6', szPt: 0.5, spacePt: 3 },
          },
        },
      ),
    ],
  },
  {
    id: 'retrospect',
    nameKey: 'ribbonHfRetrospect',
    paras: (kind, width) => [
      line(
        kind === 'header'
          ? [{ text: title(), color: RUST, caps: 'all', sizeHalfPoints: 18 }]
          : [
              { text: `${author()}\t`, color: 'FFFFFF', caps: 'all', sizeHalfPoints: 18 },
              page({ color: 'FFFFFF', sizeHalfPoints: 18 }),
            ],
        kind === 'header'
          ? {
              align: 'right',
              borders: 'b',
              borderLines: { b: { color: RUST, szPt: 2.25, spacePt: 3 } },
            }
          : { shadingFill: RUST, tabStops: rightStop(width) },
      ),
    ],
  },
]

/** the strip a design makes; null for an id the gallery does not have */
export function hfDesignValue(id: string, kind: HfDesignKind, width: number): HeaderFooter | null {
  const design = HF_DESIGNS.find((d) => d.id === id)
  if (!design) return null
  const paras = design.paras(kind, width)
  const text = paras.flatMap((p) => p.runs.map((r) => r.text)).join('')
  return { text, paras, replaces: true, ...(text.includes(PAGE_MARK) ? { pageNumber: true } : {}) }
}
