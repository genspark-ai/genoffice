import { describe, expect, it } from 'vitest'
import type { HeaderFooter, HfImage, SectionInfo, SectionSettings } from '@genoffice/docx-engine'
import { hfFloatPagePos, hfFooterBodyObstacles, hfStripGeom } from '../src/renderer/editor/hf-dom'
import { seededHfObstacle } from '../src/renderer/editor/wrap-obstacles'
import { hfPageBodyObstacles, sectionHfHeights } from '../src/renderer/hf-heights'
import { pageMargins } from '../src/renderer/page-margins'
import { sectionGeoms } from '../src/renderer/pagination-sections'
import { computeSectionedSlicesF2 } from '../src/renderer/pagination-slices'
import type { BlockBox } from '../src/renderer/pagination-types'

/**
 * A floating footer picture that stands above the footer. Measured in Word for
 * Mac (Letter, 1 in margins, 36 lines of 18 pt a page, the picture's top 1.5 in
 * above the bottom margin):
 *  - top and bottom wrap, or a square wrap across the whole column: 30 lines a
 *    page, the body ends at the picture's top;
 *  - square or tight wrap 1.2 in wide at the left: 36 lines a page, the last 6
 *    start at the picture's right edge; at the right or in the middle the lines
 *    stop at it or pass it, and a picture that leaves 0.5 in still has them beside it;
 *  - in front of the text, or no picture: 36 lines a page.
 */

// Letter, one inch margins, footer half an inch from the edge: the body is 864 px high
const LINE = 24
const footer = { text: 'Footer', pageNumber: false } as HeaderFooter
const section = (titlePg = false, settings: Partial<SectionSettings> = {}): SectionInfo =>
  ({
    startType: 'nextPage',
    lastBlockIndex: 99,
    titlePg,
    settings: {
      pageWidth: 12240,
      pageHeight: 15840,
      marginLeft: 1440,
      marginRight: 1440,
      marginTop: 1440,
      marginBottom: 1440,
      headerDist: 720,
      footerDist: 720,
      ...settings,
    },
  }) as unknown as SectionInfo

/** 120 x 100 with text above and below only, its top 100 px above the body's end
 *  (the page is 1056 px high) */
const picture = (more: Partial<HfImage> = {}): HfImage => ({
  dataUrl: 'data:image/png;base64,AA==',
  floating: true,
  wrap: 'topBottom',
  widthPx: 120,
  heightPx: 100,
  posHRel: 'margin',
  posXPx: 0,
  posVRel: 'page',
  posYPx: 860,
  ...more,
})

/** where the pages of 100 one-line paragraphs start, in lines */
function pageStarts(
  images: Partial<Record<'default' | 'first' | 'even', HfImage[]>>,
  opts: {
    titlePg?: boolean
    evenOddHf?: boolean
    mirrorMargins?: boolean
    settings?: Partial<SectionSettings>
    strip?: HeaderFooter
    startAt?: number
  } = {},
): number[] {
  const secs = [{ ...section(opts.titlePg, opts.settings), pageNumberStart: opts.startAt }]
  const heights = sectionHfHeights(
    secs,
    (_i, kind, variant) =>
      kind === 'footer'
        ? { value: opts.strip ?? footer, images: images[variant] }
        : { value: null },
    {
      titlePg: !!opts.titlePg,
      evenOddHf: !!opts.evenOddHf,
      mirrorMargins: opts.mirrorMargins,
    },
  )
  const blocks = Array.from({ length: 100 }, (_, i) => ({
    top: i * LINE,
    height: LINE,
    section: 0,
  })) as unknown as BlockBox[]
  return computeSectionedSlicesF2(blocks, sectionGeoms(secs, heights), 100 * LINE).map(
    (s) => s.start / LINE,
  )
}

const PLAIN = [0, 36, 72]

describe('body lines and a floating picture that stands above the footer', () => {
  it('ends every page at the top of the picture', () => {
    // 764 px of body: 31 lines instead of 36
    expect(pageStarts({ default: [picture()] })).toEqual([0, 31, 62, 93])
    // a square wrap that covers the column leaves no line a place beside it
    for (const wrap of ['square', 'tight'] as const)
      expect(pageStarts({ default: [picture({ wrap, widthPx: 624 })] })).toEqual([0, 31, 62, 93])
    expect(
      pageStarts({ default: [picture({ wrap: 'square', posXPx: 20, widthPx: 584 })] }),
    ).toEqual([0, 31, 62, 93])
  })

  it('keeps the page whole when lines fit beside a side-wrapped picture', () => {
    for (const wrap of ['square', 'tight', 'through'] as const) {
      expect(pageStarts({ default: [picture({ wrap })] })).toEqual(PLAIN)
      expect(pageStarts({ default: [picture({ wrap, posXPx: 504 })] })).toEqual(PLAIN)
      expect(pageStarts({ default: [picture({ wrap, posXPx: 252 })] })).toEqual(PLAIN)
    }
    // 48 px (0.5 in) left free beside a wide one
    expect(
      pageStarts({ default: [picture({ wrap: 'square', posXPx: 48, widthPx: 576 })] }),
    ).toEqual(PLAIN)
    // also when it starts in the upper half of the page
    expect(
      pageStarts({ default: [picture({ wrap: 'square', posYPx: 288, heightPx: 720 })] }),
    ).toEqual(PLAIN)
  })

  it('hands the body such a picture as an obstacle for its lines', () => {
    const geom = hfStripGeom(section().settings)
    const body = { top: 96, bottom: 96 }
    const of = (more: Partial<HfImage>) =>
      hfFooterBodyObstacles([picture({ wrap: 'square', ...more })], geom, 20, body)
    // column px from the body's top: the body is 864 px high, the picture starts 100 px above its end
    expect(of({})).toEqual([{ left: 0, right: 120, top: 764, bottom: 864 }])
    expect(of({ posXPx: 504 })).toEqual([{ left: 504, right: 624, top: 764, bottom: 864 }])
    expect(of({ wrapDistPx: { l: 4, r: 12, t: 6, b: 8 } })).toEqual([
      { left: -4, right: 132, top: 758, bottom: 872 },
    ])
    // the pictures that end the body, share the text's place or stay in the margin shape no line
    expect(of({ widthPx: 624 })).toEqual([])
    expect(of({ wrap: 'topBottom' })).toEqual([])
    expect(of({ wrap: 'none' })).toEqual([])
    expect(of({ behind: true })).toEqual([])
    expect(of({ posYPx: 970, heightPx: 40 })).toEqual([])
    expect(of({ posHRel: 'page', posXPx: 740 })).toEqual([])
  })

  it('puts the obstacles of a mirrored even page where its pictures are drawn on the canvas', () => {
    // inside margin 192 px (the canvas padding), outside 48 px: an even page's blocks are
    // drawn 144 px to the left, its text column from 48 px
    const { settings } = section(false, { marginLeft: 2880, marginRight: 720 })
    const hf = { headerPx: 20, footerPx: 20 }
    const onCanvas = (at: Partial<HfImage>, pageNo: number, mirrorMargins = true) => {
      const images = {
        header: [picture({ wrap: 'square', ...at, posYPx: 60 })],
        footer: [picture({ wrap: 'square', ...at })],
      }
      return hfPageBodyObstacles(images, settings, { pageNo, hf }, { mirrorMargins }).map((o) => {
        const { left, right, top, bottom } = seededHfObstacle(o, 192, 96)
        return [left, right, top, bottom]
      })
    }
    /** paper x the float layer draws the picture at, from the page's own margins */
    const drawnAt = (at: Partial<HfImage>, pageNo: number) => {
      const side = pageMargins(settings, pageNo, true)
      const px = (twips: number) => (twips / 1440) * 96
      return hfFloatPagePos(picture(at), {
        pageW: 816,
        pageH: 1056,
        marginLeft: px(side.left),
        marginRight: px(side.right),
        marginTop: 96,
        marginBottom: 96,
        headerDist: 48,
        sectMarginTop: 96,
      }).x
    }
    // 300 to 420 px from the paper's left edge on every page
    const paper = { posHRel: 'page', posXPx: 300 } as const
    expect(drawnAt(paper, 2)).toBe(300)
    const rows = [
      [300, 420, 60, 160],
      [300, 420, 860, 960],
    ]
    expect(onCanvas(paper, 1)).toEqual(rows)
    expect(onCanvas(paper, 2)).toEqual(rows)
    // at the left margin: 192 px on odd pages, 48 px on even ones
    const margin = { posHRel: 'margin', posXPx: 0 } as const
    expect([drawnAt(margin, 1), drawnAt(margin, 2)]).toEqual([192, 48])
    expect(onCanvas(margin, 1).map(([l, r]) => [l, r])).toEqual([
      [192, 312],
      [192, 312],
    ])
    expect(onCanvas(margin, 2).map(([l, r]) => [l, r])).toEqual([
      [48, 168],
      [48, 168],
    ])
    expect(onCanvas(margin, 2, false)).toEqual(onCanvas(margin, 1))
  })

  it('measures an offset from the footer paragraph from the top of the footer', () => {
    const [, second] = pageStarts({ default: [picture({ posVRel: 'paragraph', posYPx: -120 })] })
    expect(second).toBeLessThan(36)
    expect(second).toBeGreaterThan(28)
  })

  it('takes the upright box of a turned picture', () => {
    // 120 x 100 at 90 degrees stands 10 px higher: 754 px still hold 31 lines, 740 px hold 30
    expect(pageStarts({ default: [picture({ rotationDeg: 90 })] })[1]).toBe(31)
    expect(pageStarts({ default: [picture({ rotationDeg: 45 })] })[1]).toBe(30)
  })

  it('changes only the pages whose footer has the picture', () => {
    const one = [picture()]
    expect(pageStarts({ first: one }, { titlePg: true })).toEqual([0, 31, 67])
    expect(pageStarts({ even: one }, { evenOddHf: true })).toEqual([0, 36, 67])
  })

  it('measures a picture aligned to a margin from where a tall footer pushes that margin', () => {
    const aligned = [picture({ posVRel: 'margin', posYPx: undefined, posV: 'bottom' })]
    const tall = {
      text: 'x',
      pageNumber: false,
      paras: Array.from({ length: 12 }, () => ({ runs: [{ text: 'x' }] })),
    } as HeaderFooter
    // the picture stands on the pushed margin: its 100 px come off the shorter body
    const [, plain] = pageStarts({}, { strip: tall })
    const [, second] = pageStarts({ default: aligned }, { strip: tall })
    expect(plain).toBeLessThan(33)
    expect(plain - second).toBeGreaterThanOrEqual(4)
    expect(plain - second).toBeLessThanOrEqual(5)
  })

  it('looks at the side margins of the pages that show the picture when they are mirrored', () => {
    // 60 to 180 px from the left: inside the 192 px margin of odd pages, in the text of
    // even ones, whose left margin is 48 px
    const settings = { marginLeft: 2880, marginRight: 720 }
    const one = [picture({ posHRel: 'page', posXPx: 60 })]
    expect(pageStarts({ default: one }, { settings })).toEqual(PLAIN)
    // one footer for all pages: all of them keep clear
    const mirrored = { settings, mirrorMargins: true }
    expect(pageStarts({ default: one }, mirrored)).toEqual([0, 31, 62, 93])
    // a footer of their own for even pages: only the pages it stands over
    const own = { ...mirrored, evenOddHf: true }
    expect(pageStarts({ default: one }, own)).toEqual(PLAIN)
    expect(pageStarts({ even: one }, own)).toEqual([0, 36, 67])
    // a first page of its own: page 1 is odd, a document that starts at 2 is not
    const first = { ...mirrored, titlePg: true }
    expect(pageStarts({ first: one }, first)).toEqual(PLAIN)
    expect(pageStarts({ first: one }, { ...first, startAt: 2 })).toEqual([0, 31, 67])
  })

  it('leaves the pages alone when no picture has to be kept clear', () => {
    expect(pageStarts({})).toEqual(PLAIN)
    // inside the bottom margin
    expect(pageStarts({ default: [picture({ posYPx: 970, heightPx: 40 })] })).toEqual(PLAIN)
    // in front of and behind the text
    expect(pageStarts({ default: [picture({ wrap: 'none' })] })).toEqual(PLAIN)
    expect(pageStarts({ default: [picture({ behind: true })] })).toEqual(PLAIN)
    // beside the text column
    expect(pageStarts({ default: [picture({ posHRel: 'page', posXPx: 700 + 40 })] })).toEqual(PLAIN)
    // from the upper half of the page down
    expect(pageStarts({ default: [picture({ posYPx: 300, heightPx: 700 })] })).toEqual(PLAIN)
  })
})
