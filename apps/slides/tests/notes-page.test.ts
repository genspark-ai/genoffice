import { createHash } from 'node:crypto'
import { describe, expect, it } from 'vitest'
import { notesPageKeyStep, notesPageLayout } from '../src/shared/notes-page'
import { NOTES_PAGE, buildPrintDocumentHtml } from '../src/shared/print-html'
import { handoutSlideBoxes } from '../src/shared/handout-page'

describe('Notes Page view geometry', () => {
  it('places the slide image and the notes where PowerPoint does, on a page scaled to fit', () => {
    const page = notesPageLayout(827, 2000, 4 / 3)
    expect(page.scale).toBe(100)
    expect(page.pageW).toBe(827)
    expect(page.pageH).toBe(1169)
    // the slide image: 60% of the page width, centred, 12.5% down
    expect(page.slideW).toBe(Math.round(827 * 0.6))
    expect(page.slideH).toBe(Math.round((827 * 0.6) / (4 / 3)))
    expect(page.slideX).toBe(Math.round(827 * 0.2))
    expect(page.slideY).toBe(Math.round(1169 * 0.125 + (1169 * 0.3375 - (827 * 0.6) / (4 / 3)) / 2))
    // the notes: 80% wide, from 48.1% of the page height, 39.4% tall
    expect(page.notesX).toBe(Math.round(827 * 0.1))
    expect(page.notesW).toBe(Math.round(827 * 0.8))
    expect(page.notesY).toBe(Math.round(1169 * 0.48125))
    expect(page.notesH).toBe(Math.round(1169 * 0.39375))
    expect(page.fontPx).toBeCloseTo((11 / 72) * 100)
  })

  it('fits the height when that is the tighter side, and keeps the page ratio', () => {
    const page = notesPageLayout(2000, 584.5, 4 / 3)
    expect(page.pageH).toBe(585)
    expect(page.pageW / page.pageH).toBeCloseTo(NOTES_PAGE.width / NOTES_PAGE.height, 2)
    expect(page.notesY + page.notesH).toBeLessThanOrEqual(page.pageH)
  })

  it('fits any slide inside the image box, centred, so the notes always keep their area', () => {
    for (const ratio of [16 / 9, 4 / 3, 1, 9 / 16]) {
      const page = notesPageLayout(827, 2000, ratio)
      expect(page.slideW).toBeLessThanOrEqual(Math.round(827 * 0.6))
      expect(page.slideH).toBeLessThanOrEqual(Math.round(1169 * 0.3375))
      expect(page.slideW / page.slideH).toBeCloseTo(ratio, 1)
      expect(Math.abs(page.slideX + page.slideW / 2 - 827 / 2)).toBeLessThanOrEqual(1)
      expect(page.slideY + page.slideH).toBeLessThanOrEqual(page.notesY)
      expect(page.notesH).toBe(Math.round(1169 * 0.39375))
    }
  })

  it('stays readable in a space too small for it', () => {
    expect(notesPageLayout(10, 10, 16 / 9).scale).toBe(24)
  })

  it("prints a landscape deck's notes page as before", () => {
    const html = buildPrintDocumentHtml({
      layout: 'notes',
      srcs: ['data:image/png;base64,AA=='],
      notes: ['n'],
      ratio: 16 / 9,
    })
    expect(html).toContain('.page.notes { padding: 0.5in; display: flex; flex-direction: column; }')
    expect(html).toContain('.page.notes img { width: 100%; height: auto; border: 1px solid #bbb; }')
    expect(html).toContain(
      '.page.notes .note { margin-top: 0.3in; font-size: 11pt; line-height: 1.5; white-space: pre-wrap; }',
    )
  })

  it('prints a landscape deck byte for byte as it did before portrait slides were capped', () => {
    const sha = (ratio: number, orientation: 'portrait' | 'landscape') =>
      createHash('sha256')
        .update(
          buildPrintDocumentHtml({
            layout: 'notes',
            srcs: ['data:image/png;base64,AA=='],
            notes: ['a\nb'],
            ratio,
            orientation,
          }),
        )
        .digest('hex')
    for (const ratio of [16 / 9, 4 / 3, 16 / 10]) {
      expect(sha(ratio, 'portrait')).toBe(
        '5f6488ed5a50dd4658a5f9ed908b3c717422e5b8efecab205e5b14a5a3738de4',
      )
      expect(sha(ratio, 'landscape')).toBe(
        'c2522a02187c68a19972c87dfb1f629f3dd69c61ea4022f5aa0cdcb8189bbbc3',
      )
    }
  })

  it('prints a portrait slide at its share of the page, so the notes stay on the page', () => {
    const html = buildPrintDocumentHtml({
      layout: 'notes',
      srcs: ['data:image/png;base64,AA=='],
      notes: ['n'],
      ratio: 9 / 16,
    })
    expect(html).toContain(
      '.page.notes img { width: auto; max-height: 55%; align-self: center; border: 1px solid #bbb; }',
    )
  })

  it('uses the numbers the printed notes page is built from', () => {
    const html = buildPrintDocumentHtml({
      layout: 'notes',
      srcs: ['data:image/png;base64,AA=='],
      notes: ['n'],
      ratio: 16 / 9,
    })
    expect(html).toContain(`.page.notes { padding: ${NOTES_PAGE.padding}in;`)
    expect(html).toContain(`margin-top: ${NOTES_PAGE.gap}in; font-size: ${NOTES_PAGE.fontPt}pt;`)
  })
})

describe('a deck with a notes master', () => {
  const frames = {
    page: { cx: 6858000, cy: 9144000 },
    slideImage: { x: 685800, y: 1143000, cx: 5486400, cy: 3086100 },
    body: { x: 1714500, y: 5486400, cx: 3429000, cy: 2743200 },
  }

  it("lays the Notes Page view out on the master's page and boxes", () => {
    const page = notesPageLayout(750, 1000, 16 / 9, frames)
    expect([page.pageW, page.pageH]).toEqual([750, 1000])
    expect([page.slideX, page.slideY, page.slideW, page.slideH]).toEqual([75, 125, 600, 338])
    expect([page.notesX, page.notesY, page.notesW, page.notesH]).toEqual([188, 600, 375, 300])
    // a 4:3 slide is fitted inside the slide image box and centred
    const narrow = notesPageLayout(750, 1000, 4 / 3, frames)
    expect([narrow.slideX, narrow.slideW, narrow.slideH]).toEqual([150, 450, 338])
  })

  it("falls back to PowerPoint's own place for a placeholder the master does not show", () => {
    const { slideImage: _hidden, ...noImage } = frames
    const page = notesPageLayout(750, 1000, 16 / 9, noImage)
    const plain = notesPageLayout(750, 1000, 16 / 9, { page: frames.page })
    expect([page.slideX, page.slideY, page.slideW]).toEqual([
      plain.slideX,
      plain.slideY,
      plain.slideW,
    ])
    expect(page.notesX).toBe(188)
    expect(notesPageLayout(750, 1000, 16 / 9, null)).toEqual(notesPageLayout(750, 1000, 16 / 9))
  })

  const print = (over: Partial<Parameters<typeof buildPrintDocumentHtml>[0]>) =>
    buildPrintDocumentHtml({
      layout: 'notes',
      srcs: ['data:image/png;base64,AA=='],
      notes: ['n'],
      ratio: 16 / 9,
      ...over,
    })

  it('prints a portrait notes page with the same two boxes', () => {
    const html = print({ notesFrames: frames })
    expect(html).toContain('.page.notes { position: relative; }')
    expect(html).toContain(
      '.page.notes img { position: absolute; left: 10%; top: 12.5%; width: 80%; height: 33.75%; object-fit: contain; }',
    )
    expect(html).toContain(
      '.page.notes .note { position: absolute; left: 25%; top: 60%; width: 50%; height: 30%; overflow: hidden;',
    )
  })

  it("fits the master's page on landscape paper and centres it; a deck without a master prints as before", () => {
    const html = print({ notesFrames: frames, orientation: 'landscape' })
    // a 7.5 x 10 in page on 11.69 x 8.27 in paper
    expect(html).toContain(
      '.page.notes .sheet { position: absolute; left: 2.744in; top: 0in; width: 6.203in; height: 8.27in; }',
    )
    expect(html).toContain('<div class="page notes"><div class="sheet"><img ')
    // a landscape master fills landscape paper's height or width, whichever comes first
    const turned = { ...frames, page: { cx: 9144000, cy: 6858000 } }
    expect(print({ notesFrames: turned, orientation: 'landscape' })).toContain(
      '.page.notes .sheet { position: absolute; left: 0.332in; top: 0in; width: 11.027in; height: 8.27in; }',
    )
    expect(print({ notesFrames: null })).toBe(print({}))
    expect(print({ notesFrames: null, orientation: 'landscape' })).toBe(
      print({ orientation: 'landscape' }),
    )
    // texts without a master to place them are not drawn
    expect(print({ notesTexts: [[text]] })).toBe(print({}))
  })

  const text = {
    type: 'ftr' as const,
    box: { x: 0, y: 8229600, cx: 3429000, cy: 457200 },
    text: 'Internal <draft>\nline 2',
    align: 'r' as const,
    anchor: 'b' as const,
    sizePt: 12,
  }

  it('prints the header, date, footer and page number where the master has them', () => {
    const html = print({ notesFrames: frames, notesTexts: [[text]] })
    // sized with the sheet: 12 pt on a page scaled 8.27 / 7.5
    expect(html).toContain(
      '<div class="pf" style="position: absolute; left: 0%; top: 90%; width: 50%; height: 5%; font-size: 13.232pt; ' +
        'justify-content: flex-end; align-items: flex-end; text-align: right;">Internal &lt;draft&gt;<br>line 2</div></div></div>',
    )
    // the second page has none
    const two = buildPrintDocumentHtml({
      layout: 'notes',
      srcs: ['data:image/png;base64,AA==', 'data:image/png;base64,AB=='],
      notes: ['a', 'b'],
      ratio: 16 / 9,
      notesFrames: frames,
      notesTexts: [[text]],
    })
    expect(two.match(/class="pf"/g)).toHaveLength(1)
    expect(two).toContain('<div class="note">b</div></div></div>')
  })
})

describe('handouts', () => {
  it('outlines the slides of each count on the handout master, inside the page', () => {
    for (const [w, h] of [
      [540, 720],
      [720, 540],
    ] as const) {
      for (const n of [1, 2, 3, 4, 6, 9] as const) {
        const boxes = handoutSlideBoxes(n, w, h, 16 / 9)
        expect(boxes, `${n} on ${w}x${h}`).toHaveLength(n)
        for (const b of boxes) {
          expect(b.w / b.h).toBeCloseTo(16 / 9, 1)
          expect(b.x).toBeGreaterThanOrEqual(0)
          expect(b.y).toBeGreaterThanOrEqual(0)
          expect(b.x + b.w).toBeLessThanOrEqual(w)
          expect(b.y + b.h).toBeLessThanOrEqual(h)
        }
        // no two overlap
        for (const [i, a] of boxes.entries()) {
          for (const b of boxes.slice(i + 1)) {
            const apart =
              a.x + a.w <= b.x || b.x + b.w <= a.x || a.y + a.h <= b.y || b.y + b.h <= a.y
            expect(apart, `${n} on ${w}x${h}`).toBe(true)
          }
        }
      }
    }
    // six turn with the page: two columns upright, three on its side
    expect(new Set(handoutSlideBoxes(6, 540, 720, 16 / 9).map((b) => b.x)).size).toBe(2)
    expect(new Set(handoutSlideBoxes(6, 720, 540, 16 / 9).map((b) => b.x)).size).toBe(3)
  })
})

describe('Notes Page view keys', () => {
  const free = { overlayOpen: false, inField: false, inNotes: false }

  it('turns pages with Page Up / Page Down and the arrows', () => {
    expect(notesPageKeyStep('PageDown', free)).toBe(1)
    expect(notesPageKeyStep('PageUp', free)).toBe(-1)
    expect(notesPageKeyStep('ArrowRight', free)).toBe(1)
    expect(notesPageKeyStep('ArrowUp', free)).toBe(-1)
    expect(notesPageKeyStep('a', free)).toBeNull()
  })

  it('leaves the arrows to the caret while typing notes, and still pages', () => {
    const typing = { overlayOpen: false, inField: true, inNotes: true }
    expect(notesPageKeyStep('ArrowDown', typing)).toBeNull()
    expect(notesPageKeyStep('PageDown', typing)).toBe(1)
  })

  it('takes no key from an open dialog or from another field', () => {
    for (const key of ['PageDown', 'PageUp', 'ArrowDown', 'ArrowLeft']) {
      expect(notesPageKeyStep(key, { ...free, overlayOpen: true })).toBeNull()
      expect(notesPageKeyStep(key, { ...free, inField: true })).toBeNull()
    }
  })
})
