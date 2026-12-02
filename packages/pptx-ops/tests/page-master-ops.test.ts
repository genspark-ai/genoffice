import { describe, it, expect } from 'vitest'
import {
  createBlankPptx,
  ensurePageMaster,
  notesPageFrames,
  openPptx,
  pageMasterPlaceholders,
  readHandoutSetup,
  readPageHeaderFooter,
  parseMasterPart,
  savePptx,
} from '@genoffice/pptx-engine'
import type { TextElement } from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

async function deck() {
  const opened = await openPptx(await createBlankPptx())
  const notes = ensurePageMaster(opened.archive, 'notes')!
  const handout = ensurePageMaster(opened.archive, 'handout')!
  return { opened, notes, handout }
}

describe('ops on the notes and handout masters', () => {
  it('shows and hides placeholders, creating the master a deck lacks', async () => {
    const opened = await openPptx(await createBlankPptx())
    const hide = runTxn(opened, {
      ops: [{ op: 'setMasterPlaceholder', master: 'handout', placeholder: 'dt', visible: false }],
    })
    expect(hide.applied).toBe(true)
    expect(pageMasterPlaceholders(opened.archive, 'handout')).toEqual(['hdr', 'ftr', 'sldNum'])
    expect(pageMasterPlaceholders(opened.archive, 'notes')).toEqual([])

    const again = runTxn(opened, {
      ops: [{ op: 'setMasterPlaceholder', master: 'handout', placeholder: 'dt', visible: false }],
    })
    expect(again.applied).toBe(false)
    const wrong = runTxn(opened, {
      ops: [{ op: 'setMasterPlaceholder', master: 'handout', placeholder: 'body', visible: true }],
    })
    expect(wrong.applied).toBe(false)

    const show = runTxn(opened, {
      ops: [{ op: 'setMasterPlaceholder', master: 'handout', placeholder: 'dt', visible: true }],
    })
    expect(show.applied).toBe(true)
    expect(pageMasterPlaceholders(opened.archive, 'handout')).toEqual([
      'hdr',
      'dt',
      'ftr',
      'sldNum',
    ])
  })

  it('Header and Footer for notes and handouts is one op, refused when nothing would change', async () => {
    const opened = await openPptx(await createBlankPptx())
    const settings = { header: 'Draft', footer: null, date: null, pageNumber: true }
    const op = { op: 'applyPageHeaderFooter', settings }
    const dry = runTxn(opened, { ops: [op], dryRun: true })
    expect(dry.failures ?? []).toEqual([])
    expect(readPageHeaderFooter(opened.archive).header).toBeNull()

    const r = runTxn(opened, { ops: [op] })
    expect(r.applied).toBe(true)
    expect(r.records![0]!.after).toEqual(settings)
    expect(readPageHeaderFooter(opened.archive)).toEqual(settings)
    expect(runTxn(opened, { ops: [op] }).applied).toBe(false)
    const wrong = runTxn(opened, {
      ops: [{ op: 'applyPageHeaderFooter', settings: { header: 1, pageNumber: true } }],
    })
    expect(wrong.applied).toBe(false)

    const reopened = await openPptx(await savePptx(opened))
    expect(readPageHeaderFooter(reopened.archive)).toEqual(settings)
  })

  it('moves a placeholder and formats its text; every other part stays byte for byte', async () => {
    const { opened, notes, handout } = await deck()
    const before = new Map(opened.archive.entries)
    // the app seeds the transaction with the master it is showing, whose ids the edit names
    const master = parseMasterPart(opened.archive, notes)!
    const body = master.elements.find((e) => e.placeholder === 'body')!
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setTransform',
          target: { part: notes, el: body.id },
          box: { x: 400000, y: 5000000, cx: 6000000, cy: 3000000 },
        },
        {
          op: 'setText',
          target: { part: notes, el: body.id },
          paragraphs: [{ runs: [{ text: 'Notes text', bold: true, fontSize: 16 }] }],
        },
      ],
      parts: new Map([[notes, master]]),
    })
    expect(r.error).toBeUndefined()
    expect(r.applied).toBe(true)
    for (const [path, bytes] of before) {
      if (path === notes) continue
      const now = Buffer.from(opened.archive.readBytes(path)!)
      expect(now.equals(Buffer.from(bytes)), path).toBe(true)
    }
    expect(before.has(handout)).toBe(true)

    const reopened = await openPptx(await savePptx(opened))
    expect(notesPageFrames(reopened.archive)!.body).toEqual({
      x: 400000,
      y: 5000000,
      cx: 6000000,
      cy: 3000000,
    })
    const saved = parseMasterPart(reopened.archive, notes)!
    expect(saved.elements.map((e) => e.placeholder)).toEqual([
      'hdr',
      'dt',
      'sldImg',
      'body',
      'ftr',
      'sldNum',
    ])
    const run = (saved.elements[3] as TextElement).text!.paragraphs[0]!.runs[0]!
    expect(run).toMatchObject({ text: 'Notes text', bold: true, fontSize: 16 })
    expect(reopened.archive.readText(notes)).toContain('<p:notesStyle>')
  })

  it('refuses a part that is no master of the deck', async () => {
    const opened = await openPptx(await createBlankPptx())
    const r = runTxn(opened, {
      ops: [
        {
          op: 'setTransform',
          target: { part: 'ppt/notesMasters/notesMaster1.xml', el: 'x' },
          box: { x: 0, y: 0, cx: 1, cy: 1 },
        },
      ],
    })
    expect(r.applied).toBe(false)
  })

  it('turns the handout page, refused when unchanged; slides per page is not an op: the file does not keep it', async () => {
    const { opened, notes } = await deck()
    const run = (op: Record<string, unknown>) =>
      runTxn(opened, { ops: [{ op: 'setHandoutSetup', ...op }] }).applied
    expect(run({ orientation: 'landscape' })).toBe(true)
    expect(readHandoutSetup(opened)).toEqual({ slidesPerPage: null, orientation: 'landscape' })
    expect(notesPageFrames(opened.archive)!.page).toEqual({ cx: 9144000, cy: 6858000 })
    expect(run({ orientation: 'landscape' })).toBe(false)
    expect(run({ slidesPerPage: 4 })).toBe(false)
    expect(
      [...opened.archive.entries.keys()].some((k) =>
        /prnPr/.test(opened.archive.readText(k) ?? ''),
      ),
    ).toBe(false)
    expect(run({ orientation: 'sideways' })).toBe(false)
    expect(run({})).toBe(false)

    // an edit after the page turned lands on the turned master
    const master = parseMasterPart(opened.archive, notes)!
    const body = master.elements.find((e) => e.placeholder === 'body')!
    const moved = runTxn(opened, {
      ops: [
        { op: 'setHandoutSetup', orientation: 'portrait' },
        {
          op: 'setTransform',
          target: { part: notes, el: body.id },
          box: { x: 1, y: 2, cx: 3, cy: 4 },
        },
      ],
      parts: new Map([[notes, master]]),
    })
    // the model seeded before the turn is stale: the transaction is refused whole
    expect(moved.applied).toBe(false)
    expect(readHandoutSetup(opened).orientation).toBe('landscape')
  })
})
