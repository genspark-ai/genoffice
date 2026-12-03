import { describe, it, expect } from 'vitest'
import {
  createBlankPptx,
  openPptx,
  readCustomShows,
  readShowSetup,
  savePptx,
} from '@genoffice/pptx-engine'
import { runTxn } from '../src/ops/executor'
import '../src/ops/index'

const setup = {
  loop: true,
  showNarration: false,
  showAnimation: false,
  useTimings: false,
  range: { start: 1, end: 1 },
}

describe('setShowSetup', () => {
  it('writes the show setup into the file, and a failed dry run leaves the deck as it was', async () => {
    const opened = await openPptx(await createBlankPptx())
    const before = readShowSetup(opened)

    const plan = runTxn(opened, { ops: [{ op: 'setShowSetup', setup }], dryRun: true })
    expect(plan.failures ?? []).toEqual([])
    expect(readShowSetup(opened)).toEqual(before)

    expect(runTxn(opened, { ops: [{ op: 'setShowSetup', setup }] }).applied).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    expect(readShowSetup(reopened)).toEqual({ ...setup, customShow: null, type: 'speaker' })
  })

  it('refuses a setup that changes nothing, and a range that runs backwards', async () => {
    const opened = await openPptx(await createBlankPptx())
    const same = runTxn(opened, { ops: [{ op: 'setShowSetup', setup: readShowSetup(opened) }] })
    expect(same.applied).toBe(false)
    const bad = runTxn(opened, {
      ops: [{ op: 'setShowSetup', setup: { ...setup, range: { start: 3, end: 2 } } }],
    })
    expect(bad.applied).toBe(false)
    expect(bad.failures![0]!.error).toContain('range')
  })

  it('names a custom show the deck has, and falls back to all slides when that show is removed', async () => {
    const opened = await openPptx(await createBlankPptx())
    const shows = [{ id: 0, name: 'Intro', slideIndexes: [0, 0, 7] }]
    const missing = runTxn(opened, {
      ops: [{ op: 'setShowSetup', setup: { ...setup, range: null, customShow: 0 } }],
    })
    expect(missing.applied).toBe(false)

    expect(runTxn(opened, { ops: [{ op: 'setCustomShows', shows }] }).applied).toBe(true)
    // an index past the last slide is not written
    expect(readCustomShows(opened)).toEqual([{ id: 0, name: 'Intro', slideIndexes: [0, 0] }])
    const named = { ...setup, range: null, customShow: 0, type: 'kiosk' as const }
    expect(runTxn(opened, { ops: [{ op: 'setShowSetup', setup: named }] }).applied).toBe(true)
    const reopened = await openPptx(await savePptx(opened))
    expect(readShowSetup(reopened)).toEqual(named)

    // a show without slides is not kept, and the setup that named it lets go
    const emptied = [{ id: 0, name: 'Intro', slideIndexes: [] }]
    expect(runTxn(reopened, { ops: [{ op: 'setCustomShows', shows: emptied }] }).applied).toBe(true)
    expect(readCustomShows(reopened)).toEqual([])
    expect(readShowSetup(reopened)).toMatchObject({ customShow: null, type: 'kiosk' })
    expect(runTxn(reopened, { ops: [{ op: 'setCustomShows', shows: [] }] }).applied).toBe(false)
  })
})
