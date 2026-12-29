import { describe, expect, it } from 'vitest'

import { judgePress, type TabPress } from '../src/shared/tab-press'

/**
 * Whose a press on the tab bar is (src/shared/tab-press.ts): the second press
 * of a double-click belongs to the tab the first one chose, wherever the strip
 * has moved things in between — it never closes a tab, switches to another or
 * opens the "+" menu.
 */

const press = (count: number, tabId: string | null, where: 'body' | 'close' | 'rename' = 'body') =>
  ({ count, tabId, onClose: where === 'close', inRename: where === 'rename' }) satisfies TabPress

/** feed a run of presses, as the bar does, and collect what each was judged to be */
function run(presses: TabPress[]) {
  let began: string | null = null
  return presses.map((next) => {
    const judged = judgePress(began, next)
    began = judged.began
    return judged.verdict
  })
}

describe('judgePress — a double-click on a tab', () => {
  it('lets both presses through while the tab stays under the pointer', () => {
    expect(run([press(1, 't4'), press(2, 't4')])).toEqual([{ kind: 'pass' }, { kind: 'pass' }])
  })

  it('never lets the second press reach the close button that slid under the pointer', () => {
    // the first press made t4 the current tab; it grew, and its × is now where the pointer is
    expect(run([press(1, 't4'), press(2, 't4', 'close')])).toEqual([
      { kind: 'pass' },
      { kind: 'redirect', tabId: 't4', rename: true },
    ])
  })

  it('gives the second press to the first tab when a neighbour slid under the pointer', () => {
    expect(run([press(1, 't4'), press(2, 't5')])[1]).toEqual({
      kind: 'redirect',
      tabId: 't4',
      rename: true,
    })
    // … even onto the neighbour's own close button
    expect(run([press(1, 't4'), press(2, 't5', 'close')])[1]).toEqual({
      kind: 'redirect',
      tabId: 't4',
      rename: true,
    })
  })

  it('gives it to the first tab when "+" or the blank strip is under the pointer by then', () => {
    expect(run([press(1, 't4'), press(2, null)])[1]).toEqual({
      kind: 'redirect',
      tabId: 't4',
      rename: true,
    })
  })

  it('keeps a third and fourth press away from other tabs too, without renaming again', () => {
    const verdicts = run([press(1, 't4'), press(2, 't4', 'close'), press(3, 't4', 'close')])
    expect(verdicts[2]).toEqual({ kind: 'redirect', tabId: 't4', rename: false })
  })

  it('leaves presses inside the rename box to the box', () => {
    expect(run([press(1, 't4'), press(2, 't4'), press(3, 't4', 'rename')])[2]).toEqual({
      kind: 'pass',
    })
  })
})

describe('judgePress — what is not a double-click on a tab', () => {
  it('closes one tab after another when the presses began on a close button', () => {
    // five quick closes in a row arrive with click counts 1…5
    const verdicts = run([1, 2, 3, 4, 5].map((count) => press(count, `t${count}`, 'close')))
    expect(verdicts.every((verdict) => verdict.kind === 'pass')).toBe(true)
  })

  it('takes a quick press on a tab after a close as a plain press', () => {
    // nothing slid under the pointer after the close: the second press lands on a tab
    expect(run([press(1, 't4', 'close'), press(2, 't6')])[1]).toEqual({ kind: 'pass' })
  })

  it('takes a multi-click that began on "+" or the blank strip as it comes', () => {
    expect(run([press(1, null), press(2, 't2', 'close')])[1]).toEqual({ kind: 'pass' })
  })

  it('starts over with every first press', () => {
    const verdicts = run([press(1, 't4'), press(2, 't5'), press(1, 't5'), press(2, 't5')])
    expect(verdicts[1]!.kind).toBe('redirect')
    expect(verdicts[2]).toEqual({ kind: 'pass' })
    expect(verdicts[3]).toEqual({ kind: 'pass' })
  })
})
