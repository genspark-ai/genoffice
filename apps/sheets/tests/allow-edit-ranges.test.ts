import { describe, expect, it } from 'vitest'

import {
  checkRangeEntry,
  nextRangeName,
  pendingRangeEntry,
  type RangeEntryInputs,
} from '../src/renderer/allow-edit-ranges'

const named = (...names: string[]) => names.map((name) => ({ name, sqref: 'A1' }))
const inputs = (name: string, reference: string, password = ''): RangeEntryInputs => ({
  name,
  reference,
  password,
})

const NONE = { kind: 'none' }
const NAME_ERROR = { kind: 'error', field: 'name', text: 'dlgRangeNameTaken' }
const REFERENCE_ERROR = { kind: 'error', field: 'reference', text: 'dlgRangeRefInvalid' }
const added = (name: string, sqref: string, password?: string) => ({
  kind: 'add',
  range: password === undefined ? { name, sqref } : { name, sqref, password },
})

describe('nextRangeName', () => {
  it('counts on from the length of the list', () => {
    expect(nextRangeName([])).toBe('Range1')
    expect(nextRangeName(named('Budget', 'Totals'))).toBe('Range3')
  })

  it('skips a title the list already has', () => {
    expect(nextRangeName(named('Range2'))).toBe('Range3')
    expect(nextRangeName(named('Range3', 'Range4'))).toBe('Range5')
  })
})

describe('checkRangeEntry: what Add makes of the inputs', () => {
  it('takes a title and one cell or one block', () => {
    expect(checkRangeEntry(inputs('Budget', 'B2'), [])).toEqual(added('Budget', 'B2'))
    expect(checkRangeEntry(inputs(' Budget ', ' b2:c9 '), [])).toEqual(added('Budget', 'B2:C9'))
    expect(checkRangeEntry(inputs('Budget', '$B$2:$C$9'), [])).toEqual(added('Budget', 'B2:C9'))
  })

  it('keeps a password only when one is given', () => {
    expect(checkRangeEntry(inputs('Budget', 'B2', ' secret '), [])).toEqual(
      added('Budget', 'B2', 'secret'),
    )
    const blank = checkRangeEntry(inputs('Budget', 'B2', '   '), [])
    expect(blank).toEqual(added('Budget', 'B2'))
    expect(blank.kind === 'add' && 'password' in blank.range).toBe(false)
  })

  it('refuses a missing title and one in use, at the title', () => {
    expect(checkRangeEntry(inputs('', 'B2'), [])).toEqual(NAME_ERROR)
    expect(checkRangeEntry(inputs('  ', 'B2'), [])).toEqual(NAME_ERROR)
    expect(checkRangeEntry(inputs('Budget', 'B2'), named('Budget'))).toEqual(NAME_ERROR)
    // the title comes first when both are wrong
    expect(checkRangeEntry(inputs('', ''), [])).toEqual(NAME_ERROR)
  })

  it('refuses a missing range and one that is none, at the range', () => {
    for (const reference of ['', '  ', 'B', '2', 'B2:', 'B2:C', 'B2;C3', 'Sheet2!B2', 'B2 C3']) {
      expect(checkRangeEntry(inputs('Budget', reference), []), reference).toEqual(REFERENCE_ERROR)
    }
  })
})

describe('pendingRangeEntry: what OK makes of the inputs', () => {
  /// As the dialog opens on an empty list with A1 active, and as it stands after an Add.
  const OPENED = { name: 'Range1', reference: 'A1' }
  const AFTER_ADD = { name: 'Range2', reference: '' }
  const pending = (entry: RangeEntryInputs, seed = OPENED, ranges: ReturnType<typeof named> = []) =>
    pendingRangeEntry(entry, seed, ranges)

  it('has nothing to add while the inputs are as the dialog filled them', () => {
    expect(pending(inputs('Range1', 'A1'))).toEqual(NONE)
    expect(pending(inputs('Range2', ''), AFTER_ADD, named('Range1'))).toEqual(NONE)
    // nothing known to start the range from
    expect(pending(inputs('Range1', ''), { name: 'Range1', reference: '' })).toEqual(NONE)
  })

  it('has nothing to add when they were changed and put back', () => {
    expect(pending(inputs(' Range1 ', ' a1 ', '  '))).toEqual(NONE)
  })

  it('has nothing to add when the entry was given up: no range, no password', () => {
    expect(pending(inputs('Range1', ''))).toEqual(NONE)
    expect(pending(inputs('', ''))).toEqual(NONE)
    expect(pending(inputs('  ', '  ', '  '))).toEqual(NONE)
    expect(pending(inputs('', ''), AFTER_ADD, named('Range1'))).toEqual(NONE)
  })

  it('adds an entry whose range was typed', () => {
    expect(pending(inputs('Range1', 'b2:c9'))).toEqual(added('Range1', 'B2:C9'))
    expect(pending(inputs('Range2', 'D4'), AFTER_ADD, named('Range1'))).toEqual(
      added('Range2', 'D4'),
    )
  })

  it('adds an entry on the seeded range once the title or the password was typed', () => {
    expect(pending(inputs('Budget', 'A1'))).toEqual(added('Budget', 'A1'))
    expect(pending(inputs('Range1', 'A1', 'secret'))).toEqual(added('Range1', 'A1', 'secret'))
  })

  it('reports an entry without its range, at the range', () => {
    expect(pending(inputs('Budget', ''))).toEqual(REFERENCE_ERROR)
    expect(pending(inputs('Range1', '', 'secret'))).toEqual(REFERENCE_ERROR)
    expect(pending(inputs('Budget', ''), AFTER_ADD, named('Range1'))).toEqual(REFERENCE_ERROR)
    expect(pending(inputs('Range2', '', 'secret'), AFTER_ADD, named('Range1'))).toEqual(
      REFERENCE_ERROR,
    )
  })

  it('reports a range that is none, at the range', () => {
    expect(pending(inputs('Range1', 'A1:'))).toEqual(REFERENCE_ERROR)
    expect(pending(inputs('Range1', 'everything'))).toEqual(REFERENCE_ERROR)
  })

  it('reports a missing title and one in use, at the title', () => {
    expect(pending(inputs('', 'B2'))).toEqual(NAME_ERROR)
    expect(pending(inputs('', '', 'secret'))).toEqual(NAME_ERROR)
    expect(pending(inputs('Budget', 'B2'), OPENED, named('Budget'))).toEqual(NAME_ERROR)
    expect(pending(inputs('Range1', 'B2'), AFTER_ADD, named('Range1'))).toEqual(NAME_ERROR)
  })
})
