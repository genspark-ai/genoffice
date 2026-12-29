import { expect, it } from 'vitest'

import { createEditJournal, recordCfChange, recordDvChange } from '../src/renderer/edit-journal'
import { collectCfStates, collectDvStates } from '../src/renderer/univer-sync'

const runtimeOf = (worksheet: object): never =>
  ({ univerAPI: { getActiveWorkbook: () => ({ getSheetBySheetId: () => worksheet }) } }) as never

/// Inserting a row moves the end of C2:C1048576 off the sheet in Univer's model.
it('ends a dropdown for a whole column on the last row', () => {
  const ranges = [{ startRow: 1, endRow: 1_048_576, startColumn: 2, endColumn: 2 }]
  const worksheet = {
    getDataValidations: () => [{ rule: { type: 'list', formula1: 'Yes,No', ranges } }],
  }
  const editJournal = createEditJournal()
  recordDvChange(editJournal, 's1')
  const [sheet] = collectDvStates(runtimeOf(worksheet), { editJournal } as never)
  expect(sheet?.rules[0]?.ranges).toEqual([{ ...ranges[0], endRow: 1_048_575 }])
})

/// A range on the last row alone is moved off whole.
it('drops the ranges and rules that an insert pushed off the sheet', () => {
  const kept = { startRow: 1, endRow: 5, startColumn: 2, endColumn: 2 }
  const pushedOff = { startRow: 1_048_576, endRow: 1_048_576, startColumn: 0, endColumn: 3 }
  const worksheet = {
    getDataValidations: () => [
      { rule: { type: 'list', formula1: 'Yes,No', ranges: [kept, pushedOff] } },
      { rule: { type: 'list', formula1: 'Yes,No', ranges: [pushedOff] } },
    ],
    getConditionalFormattingRules: () => [
      { ranges: [pushedOff], rule: { type: 'highlightCell' } },
      { ranges: [pushedOff, kept], rule: { type: 'highlightCell' } },
    ],
  }
  const editJournal = createEditJournal()
  recordDvChange(editJournal, 's1')
  recordCfChange(editJournal, 's1')
  const state = { editJournal } as never
  expect(collectDvStates(runtimeOf(worksheet), state)[0]?.rules.map((rule) => rule.ranges)).toEqual(
    [[kept]],
  )
  expect(collectCfStates(runtimeOf(worksheet), state)[0]?.rules.map((rule) => rule.ranges)).toEqual(
    [[kept]],
  )
})
