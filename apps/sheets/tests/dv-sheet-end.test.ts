import { expect, it } from 'vitest'

import { createEditJournal, recordDvChange } from '../src/renderer/edit-journal'
import { collectDvStates } from '../src/renderer/univer-sync'

/// Inserting a row moves the end of C2:C1048576 off the sheet in Univer's model.
it('ends a dropdown for a whole column on the last row', () => {
  const ranges = [{ startRow: 1, endRow: 1_048_576, startColumn: 2, endColumn: 2 }]
  const worksheet = {
    getDataValidations: () => [{ rule: { type: 'list', formula1: 'Yes,No', ranges } }],
  }
  const runtime = {
    univerAPI: { getActiveWorkbook: () => ({ getSheetBySheetId: () => worksheet }) },
  }
  const editJournal = createEditJournal()
  recordDvChange(editJournal, 's1')
  const [sheet] = collectDvStates(runtime as never, { editJournal } as never)
  expect(sheet?.rules[0]?.ranges).toEqual([{ ...ranges[0], endRow: 1_048_575 }])
})
