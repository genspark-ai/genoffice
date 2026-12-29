import { mkdtemp, readdir, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { describe, expect, it } from 'vitest'
import { draftPathIn, fileNameOf, readRecovery, recoveryPathFor } from '../src/main/recovery'
import { encodeBoard, type Board, type Shape } from '../src/shared/board'
import { onePage } from './one-page'

const scratch = () => mkdtemp(join(tmpdir(), 'whiteboard-recovery-'))
const box: Shape = {
  id: 'a',
  type: 'rectangle',
  x: 0,
  y: 0,
  width: 100,
  height: 60,
  color: '#bfdbfe',
  text: '',
}
const edited = (board: Board): Board => onePage([box], board.title)

describe('whiteboard recovery copies', () => {
  it('keeps one copy per file path', () => {
    const one = recoveryPathFor('/data', '/docs/plan.board')
    expect(one).toBe(recoveryPathFor('/data', '/docs/plan.board'))
    expect(one).not.toBe(recoveryPathFor('/data', '/docs/other.board'))
    // the copy's own name is the one earlier versions wrote, so theirs are still found
    expect(basename(one)).toMatch(/^[0-9a-f]{16}\.whiteboard$/)
  })

  it('names a draft after the board and steps past a file already there', async () => {
    const dir = await scratch()
    const at = new Date(2026, 11, 12, 9, 5, 7)
    const first = draftPathIn(dir, fileNameOf('Road: map?', 'Untitled'), at)
    expect(basename(first)).toBe('Road_ map_-20261212-090507.board')
    await writeFile(first, '{}')
    expect(basename(draftPathIn(dir, 'Road_ map_', at))).toBe('Road_ map_-20261212-090507-2.board')
    expect(fileNameOf('  ', 'Untitled')).toBe('Untitled')
  })

  it('offers a copy that differs from the file, with the time it was written', async () => {
    const dir = await scratch()
    const copy = join(dir, 'copy.whiteboard')
    const saved = onePage([], 'Plan')
    await writeFile(copy, encodeBoard(edited(saved)))
    const found = await readRecovery(copy, saved)
    expect(found?.board.pages[0].shapes).toHaveLength(1)
    expect(found?.written).toBeGreaterThan(0)
    expect(await readdir(dir)).toEqual(['copy.whiteboard'])
  })

  it('removes a copy that says what the file says, or cannot be read', async () => {
    const dir = await scratch()
    const copy = join(dir, 'copy.whiteboard')
    const saved = onePage([], 'Plan')
    await writeFile(copy, encodeBoard(saved))
    expect(await readRecovery(copy, saved)).toBeUndefined()
    expect(await readdir(dir)).toEqual([])
    await writeFile(copy, '{"shapes": 3')
    expect(await readRecovery(copy, saved)).toBeUndefined()
    expect(await readdir(dir)).toEqual([])
    expect(await readRecovery(copy, saved)).toBeUndefined()
  })
})
