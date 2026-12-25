import { describe, expect, it, vi } from 'vitest'
import type { OpenDocumentTab } from '../src/shared/tabs-api'
import { closeTools, type CloseHost } from '../src/main/voice/voice-close'

const tab = (id: string, title: string, active = false, dirty = false): OpenDocumentTab => ({
  id,
  kind: 'docs',
  title,
  filePath: `/files/${title}`,
  active,
  dirty,
})

const WAITS = { pollMs: 2, promptMs: 10, capMs: 40 }

/** a tab strip whose `prompting` tabs wait behind a save prompt until `answer` is called */
function strip(initial: OpenDocumentTab[], options: { seesDialogs?: boolean } = {}) {
  let tabs = [...initial]
  const prompts: Array<(close: boolean) => void> = []
  const prompting = new Set(initial.filter((entry) => entry.dirty).map((entry) => entry.id))
  let waiting = 0
  const released = vi.fn(() => void waiting--)
  const asking = vi.fn(() => (waiting++, released))
  const reopenClosed = vi.fn(() => true)
  const seesDialogs = options.seesDialogs ?? true
  const state = { front: 'main' as 'main' | 'window' }
  const host: CloseHost = {
    documents: async () => tabs,
    closeTab: async (id) => {
      if (prompting.has(id) && !(await new Promise<boolean>((resolve) => prompts.push(resolve))))
        return
      tabs = tabs.filter((entry) => entry.id !== id)
    },
    reopenClosed,
    front: async () => (seesDialogs && prompts.length ? 'dialog' : state.front),
    seesDialogs,
    asking,
    waiting: () => waiting > 0,
  }
  const [close, reopen] = closeTools(host, WAITS)
  return {
    close: close!,
    reopen: reopen!,
    asking,
    released,
    reopenClosed,
    prompting,
    state,
    answer: (closeIt: boolean) => prompts.shift()!(closeIt),
    titles: () => tabs.map((entry) => entry.title),
  }
}

const settle = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0))
const summary = (result: string): string => JSON.parse(result).summary

describe('voice close tools', () => {
  it('closes the tab in front when no title is given, and the command may end on it', async () => {
    const s = strip([tab('a', 'a.docx'), tab('b', 'b.pdf', true)])
    const result = await s.close.run({})
    expect(summary(result)).toBe('Closed "b.pdf".')
    expect(s.titles()).toEqual(['a.docx'])
    expect(s.close.mutates && !s.close.look).toBe(true)
    expect(s.close.news!(result)).toBe(false)
  })

  it('closes a document by title, whole or in part, and refuses a part that fits two', async () => {
    const s = strip([
      tab('a', 'Report 2026.docx'),
      tab('b', 'Report draft.docx'),
      tab('c', 'x.pdf'),
    ])
    await expect(s.close.run({ title: 'report' })).rejects.toThrow(/give one full title/)
    await s.close.run({ title: 'report draft' })
    await s.close.run({ title: 'X.PDF' })
    expect(s.titles()).toEqual(['Report 2026.docx'])
    await expect(s.close.run({ title: 'missing' })).rejects.toThrow(/no tab is called/)
  })

  it('closes the others or all of them', async () => {
    const s = strip([tab('a', 'a'), tab('b', 'b', true), tab('c', 'c')])
    expect(summary(await s.close.run({ which: 'others' }))).toBe('Closed "a", "c".')
    expect(s.titles()).toEqual(['b'])
    await expect(s.close.run({ which: 'others' })).rejects.toThrow(/no other document/)
    await s.close.run({ which: 'all' })
    expect(s.titles()).toEqual([])
    await expect(s.close.run({})).rejects.toThrow(/home page stays open/)
  })

  it('stops at the first save prompt and leaves it, and every later one, to the user', async () => {
    const s = strip([
      tab('a', 'a', false, true),
      tab('b', 'b', true, true),
      tab('c', 'c'),
      tab('d', 'd'),
    ])
    const result = await s.close.run({ which: 'all' })
    // the sentence written before the call would say they were all closed
    expect(s.close.news!(result)).toBe(true)
    expect(summary(result)).toMatch(/^Closed "c", "d"\. "a" is not closed yet: it has unsaved/)
    expect(summary(result)).toMatch(/Still open and not tried: "b"\.$/)
    expect(s.asking).toHaveBeenCalledTimes(1)
    expect(s.released).not.toHaveBeenCalled()
    s.answer(true)
    await settle()
    // answering the first prompt does not go on to raise the next one
    expect(s.titles()).toEqual(['b'])
    expect(s.released).toHaveBeenCalledTimes(1)
  })

  it('closes nothing while a dialog is open, so one prompt never ends the wait of another', async () => {
    const s = strip([tab('a', 'a', false, true), tab('b', 'b', true, true)])
    await s.close.run({ title: 'a' })
    await expect(s.close.run({ title: 'b' })).rejects.toThrow(/dialog of GenOffice is open/)
    await expect(s.close.run({ title: 'a' })).rejects.toThrow(/dialog of GenOffice is open/)
    expect(s.asking).toHaveBeenCalledTimes(1)
    expect(s.released).not.toHaveBeenCalled()
  })

  it('takes unsaved changes for a prompt where a dialog cannot be seen', async () => {
    const s = strip([tab('b', 'b', true, true)], { seesDialogs: false })
    expect(summary(await s.close.run({}))).toMatch(/"b" is not closed yet: it has unsaved/)
    expect(s.asking).toHaveBeenCalledTimes(1)
  })

  it('closes nothing behind a prompt it cannot see, and does not call that prompt cancelled', async () => {
    const s = strip([tab('a', 'a'), tab('b', 'b', true, true)], { seesDialogs: false })
    await s.close.run({})
    await expect(s.close.run({ title: 'a' })).rejects.toThrow(/asked to close earlier/)
    await expect(s.close.run({})).rejects.toThrow(/asked to close earlier/)
    expect(s.titles()).toEqual(['a', 'b'])
    s.answer(false)
    await settle()
    await s.close.run({ title: 'a' })
    expect(s.titles()).toEqual(['b'])
  })

  it('does not call a slow close a save prompt, and still keeps the dialog from being pressed', async () => {
    const s = strip([tab('b', 'b', true)], { seesDialogs: false })
    s.prompting.add('b')
    const result = await s.close.run({})
    expect(summary(result)).toMatch(/"b" is not closed yet: GenOffice is still closing it/)
    expect(summary(result)).not.toMatch(/unsaved/)
    expect(s.asking).toHaveBeenCalledTimes(1)
  })

  it('fails when the prompt was cancelled before the tool returned', async () => {
    const s = strip([tab('b', 'b', true, true)], { seesDialogs: false })
    const closing = s.close.run({})
    await settle()
    s.answer(false)
    await expect(closing).rejects.toThrow(/"b" stayed open/)
    expect(s.asking).not.toHaveBeenCalled()
  })

  it('does not take the tab behind another window of GenOffice for the one in front', async () => {
    const s = strip([tab('a', 'a', true)])
    s.state.front = 'window'
    await expect(s.close.run({})).rejects.toThrow(/closing a window is left to the user/)
    expect(s.titles()).toEqual(['a'])
    await s.close.run({ title: 'a' })
    expect(s.titles()).toEqual([])
  })

  it('opens the document closed last again, or says there is none', async () => {
    const s = strip([])
    expect(summary(await s.reopen.run({}))).toMatch(/again/)
    s.reopenClosed.mockReturnValueOnce(false)
    await expect(s.reopen.run({})).rejects.toThrow(/no closed document/)
  })
})
