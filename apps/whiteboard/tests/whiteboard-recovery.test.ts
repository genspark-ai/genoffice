import { existsSync } from 'node:fs'
import {
  mkdir,
  mkdtemp,
  readFile,
  readdir,
  realpath,
  rename,
  rm,
  symlink,
  writeFile,
} from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { beforeAll, beforeEach, describe, expect, it, vi } from 'vitest'
import { WHITEBOARD_CHANNELS as ipc, type Snapshot } from '../src/shared/api'
import { recoveryPathFor } from '../src/main/recovery'
import { encodeBoard, type Board } from '../src/shared/board'
import { onePage } from './one-page'

const electron = vi.hoisted(() => {
  type Listener = (...args: unknown[]) => unknown
  const handlers = new Map<string, Listener>()
  let nextId = 1
  class WebContentsView {
    webContents = (() => {
      const listeners = new Map<string, Listener[]>()
      const add = (name: string, listener: Listener) =>
        listeners.set(name, [...(listeners.get(name) ?? []), listener])
      const wc = {
        id: nextId++,
        mainFrame: {},
        gone: false,
        on: add,
        once: add,
        send: () => {},
        isDestroyed: () => wc.gone,
        setWindowOpenHandler: () => {},
        loadURL: async () => {},
        emit(name: string) {
          for (const listener of listeners.get(name) ?? []) listener()
        },
        destroy() {
          wc.gone = true
          wc.emit('destroyed')
        },
      }
      return wc
    })()
  }
  const answers: (number | Promise<number>)[] = []
  const asked: { detail?: string }[] = []
  return {
    handlers,
    answers,
    asked,
    module: {
      app: {
        // versionCommit stores the git history under userData; the recovery
        // tests never inspect it — a scratch folder keeps the store out of
        // the board folder the tests list
        getPath: () => join(tmpdir(), 'genoffice-whiteboard-versions'),
      },
      WebContentsView,
      BrowserWindow: {
        getFocusedWindow: () => null,
        getAllWindows: () => [],
        fromWebContents: () => null,
      },
      dialog: {
        showMessageBox: async (options: { detail?: string }) => {
          asked.push(options)
          return { response: (await answers.shift()) ?? 1 }
        },
      },
      ipcMain: {
        handle: (name: string, listener: Listener) => handlers.set(name, listener),
        on: (name: string, listener: Listener) => handlers.set(name, listener),
      },
    },
  }
})
vi.mock('electron', () => electron.module)
vi.mock('@genoffice/electron-utils', async () => {
  const { atomicWriteFile } = await import('@genoffice/electron-utils/atomic-write')
  return {
    atomicWriteFile,
    recoveryCopyDiskNewer: (copy: number, original: number) => original >= copy,
    rendererUrl: () => 'app://whiteboard/',
  }
})

import {
  backUpWhiteboards,
  configureWhiteboard,
  createWhiteboardView,
  discardWhiteboardRecovery,
  registerWhiteboardIpc,
  requestWhiteboardClose,
  saveWhiteboardTo,
  whiteboardFileRenamed,
  whiteboardIsDirty,
} from '../src/main/whiteboard-main'

type Contents = InstanceType<typeof electron.module.WebContentsView>['webContents']
let docs: string
let copies: string

const edited = (board: Board, count = 1): Board => ({
  ...board,
  pages: [
    {
      ...board.pages[0],
      shapes: Array.from({ length: count }, (_, index) => ({
        id: `s${index}`,
        type: 'rectangle' as const,
        x: index * 200,
        y: 0,
        width: 100,
        height: 60,
        color: '#bfdbfe',
        text: '',
      })),
    },
  ],
})
const open = (path?: string) => createWhiteboardView(path).webContents as unknown as Contents
const event = (wc: Contents) => ({ sender: wc, senderFrame: wc.mainFrame })
const load = (wc: Contents) => electron.handlers.get(ipc.load)!(event(wc)) as Promise<Snapshot>
const update = (wc: Contents, board: Board, revision: number) =>
  electron.handlers.get(ipc.update)!(event(wc), board, revision)
const autoSave = (wc: Contents) =>
  electron.handlers.get(ipc.autoSave)!(event(wc)) as Promise<boolean>
const save = (wc: Contents, path: string) => saveWhiteboardTo(wc as never, path)
async function savedFile(name: string): Promise<string> {
  const path = join(docs, name)
  await writeFile(path, encodeBoard(onePage([], 'Plan')))
  return path
}

beforeAll(() => registerWhiteboardIpc())
beforeEach(async () => {
  docs = await mkdtemp(join(tmpdir(), 'whiteboard-docs-'))
  copies = join(await mkdtemp(join(tmpdir(), 'whiteboard-copies-')), 'whiteboard-autosave')
  electron.answers.length = 0
  electron.asked.length = 0
  configureWhiteboard({
    preloadPath: '',
    language: () => 'en',
    theme: () => 'system',
    defaultDir: () => docs,
    recoveryDir: () => copies,
  })
})

describe('whiteboard crash recovery', () => {
  it('keeps the unsaved state of a file and offers it the next time the file opens', async () => {
    const path = await savedFile('plan.whiteboard')
    const first = open(path)
    const { board } = await load(first)
    await backUpWhiteboards()
    expect(existsSync(copies)).toBe(false)
    update(first, edited(board), 1)
    await backUpWhiteboards()
    expect(await readdir(copies)).toHaveLength(1)
    // the session ends without a word
    first.destroy()
    expect(await readdir(copies)).toHaveLength(1)

    electron.answers.push(0)
    const second = open(path)
    const restored = await load(second)
    expect(restored.dirty).toBe(true)
    expect(restored.board.pages[0].shapes).toHaveLength(1)
    expect(electron.asked).toHaveLength(1)
    // the file itself is as it was until the board is saved
    expect(JSON.parse(await readFile(path, 'utf8')).pages[0].shapes).toHaveLength(0)
    expect(await readdir(copies)).toHaveLength(1)
    await save(second, path)
    expect(JSON.parse(await readFile(path, 'utf8')).pages[0].shapes).toHaveLength(1)
    await vi.waitFor(async () => expect(await readdir(copies)).toHaveLength(0))
  })

  it('drops the copy when it is turned down', async () => {
    const path = await savedFile('plan.whiteboard')
    const first = open(path)
    update(first, edited((await load(first)).board), 1)
    await backUpWhiteboards()
    first.destroy()
    electron.answers.push(1)
    const second = open(path)
    const snapshot = await load(second)
    expect(snapshot.dirty).toBe(false)
    expect(snapshot.board.pages[0].shapes).toHaveLength(0)
    expect(await readdir(copies)).toHaveLength(0)
    open(path)
    expect(electron.asked).toHaveLength(1)
  })

  it('says so when the file was written after the copy', async () => {
    const path = await savedFile('plan.whiteboard')
    const first = open(path)
    update(first, edited((await load(first)).board), 1)
    await backUpWhiteboards()
    first.destroy()
    await new Promise((resolve) => setTimeout(resolve, 20))
    await writeFile(path, encodeBoard(edited(onePage([], 'Plan'), 3)))
    await load(open(path))
    expect(electron.asked[0]?.detail).toContain('modified after')
  })

  it('clears the copy on a save, on undoing back to the file, and on a discard', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    const { board } = await load(wc)
    const gone = () => vi.waitFor(async () => expect(await readdir(copies)).toHaveLength(0))
    update(wc, edited(board), 1)
    await backUpWhiteboards()
    await save(wc, path)
    await gone()

    update(wc, edited(board, 2), 2)
    await backUpWhiteboards()
    expect(await readdir(copies)).toHaveLength(1)
    update(wc, edited(board), 1)
    expect(whiteboardIsDirty(wc.id)).toBe(false)
    await backUpWhiteboards()
    await gone()

    update(wc, edited(board, 2), 2)
    await backUpWhiteboards()
    await discardWhiteboardRecovery(wc as never)
    await gone()
    // the edits that were given up are not copied again before the tab is gone
    await backUpWhiteboards()
    expect(await readdir(copies)).toHaveLength(0)
  })

  it('has the copy gone by the time a save or a discard is over', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    const { board } = await load(wc)
    update(wc, edited(board), 1)
    await backUpWhiteboards()
    await save(wc, path)
    expect(await readdir(copies)).toHaveLength(0)
    update(wc, edited(board, 2), 2)
    await backUpWhiteboards()
    await discardWhiteboardRecovery(wc as never)
    expect(await readdir(copies)).toHaveLength(0)
  })

  it('does not leave the copy of a board that was saved over for the one saved there', async () => {
    const path = await savedFile('plan.whiteboard')
    const old = open(path)
    update(old, edited((await load(old)).board, 3), 1)
    await backUpWhiteboards()
    old.destroy()
    expect(await readdir(copies)).toHaveLength(1)

    const other = open(await savedFile('other.whiteboard'))
    update(other, edited((await load(other)).board), 1)
    await save(other, path)
    expect(await readdir(copies)).toHaveLength(0)
    other.destroy()
    const again = await load(open(path))
    expect(electron.asked).toHaveLength(0)
    expect(again.board.pages[0].shapes).toHaveLength(1)
  })

  it('moves the copy with a renamed file, and writes it afresh when it cannot', async () => {
    const path = await savedFile('plan.whiteboard')
    const moved = join(docs, 'moved.whiteboard')
    const wc = open(path)
    const { board } = await load(wc)
    update(wc, edited(board), 1)
    await backUpWhiteboards()
    const [before] = await readdir(copies)
    whiteboardFileRenamed(wc as never, moved)
    await backUpWhiteboards()
    const [after] = await readdir(copies)
    expect(await readdir(copies)).toHaveLength(1)
    expect(after).not.toBe(before)

    // the copy is lost from under it: the rename has nothing to move
    await rm(join(copies, after!))
    whiteboardFileRenamed(wc as never, path)
    await backUpWhiteboards()
    expect(await readdir(copies)).toEqual([before])
  })

  it('drops the copy of a file that was renamed just before its changes were given up', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    update(wc, edited((await load(wc)).board), 1)
    await backUpWhiteboards()
    whiteboardFileRenamed(wc as never, join(docs, 'moved.whiteboard'))
    await discardWhiteboardRecovery(wc as never)
    expect(await readdir(copies)).toHaveLength(0)
  })

  it('keeps hold of the copy of a file renamed while it is still opening', async () => {
    const path = await savedFile('plan.whiteboard')
    const moved = join(docs, 'moved.whiteboard')
    const first = open(path)
    update(first, edited((await load(first)).board), 1)
    await backUpWhiteboards()
    first.destroy()

    electron.answers.push(0)
    const wc = open(path)
    whiteboardFileRenamed(wc as never, moved)
    const snapshot = await load(wc)
    expect(snapshot.board.pages[0].shapes).toHaveLength(1)
    await rename(path, moved)
    await save(wc, moved)
    expect(await readdir(copies)).toHaveLength(0)
  })

  it('keeps a copy that was never offered: the open failed, or the tab went first', async () => {
    const path = await savedFile('plan.whiteboard')
    const first = open(path)
    update(first, edited((await load(first)).board), 1)
    await backUpWhiteboards()
    first.destroy()

    const early = open(path)
    early.destroy()
    await backUpWhiteboards()
    expect(await readdir(copies)).toHaveLength(1)

    const good = await readFile(path, 'utf8')
    await writeFile(path, '{"shapes": 3')
    const broken = open(path)
    await expect(load(broken)).rejects.toThrow()
    // renamed before it is closed: the copy goes along
    const moved = join(docs, 'moved.whiteboard')
    const [before] = await readdir(copies)
    await rename(path, moved)
    whiteboardFileRenamed(broken as never, moved)
    broken.destroy()
    await vi.waitFor(async () => expect(await readdir(copies)).not.toEqual([before]))
    expect(await readdir(copies)).toHaveLength(1)

    await writeFile(moved, good)
    electron.answers.push(0)
    expect((await load(open(moved))).board.pages[0].shapes).toHaveLength(1)
    expect(electron.asked).toHaveLength(1)
  })

  it('keeps the copy when the tab goes while its prompt is up', async () => {
    const path = await savedFile('plan.whiteboard')
    const first = open(path)
    update(first, edited((await load(first)).board), 1)
    await backUpWhiteboards()
    first.destroy()

    let answer!: (value: number) => void
    electron.answers.push(new Promise<number>((resolve) => (answer = resolve)))
    const wc = open(path)
    const loading = load(wc)
    await vi.waitFor(() => expect(electron.asked).toHaveLength(1))
    wc.destroy()
    // the prompt goes down with the window, which reads as its cancel button
    answer(1)
    await loading.catch(() => {})
    await backUpWhiteboards()
    expect(await readdir(copies)).toHaveLength(1)
  })

  it('leaves a copy that was never offered where it is when it cannot be moved', async () => {
    const path = await savedFile('plan.whiteboard')
    const first = open(path)
    update(first, edited((await load(first)).board), 1)
    await backUpWhiteboards()
    first.destroy()
    const [before] = await readdir(copies)
    const keyOf = async (name: string) => recoveryPathFor(copies, join(await realpath(docs), name))
    // something in the way under the name the copy would move to
    const blocked = await keyOf('moved.whiteboard')
    await mkdir(blocked)
    await writeFile(join(blocked, 'in-the-way'), '')

    // the tab goes before its file has opened
    const early = open(path)
    whiteboardFileRenamed(early as never, join(docs, 'moved.whiteboard'))
    early.destroy()
    await load(early).catch(() => {})
    // nothing to wait on: the move that must not happen comes after the open is over
    await new Promise((resolve) => setTimeout(resolve, 100))
    await backUpWhiteboards()
    expect(await readdir(copies)).toContain(before)

    // the file cannot be read: a later rename still finds the copy under the old name
    await writeFile(path, '{"shapes": 3')
    const broken = open(path)
    await expect(load(broken)).rejects.toThrow()
    whiteboardFileRenamed(broken as never, join(docs, 'moved.whiteboard'))
    whiteboardFileRenamed(broken as never, join(docs, 'again.whiteboard'))
    const again = await keyOf('again.whiteboard')
    await vi.waitFor(() => expect(existsSync(again)).toBe(true))
    expect(await readdir(copies)).not.toContain(before)
  })

  it('copies a board whose editor has gone though a round is under way', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    const { board } = await load(wc)
    const round = backUpWhiteboards()
    update(wc, edited(board), 1)
    wc.emit('render-process-gone')
    await round
    await vi.waitFor(async () => expect(await readdir(copies)).toHaveLength(1))
  })

  it('finds the copy of a file whichever way its path is spelled', async () => {
    const path = await savedFile('plan.whiteboard')
    const alias = join(await mkdtemp(join(tmpdir(), 'whiteboard-alias-')), 'docs')
    await symlink(docs, alias)
    const other = join(alias, 'plan.whiteboard')
    const first = open(other)
    update(first, edited((await load(first)).board, 3), 1)
    await backUpWhiteboards()
    first.destroy()
    expect(await readdir(copies)).toHaveLength(1)
    // a save to the file under its other name leaves nothing to offer under this one
    const second = open(await savedFile('second.whiteboard'))
    update(second, edited((await load(second)).board), 1)
    await save(second, path)
    expect(await readdir(copies)).toHaveLength(0)
  })

  it('keeps the file when a draft is saved onto itself under another spelling', async () => {
    const wc = open()
    update(wc, edited((await load(wc)).board), 1)
    await backUpWhiteboards()
    const [draft] = await readdir(docs)
    const alias = join(await mkdtemp(join(tmpdir(), 'whiteboard-alias-')), 'docs')
    await symlink(docs, alias)
    await save(wc, join(alias, draft!))
    expect(await readdir(docs)).toEqual([draft])
    expect(await realpath(join(alias, draft!))).toBe(await realpath(join(docs, draft!)))
  })

  it('removes the draft of an untitled board that is undone back to nothing', async () => {
    const wc = open()
    const { board } = await load(wc)
    update(wc, edited(board), 1)
    await backUpWhiteboards()
    expect(await readdir(docs)).toHaveLength(1)
    update(wc, board, 0)
    await backUpWhiteboards()
    expect(await readdir(docs)).toHaveLength(0)
  })

  it('goes on copying other boards while one waits on its recovery prompt', async () => {
    const path = await savedFile('plan.whiteboard')
    const first = open(path)
    update(first, edited((await load(first)).board), 1)
    await backUpWhiteboards()
    first.destroy()

    let answer!: (value: number) => void
    electron.answers.push(new Promise<number>((resolve) => (answer = resolve)))
    const waiting = open(path)
    const loading = load(waiting)
    await vi.waitFor(() => expect(electron.asked).toHaveLength(1))
    const other = open()
    update(other, edited((await load(other)).board), 1)
    await backUpWhiteboards()
    expect(await readdir(docs)).toHaveLength(2)
    answer(1)
    await loading
  })

  it('copies a board again after its editor reloads and numbers it afresh', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    const { board } = await load(wc)
    update(wc, edited(board), 1)
    await backUpWhiteboards()
    await load(wc)
    update(wc, edited(board, 4), 1)
    await backUpWhiteboards()
    const [copy] = await readdir(copies)
    expect(JSON.parse(await readFile(join(copies, copy!), 'utf8')).pages[0].shapes).toHaveLength(4)
  })

  it('keeps a board that was never saved as a draft in the default folder', async () => {
    const wc = open()
    const { board } = await load(wc)
    update(wc, edited({ ...board, title: 'Ideas' }), 1)
    await backUpWhiteboards()
    const [draft] = await readdir(docs)
    expect(draft).toMatch(/^Ideas-\d{8}-\d{6}\.board$/)
    // later copies go to the same draft
    update(wc, edited({ ...board, title: 'Ideas' }, 2), 2)
    await backUpWhiteboards()
    expect(await readdir(docs)).toEqual([draft])
    expect(JSON.parse(await readFile(join(docs, draft!), 'utf8')).pages[0].shapes).toHaveLength(2)

    await save(wc, join(docs, 'ideas.whiteboard'))
    await vi.waitFor(async () => expect(await readdir(docs)).toEqual(['ideas.whiteboard']))
  })

  it('leaves the draft of a board that dies unsaved, and removes one that is given up', async () => {
    const lost = open()
    update(lost, edited((await load(lost)).board), 1)
    await backUpWhiteboards()
    lost.destroy()
    expect(await readdir(docs)).toHaveLength(1)

    const dropped = open()
    update(dropped, edited((await load(dropped)).board, 2), 1)
    await backUpWhiteboards()
    expect(await readdir(docs)).toHaveLength(2)
    await discardWhiteboardRecovery(dropped as never)
    dropped.destroy()
    await vi.waitFor(async () => expect(await readdir(docs)).toHaveLength(1))
  })
})

describe('whiteboard auto save', () => {
  const shapesIn = async (path: string) =>
    JSON.parse(await readFile(path, 'utf8')).pages[0].shapes.length

  it('writes a changed board to its own file and drops the recovery copy', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    const { board } = await load(wc)
    expect(await autoSave(wc)).toBe(true)
    update(wc, edited(board, 2), 1)
    await backUpWhiteboards()
    expect(await readdir(copies)).toHaveLength(1)
    expect(await autoSave(wc)).toBe(true)
    expect(await shapesIn(path)).toBe(2)
    expect(whiteboardIsDirty(wc.id)).toBe(false)
    expect(await readdir(copies)).toHaveLength(0)
    expect(electron.asked).toHaveLength(0)
  })

  it('leaves a board that has no file yet alone', async () => {
    const wc = open()
    update(wc, edited((await load(wc)).board), 1)
    expect(await autoSave(wc)).toBe(true)
    expect(whiteboardIsDirty(wc.id)).toBe(true)
    expect(await readdir(docs)).toHaveLength(0)
  })

  it('reports a save that could not be written without a dialog', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    update(wc, edited((await load(wc)).board), 1)
    // changed by something else since it was opened
    await new Promise((resolve) => setTimeout(resolve, 20))
    await writeFile(path, encodeBoard(edited(onePage([], 'Other'), 3)))
    expect(await autoSave(wc)).toBe(false)
    expect(await shapesIn(path)).toBe(3)
    expect(whiteboardIsDirty(wc.id)).toBe(true)
    expect(electron.asked).toHaveLength(0)
  })

  it('writes nothing while the board is asking what to do with its changes', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    update(wc, edited((await load(wc)).board), 1)
    let answer!: (value: number) => void
    electron.answers.push(new Promise<number>((resolve) => (answer = resolve)))
    const closing = requestWhiteboardClose(wc as never, {} as never)
    await vi.waitFor(() => expect(electron.asked).toHaveLength(1))
    expect(await autoSave(wc)).toBe(true)
    expect(await shapesIn(path)).toBe(0)
    // not saved: the file stays as it was, whatever is tried before the tab is gone
    answer(1)
    expect(await closing).toBe(true)
    expect(await autoSave(wc)).toBe(true)
    expect(await shapesIn(path)).toBe(0)
    // nor when the editor sends the same board once more
    update(wc, edited(onePage([], 'Plan')), 1)
    expect(await autoSave(wc)).toBe(true)
    expect(await shapesIn(path)).toBe(0)
    await backUpWhiteboards()
    expect(existsSync(copies) ? await readdir(copies) : []).toHaveLength(0)
    // nor after its editor loads again and numbers it afresh
    await load(wc)
    expect(await autoSave(wc)).toBe(true)
    expect(await shapesIn(path)).toBe(0)
    // edited again after all, the board is saved as before
    update(wc, edited(onePage([], 'Plan'), 3), 1)
    expect(await autoSave(wc)).toBe(true)
    expect(await shapesIn(path)).toBe(3)
  })

  it('lets a save already under way finish before a closing board asks anything', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    update(wc, edited((await load(wc)).board, 2), 1)
    const saving = autoSave(wc)
    expect(await requestWhiteboardClose(wc as never, {} as never)).toBe(true)
    expect(electron.asked).toHaveLength(0)
    expect(await saving).toBe(true)
    expect(await shapesIn(path)).toBe(2)
  })

  it('gives a save the user asks for its own turn, with its own error', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    update(wc, edited((await load(wc)).board), 1)
    await new Promise((resolve) => setTimeout(resolve, 20))
    await writeFile(path, encodeBoard(edited(onePage([], 'Other'), 3)))
    const windows = electron.module.BrowserWindow as { getFocusedWindow: () => unknown }
    windows.getFocusedWindow = () => ({ isDestroyed: () => false })
    try {
      const silent = autoSave(wc)
      const asked = electron.handlers.get(ipc.save)!(event(wc), false) as Promise<boolean>
      expect(await silent).toBe(false)
      expect(await asked).toBe(false)
      expect(electron.asked).toHaveLength(1)
    } finally {
      windows.getFocusedWindow = () => null
    }
  })
})

describe('whiteboard auto save after a close that drops the changes unasked', () => {
  it('drops a save that was on its way, even of a board edited since', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    const { board } = await load(wc)
    update(wc, edited(board), 1)
    const saving = electron.handlers.get(ipc.autoSave)!(event(wc)) as Promise<boolean>
    // far enough to have taken the board it means to write
    for (let turn = 0; turn < 20; turn++) await Promise.resolve()
    update(wc, edited(board, 2), 2)
    const dropping = discardWhiteboardRecovery(wc as never)
    expect(await saving).toBe(true)
    await dropping
    expect(JSON.parse(await readFile(path, 'utf8')).pages[0].shapes).toHaveLength(0)
  })

  it('drops a save that was waiting its turn', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    update(wc, edited((await load(wc)).board), 1)
    const saving = electron.handlers.get(ipc.autoSave)!(event(wc)) as Promise<boolean>
    await Promise.resolve()
    const dropping = discardWhiteboardRecovery(wc as never)
    expect(await saving).toBe(true)
    await dropping
    expect(JSON.parse(await readFile(path, 'utf8')).pages[0].shapes).toHaveLength(0)
    expect(whiteboardIsDirty(wc.id)).toBe(true)
  })

  it('writes nothing to the file', async () => {
    const path = await savedFile('plan.whiteboard')
    const wc = open(path)
    update(wc, edited((await load(wc)).board), 1)
    await discardWhiteboardRecovery(wc as never)
    expect(await (electron.handlers.get(ipc.autoSave)!(event(wc)) as Promise<boolean>)).toBe(true)
    expect(JSON.parse(await readFile(path, 'utf8')).pages[0].shapes).toHaveLength(0)
  })
})
