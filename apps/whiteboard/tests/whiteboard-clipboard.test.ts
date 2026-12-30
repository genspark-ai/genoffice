import { mkdtemp } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { beforeAll, describe, expect, it, vi } from 'vitest'
import { readVsdx } from '@genoffice/vsdx-reader'
import { WHITEBOARD_CHANNELS as ipc, type CopiedObjects, type Snapshot } from '../src/shared/api'

const electron = vi.hoisted(() => {
  type Listener = (...args: unknown[]) => unknown
  const handlers = new Map<string, Listener>()
  let nextId = 1
  class WebContentsView {
    webContents = (() => {
      const wc = {
        id: nextId++,
        mainFrame: {},
        gone: false,
        sent: [] as string[],
        closed: () => {},
        on: () => {},
        once: (name: string, listener: () => void) => {
          if (name === 'destroyed') wc.closed = listener
        },
        send: (channel: string) => wc.sent.push(channel),
        isDestroyed: () => wc.gone,
        setWindowOpenHandler: () => {},
        loadURL: async () => {},
        destroy() {
          wc.gone = true
          wc.closed()
        },
      }
      return wc
    })()
  }
  const pictures: string[] = []
  const opened: string[] = []
  return {
    handlers,
    pictures,
    opened,
    module: {
      shell: {
        openExternal: async (url: string) => {
          opened.push(url)
        },
      },
      clipboard: { writeImage: (image: string) => pictures.push(image) },
      nativeImage: { createFromDataURL: (url: string) => url },
      WebContentsView,
      BrowserWindow: {},
      dialog: {},
      ipcMain: {
        handle: (name: string, listener: Listener) => handlers.set(name, listener),
        on: (name: string, listener: Listener) => handlers.set(name, listener),
      },
    },
  }
})
vi.mock('electron', () => electron.module)
vi.mock('@genoffice/electron-utils', async () => ({
  ...(await import('../../../packages/electron-utils/src/safe-external-url')),
  atomicWriteFile: async () => {},
  recoveryCopyDiskNewer: () => false,
  rendererUrl: () => 'app://whiteboard/',
  paintThemeSurfaceWhileLoading: () => {},
}))

import {
  configureWhiteboard,
  createWhiteboardView,
  registerWhiteboardIpc,
  whiteboardPage,
} from '../src/main/whiteboard-main'
import type { Board } from '../src/shared/board'
import { pageWith } from './one-page'

type Contents = InstanceType<typeof electron.module.WebContentsView>['webContents']
const open = () => createWhiteboardView().webContents as unknown as Contents
const event = (wc: Contents, frame: object = wc.mainFrame) => ({ sender: wc, senderFrame: frame })
const load = (wc: Contents) => electron.handlers.get(ipc.load)!(event(wc)) as Promise<Snapshot>
const copy = (wc: Contents, shapes: unknown, picked: unknown, frame?: object) =>
  electron.handlers.get(ipc.copyObjects)!(event(wc, frame), shapes, picked)
const held = (wc: Contents) =>
  electron.handlers.get(ipc.copiedObjects)!(event(wc)) as CopiedObjects | undefined
const withShapes = (board: Board, shapes: unknown[]) => ({
  ...board,
  pages: [{ ...board.pages[0], shapes }],
})
const box = (id: string) => ({
  id,
  type: 'rectangle' as const,
  x: 0,
  y: 0,
  width: 100,
  height: 60,
  color: '#bfdbfe',
  text: id,
})

beforeAll(async () => {
  const dir = await mkdtemp(join(tmpdir(), 'whiteboard-clipboard-'))
  configureWhiteboard({
    preloadPath: '',
    language: () => 'en',
    theme: () => 'system',
    defaultDir: () => dir,
    recoveryDir: () => join(dir, 'copies'),
  })
  registerWhiteboardIpc()
})

describe('objects copied on one board', () => {
  it('reach every other board, which is told they are waiting', async () => {
    const first = open()
    const second = open()
    expect((await load(first)).copied).toBe(false)
    expect(held(second)).toBeUndefined()

    copy(first, [box('a'), box('b')], ['a'])
    expect(first.sent).toEqual([])
    expect(second.sent).toEqual([ipc.copied])
    expect(held(second)).toEqual({ shapes: [box('a'), box('b')], picked: ['a'], own: false })
    expect(held(first)?.own).toBe(true)

    // a board opened later, and after the one they came from has closed
    first.destroy()
    const third = open()
    expect((await load(third)).copied).toBe(true)
    expect(held(third)?.shapes).toHaveLength(2)
  })

  it('are replaced by the next copy, on whichever board', () => {
    const first = open()
    const second = open()
    copy(first, [box('a')], ['a'])
    copy(second, [box('z')], ['z'])
    expect(first.sent).toEqual([ipc.copied])
    expect(held(first)).toEqual({ shapes: [box('z')], picked: ['z'], own: false })
  })

  it('are kept only when they are board objects, sent by a board', () => {
    const first = open()
    const second = open()
    copy(first, [box('kept')], ['kept'])
    copy(second, [{ ...box('bad'), color: 'red' }], ['bad'])
    copy(second, [], [])
    copy(second, [box('ok')], 'ok')
    copy(second, [box('framed')], ['framed'], {})
    second.destroy()
    copy(second, [box('late')], ['late'])
    expect(held(first)?.shapes).toEqual([box('kept')])
    expect(first.sent).toEqual([])
    expect(() => held(second)).toThrow()
  })
})

describe('an address an object opens', () => {
  it('goes to the system only when the board carries it, and is a web or mail address', async () => {
    const wc = open()
    const { board } = await load(wc)
    const linked = (link: string) => ({ ...box('a'), link })
    const update = (shapes: unknown[]) =>
      electron.handlers.get(ipc.update)!(event(wc), withShapes(board, shapes), 1)
    const follow = (link: unknown, frame?: object) =>
      electron.handlers.get(ipc.openLink)!(event(wc, frame), link)
    update([linked('https://example.com/a'), { ...box('b'), link: 'mailto:team@example.com' }])
    follow('https://example.com/other')
    follow('https://example.com/a', {})
    follow(undefined)
    expect(electron.opened).toEqual([])
    follow('https://example.com/a')
    follow('mailto:team@example.com')
    expect(electron.opened).toEqual(['https://example.com/a', 'mailto:team@example.com'])
    // a board with an address of another kind is not taken at all
    update([linked('file:///etc/passwd')])
    follow('file:///etc/passwd')
    update([linked('javascript:alert(1)')])
    follow('javascript:alert(1)')
    expect(electron.opened).toHaveLength(2)
  })
})

function pngUrl(width: number, height: number): string {
  const bytes = Buffer.alloc(40)
  Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]).copy(bytes)
  bytes.writeUInt32BE(13, 8)
  bytes.write('IHDR', 12, 'latin1')
  bytes.writeUInt32BE(width, 16)
  bytes.writeUInt32BE(height, 20)
  return `data:image/png;base64,${bytes.toString('base64')}`
}

describe('a picture of the selection', () => {
  const copyPicture = (
    wc: Contents,
    url: unknown,
    width: unknown,
    height: unknown,
    frame?: object,
  ) => electron.handlers.get(ipc.copyPicture)!(event(wc, frame), url, width, height)

  it('goes to the system clipboard as the PNG it was sent as', async () => {
    const wc = open()
    await load(wc)
    const url = pngUrl(320, 200)
    copyPicture(wc, url, 320, 200)
    expect(electron.pictures).toEqual([url])
  })

  it('is refused when it is not a PNG of the stated size, or not from the board itself', async () => {
    const wc = open()
    await load(wc)
    electron.pictures.length = 0
    expect(() => copyPicture(wc, pngUrl(320, 200), 321, 200)).toThrow()
    expect(() => copyPicture(wc, 'data:image/svg+xml;base64,AAAA', 1, 1)).toThrow()
    expect(() => copyPicture(wc, pngUrl(320, 200), 320, 200, {})).toThrow()
    expect(electron.pictures).toEqual([])
  })
})

describe('a Visio drawing of the selection', () => {
  const visio = async (wc: Contents, only?: unknown) => {
    const bytes = (await electron.handlers.get(ipc.exportVisio)!(event(wc), only)) as Uint8Array
    return (await readVsdx(bytes)).pages.map((page) => page.shapes.length)
  }

  it('holds only the objects named, and the whole board when none are', async () => {
    const wc = open()
    const { board } = await load(wc)
    const shapes = [box('a'), { ...box('b'), x: 300 }, { ...box('c'), x: 600 }]
    electron.handlers.get(ipc.update)!(event(wc), withShapes(board, shapes), 1)
    expect(await visio(wc)).toEqual([3])
    expect(await visio(wc, ['a', 'c'])).toEqual([2])
    await expect(visio(wc, 'a')).rejects.toThrow()
  })

  it('holds only the pages the objects named are on', async () => {
    const wc = open()
    const { board } = await load(wc)
    const pages = [pageWith([box('a'), box('b')], 'one'), pageWith([box('c')], 'two')]
    electron.handlers.get(ipc.update)!(event(wc), { ...board, pages }, 1)
    expect(await visio(wc)).toEqual([2, 1])
    expect(await visio(wc, ['c'])).toEqual([1])
    expect(await visio(wc, ['a', 'c'])).toEqual([1, 1])
  })
})

describe('the page a reader outside the editor is given', () => {
  it('is the one the editor last said it shows, and the first until it says', async () => {
    const wc = open()
    const { board } = await load(wc)
    const pages = [pageWith([box('a')], 'one'), { ...pageWith([box('b')], 'two'), name: 'Later' }]
    electron.handlers.get(ipc.update)!(event(wc), { ...board, pages }, 1)
    const read = () => whiteboardPage(wc as never)
    const show = (id: unknown, frame?: object) =>
      electron.handlers.get(ipc.showPage)!(event(wc, frame), id)
    expect(await read()).toMatchObject({ page: 1, pages: 2, shapes: [box('a')] })
    show('two', {})
    show(2)
    expect((await read()).page).toBe(1)
    show('two')
    expect(await read()).toMatchObject({ page: 2, pages: 2, name: 'Later', shapes: [box('b')] })
    show('gone')
    expect((await read()).page).toBe(1)
  })
})
