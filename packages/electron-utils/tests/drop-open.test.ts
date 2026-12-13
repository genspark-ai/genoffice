import { beforeEach, describe, expect, it, vi } from 'vitest'

import {
  DROP_OPEN_CHANNEL,
  USER_FILE_PATHS_SEEN_CHANNEL,
  droppableFilePaths,
  installDropOpenBridge,
  partitionDropPayload,
} from '../src/drop-open'
import { OPENABLE_EXTENSIONS } from '../src/openable-files'

// ---- electron mock (module under test imports ipcRenderer/webUtils eagerly) ----

const electronMocks = vi.hoisted(() => ({
  send: vi.fn(),
  getPathForFile: vi.fn(),
}))

vi.mock('electron', () => ({
  ipcRenderer: { send: electronMocks.send },
  webUtils: { getPathForFile: electronMocks.getPathForFile },
}))

// ---- tiny DOM fakes ----

interface RecordedEvent {
  type: string
  handler: (ev: unknown) => void
}

/** minimal stand-in for `window` recording every listener registration */
function fakeWindow(): {
  recorded: RecordedEvent[]
  fire(type: string, ev: Record<string, unknown>): void
} {
  const recorded: RecordedEvent[] = []
  const target = {
    recorded,
    addEventListener(type: string, handler: (ev: unknown) => void) {
      recorded.push({ type, handler })
    },
    removeEventListener() {},
    fire(type: string, ev: Record<string, unknown>) {
      for (const r of recorded.filter((r) => r.type === type)) r.handler(ev)
    },
  }
  return target
}

type GlobalWithWindow = { window?: unknown }

/** the idempotence flag lives on globalThis; clear it between installs */
function resetInstallFlag(): void {
  delete (globalThis as Record<symbol | string, unknown>)[
    Symbol.for('genoffice.drop-open-installed')
  ]
}

/** DragEvent-shaped literal; only the fields the bridge touches are provided */
function fileDrag(paths: Array<string | ''>, prevented = false): Record<string, unknown> {
  return {
    defaultPrevented: prevented,
    preventDefault: vi.fn(),
    stopPropagation: vi.fn(),
    dataTransfer: {
      types: ['Files'],
      files: paths.map((p) => ({ name: p.split('/').pop() ?? '?' })),
    },
  }
}

beforeEach(() => {
  electronMocks.send.mockClear()
  electronMocks.getPathForFile.mockReset()
  resetInstallFlag()
})

describe('droppableFilePaths', () => {
  const resolveByName =
    (map: Record<string, string>) =>
    (file: File): string =>
      map[(file as { name: string }).name] ?? ''

  it('returns null when there is no dataTransfer or no Files kind', () => {
    expect(droppableFilePaths({ dataTransfer: null }, () => '')).toBeNull()
    expect(
      droppableFilePaths(
        { dataTransfer: { types: ['text/plain'], files: [] } as unknown as DataTransfer },
        () => '',
      ),
    ).toBeNull()
  })

  it('maps every dropped file through the resolver in order', () => {
    const result = droppableFilePaths(fileDrag(['a.docx', 'b.pdf']) as never, () => '/tmp')
    expect(result).toEqual(['/tmp', '/tmp'])
  })

  it('drops empty resolutions from virtual entries instead of failing', () => {
    const result = droppableFilePaths(
      fileDrag(['shot.png', 'doc.docx']) as never,
      resolveByName({ 'shot.png': '', 'doc.docx': '/tmp/doc.docx' }),
    )
    expect(result).toEqual(['/tmp/doc.docx'])
  })

  it('skips files whose path resolution throws instead of aborting the drop', () => {
    const result = droppableFilePaths(fileDrag(['bad.docx', 'good.docx']) as never, (file) => {
      if ((file as { name: string }).name === 'bad.docx') throw new Error('denied')
      return '/tmp/good.docx'
    })
    expect(result).toEqual(['/tmp/good.docx'])
  })

  it('caps resolved paths and skips overlong ones', () => {
    const names = Array.from({ length: 150 }, (_, i) => `f${i}.docx`)
    const result = droppableFilePaths(fileDrag(names) as never, () => '/tmp/x.docx')
    expect(result).toHaveLength(100)
    const overlong = droppableFilePaths(fileDrag(['a.docx']) as never, () => 'x'.repeat(5000))
    expect(overlong).toEqual([])
  })
})

describe('partitionDropPayload', () => {
  it('rejects non-array payloads outright', () => {
    expect(partitionDropPayload(null)).toEqual({ supported: [], unsupportedExts: [] })
    expect(partitionDropPayload('a.docx')).toEqual({ supported: [], unsupportedExts: [] })
    expect(partitionDropPayload({ 0: 'a.docx' })).toEqual({ supported: [], unsupportedExts: [] })
  })

  it('ignores non-string entries, whitespace-only strings, and duplicates', () => {
    const result = partitionDropPayload([' a.docx ', 'a.docx', 42, null, '', '  ', 'b.xlsx'])
    expect(result.supported).toEqual(['a.docx', 'b.xlsx'])
    expect(result.unsupportedExts).toEqual([])
  })

  it('classifies openable extensions case-insensitively', () => {
    const result = partitionDropPayload(['REPORT.DOCX', 'data.CSV', 'notes.MarkDown'])
    expect(result.supported).toEqual(['REPORT.DOCX', 'data.CSV', 'notes.MarkDown'])
  })

  it('treats a dropped .tsv as openable, not as unsupported', () => {
    const result = partitionDropPayload(['/data/variants.tsv', '/x/y.TSV'])
    expect(result.supported).toEqual(['/data/variants.tsv', '/x/y.TSV'])
    expect(result.unsupportedExts).toEqual([])
  })

  it('collects known-unsupported extensions uniquely, first-seen order', () => {
    const result = partitionDropPayload(['old.xlsb', 'x.pages', 'y.rtf', 'z.XLSB'])
    expect(result.supported).toEqual([])
    expect(result.unsupportedExts).toEqual(['xlsb', 'pages', 'rtf'])
  })

  it('opens everything the open route takes, Visio drawings included', () => {
    const dropped = OPENABLE_EXTENSIONS.map((extension) => `/x/file.${extension}`)
    expect(dropped).toEqual(expect.arrayContaining(['/x/file.vsdx', '/x/file.vsdm']))
    expect(dropped.length).toBeGreaterThan(20)
    for (const path of dropped) {
      expect(partitionDropPayload([path]), path).toEqual({ supported: [path], unsupportedExts: [] })
    }
    expect(partitionDropPayload(['/x/FLOW.VSDX']).supported).toEqual(['/x/FLOW.VSDX'])
  })

  it('reports a legacy .vsd so the shell can say how to convert it', () => {
    expect(partitionDropPayload(['/x/old.vsd', '/x/shapes.vssx'])).toEqual({
      supported: [],
      unsupportedExts: ['vsd'],
    })
  })

  it('treats a dropped legacy .ppt as openable: Slides converts it', () => {
    const result = partitionDropPayload(['/decks/legacy.ppt', 'show.pps'])
    expect(result.supported).toEqual(['/decks/legacy.ppt'])
    expect(result.unsupportedExts).toEqual(['pps'])
  })

  it('caps the number of openable files at 20', () => {
    const many = Array.from({ length: 30 }, (_, i) => `/tmp/f${i}.docx`)
    expect(partitionDropPayload(many).supported.length).toBe(20)
  })

  it('keeps the original order so the last file wins activation', () => {
    const result = partitionDropPayload(['/a.docx', '/b/c.csv', '/d.md'])
    expect(result.supported).toEqual(['/a.docx', '/b/c.csv', '/d.md'])
  })
})

describe('installDropOpenBridge', () => {
  function install(): ReturnType<typeof fakeWindow> {
    const win = fakeWindow()
    ;(globalThis as GlobalWithWindow).window = win
    installDropOpenBridge()
    return win
  }

  function uninstall(win: ReturnType<typeof fakeWindow>): void {
    delete (globalThis as GlobalWithWindow).window
    void win
    resetInstallFlag()
  }

  it('registers one dragover, a capture drop, a capture paste, and the open drop', () => {
    const win = install()
    try {
      expect(win.recorded.map((r) => r.type)).toEqual(['dragover', 'drop', 'paste', 'drop'])
    } finally {
      uninstall(win)
    }
  })

  it('is idempotent within the same process', () => {
    const win = install()
    try {
      installDropOpenBridge()
      expect(win.recorded.length).toBe(4)
    } finally {
      uninstall(win)
    }
  })

  it('cancels dragover for file drags so Chromium fires drop', () => {
    const win = install()
    try {
      const ev = fileDrag(['a.docx'])
      win.fire('dragover', ev)
      expect(ev.preventDefault).toHaveBeenCalledOnce()
    } finally {
      uninstall(win)
    }
  })

  it('leaves dragover alone for non-file drags and page-handled events', () => {
    const win = install()
    try {
      const text = {
        defaultPrevented: false,
        preventDefault: vi.fn(),
        dataTransfer: { types: ['text/plain'], files: [] },
      }
      win.fire('dragover', text)
      expect(text.preventDefault).not.toHaveBeenCalled()

      const claimed = fileDrag(['a.docx'], true)
      win.fire('dragover', claimed)
      expect(claimed.preventDefault).not.toHaveBeenCalled()
    } finally {
      uninstall(win)
    }
  })

  it('sends resolved document paths over the channel and cancels the native drop', async () => {
    electronMocks.getPathForFile.mockImplementation((f: { name: string }) => `/tmp/${f.name}`)
    const win = install()
    try {
      const ev = fileDrag(['report.docx', 'plan.md', 'photo.png'])
      win.fire('drop', ev)
      await vi.waitFor(() =>
        expect(electronMocks.send).toHaveBeenCalledWith(DROP_OPEN_CHANNEL, [
          '/tmp/report.docx',
          '/tmp/plan.md',
        ]),
      )
      expect(ev.preventDefault).toHaveBeenCalled()
    } finally {
      uninstall(win)
    }
  })

  it('forwards the tab id resolved from the drop target with the file paths', () => {
    electronMocks.getPathForFile.mockReturnValue('/tmp/report.docx')
    const win = fakeWindow()
    const target = new EventTarget()
    const getTargetTabId = vi.fn(() => 't1')
    ;(globalThis as GlobalWithWindow).window = win
    installDropOpenBridge(getTargetTabId)
    try {
      win.fire('drop', { ...fileDrag(['report.docx']), target })
      expect(getTargetTabId).toHaveBeenCalledWith(target)
      expect(electronMocks.send).toHaveBeenCalledWith(DROP_OPEN_CHANNEL, ['/tmp/report.docx'], 't1')
    } finally {
      uninstall(win)
    }
  })

  it('records a page-claimed drop in the ledger but never opens it', async () => {
    electronMocks.getPathForFile.mockImplementation((f: { name: string }) => `/tmp/${f.name}`)
    const win = install()
    try {
      const ev = fileDrag(['report.docx'], true)
      win.fire('drop', ev)
      await Promise.resolve()
      // the capture-phase ledger record must not depend on where the drop
      // landed; the open bridge stays out of the way
      expect(electronMocks.send).toHaveBeenCalledWith(USER_FILE_PATHS_SEEN_CHANNEL, [
        '/tmp/report.docx',
      ])
      expect(electronMocks.send).not.toHaveBeenCalledWith(DROP_OPEN_CHANNEL, expect.anything())
    } finally {
      uninstall(win)
    }
  })

  it('swallows unresolvable/non-document drops without sending anything', async () => {
    electronMocks.getPathForFile.mockReturnValue('')
    const win = install()
    try {
      const virtual = fileDrag(['remote.html'])
      win.fire('drop', virtual)
      const images = fileDrag(['a.png', 'b.jpg'])
      win.fire('drop', images)
      await Promise.resolve()
      expect(electronMocks.send).not.toHaveBeenCalled()
      expect(images.preventDefault).toHaveBeenCalled()
    } finally {
      uninstall(win)
    }
  })

  it('forwards known-unsupported docs too so the shell can explain why', async () => {
    electronMocks.getPathForFile.mockImplementation((f: { name: string }) => `/tmp/${f.name}`)
    const win = install()
    try {
      const ev = fileDrag(['legacy.vsd', 'flow.vsdx', 'photo.png'])
      win.fire('drop', ev)
      await vi.waitFor(() =>
        expect(electronMocks.send).toHaveBeenCalledWith(DROP_OPEN_CHANNEL, [
          '/tmp/legacy.vsd',
          '/tmp/flow.vsdx',
        ]),
      )
    } finally {
      uninstall(win)
    }
  })

  it('records pasted OS files in the ledger without opening them', async () => {
    electronMocks.getPathForFile.mockImplementation((f: { name: string }) => `/tmp/${f.name}`)
    const win = install()
    try {
      win.fire('paste', {
        clipboardData: { files: [{ name: 'report.docx' }, { name: 'photo.png' }] },
      })
      await Promise.resolve()
      expect(electronMocks.send).toHaveBeenCalledWith(USER_FILE_PATHS_SEEN_CHANNEL, [
        '/tmp/report.docx',
        '/tmp/photo.png',
      ])
      expect(electronMocks.send).not.toHaveBeenCalledWith(DROP_OPEN_CHANNEL, expect.anything())
    } finally {
      uninstall(win)
    }
  })
})
