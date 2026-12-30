import { chmodSync, mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'

import { describe, expect, it, vi } from 'vitest'

import { saveAsSuggestion, showOpenDialogWithMemory, showSaveDialogWithMemory } from '../src/index'

import type { Dialog } from 'electron'

function fakeDialog(overrides: Partial<Dialog> = {}): Dialog {
  return {
    showOpenDialog: vi.fn().mockResolvedValue({ canceled: true, filePaths: [] }),
    showSaveDialog: vi.fn().mockResolvedValue({ canceled: true, filePath: '' }),
    ...overrides,
  } as unknown as Dialog
}

const pickedOpen = (paths: string[]) =>
  vi.fn().mockResolvedValue({ canceled: false, filePaths: paths })
const pickedSave = (path: string) => vi.fn().mockResolvedValue({ canceled: false, filePath: path })

describe('showOpenDialogWithMemory', () => {
  it('passes options through unchanged before any pick was made', async () => {
    const dialog = fakeDialog()
    await showOpenDialogWithMemory(dialog, undefined, { properties: ['openFile'] })
    expect(dialog.showOpenDialog).toHaveBeenCalledWith({ properties: ['openFile'] })
  })

  it('remembers the picked directory and injects it as defaultPath next time', async () => {
    const dialog = fakeDialog({ showOpenDialog: pickedOpen([join('/work', 'report.docx')]) })
    await showOpenDialogWithMemory(dialog, undefined, {})
    await showOpenDialogWithMemory(dialog, undefined, {})
    expect(dialog.showOpenDialog).toHaveBeenLastCalledWith({ defaultPath: join('/work') })
  })

  it('forwards the parent window when given', async () => {
    const dialog = fakeDialog()
    const parent = { id: 1 } as never
    await showOpenDialogWithMemory(dialog, parent, {})
    expect(dialog.showOpenDialog).toHaveBeenCalledWith(parent, {})
  })

  it('remembers the selected directory itself for openDirectory pickers', async () => {
    const dialog = fakeDialog({ showOpenDialog: pickedOpen(['/exports/images']) })
    await showOpenDialogWithMemory(dialog, undefined, { properties: ['openDirectory'] })
    await showOpenDialogWithMemory(dialog, undefined, {})
    expect(dialog.showOpenDialog).toHaveBeenLastCalledWith({ defaultPath: '/exports/images' })
  })

  it('keeps an explicit absolute defaultPath untouched', async () => {
    const dialog = fakeDialog({ showOpenDialog: pickedOpen([join('/work', 'a.docx')]) })
    await showOpenDialogWithMemory(dialog, undefined, {})
    await showOpenDialogWithMemory(dialog, undefined, { defaultPath: '/elsewhere/b.docx' })
    expect(dialog.showOpenDialog).toHaveBeenLastCalledWith({ defaultPath: '/elsewhere/b.docx' })
  })

  it('does not remember canceled picks', async () => {
    const dialog = fakeDialog()
    await showOpenDialogWithMemory(dialog, undefined, {})
    await showOpenDialogWithMemory(dialog, undefined, {})
    expect(dialog.showOpenDialog).toHaveBeenLastCalledWith({})
  })
})

describe('showSaveDialogWithMemory', () => {
  it('anchors a bare file-name suggestion in the remembered directory', async () => {
    const dialog = fakeDialog({ showSaveDialog: pickedSave(join('/work', 'deck.pptx')) })
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'deck.pptx' })
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'deck2.pptx' })
    expect(dialog.showSaveDialog).toHaveBeenLastCalledWith({
      defaultPath: join('/work', 'deck2.pptx'),
    })
  })

  it('shares the remembered directory between save and open dialogs', async () => {
    const dialog = fakeDialog({ showSaveDialog: pickedSave(join('/work', 'deck.pptx')) })
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'deck.pptx' })
    await showOpenDialogWithMemory(dialog, undefined, {})
    expect(dialog.showOpenDialog).toHaveBeenCalledWith({ defaultPath: join('/work') })
  })

  it('keeps an explicit absolute defaultPath untouched', async () => {
    const dialog = fakeDialog({ showSaveDialog: pickedSave(join('/work', 'a.pdf')) })
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: '/docs/tab.pdf' })
    expect(dialog.showSaveDialog).toHaveBeenCalledWith({ defaultPath: '/docs/tab.pdf' })
  })

  it('isolates memory between different dialog instances', async () => {
    const first = fakeDialog({ showOpenDialog: pickedOpen([join('/work', 'a.docx')]) })
    const second = fakeDialog()
    await showOpenDialogWithMemory(first, undefined, {})
    await showOpenDialogWithMemory(second, undefined, {})
    expect(second.showOpenDialog).toHaveBeenCalledWith({})
  })

  it('anchors a bare file-name suggestion in the fallback dir when nothing is remembered', async () => {
    const dialog = fakeDialog()
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'deck.pptx' }, '/default/save')
    expect(dialog.showSaveDialog).toHaveBeenCalledWith({
      defaultPath: join('/default/save', 'deck.pptx'),
    })
  })

  it('prefers the remembered directory over the fallback dir', async () => {
    const dialog = fakeDialog({ showSaveDialog: pickedSave(join('/work', 'deck.pptx')) })
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'deck.pptx' })
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'b.pptx' }, '/default/save')
    expect(dialog.showSaveDialog).toHaveBeenLastCalledWith({
      defaultPath: join('/work', 'b.pptx'),
    })
  })

  it('keeps an explicit absolute defaultPath untouched even with a fallback dir', async () => {
    const dialog = fakeDialog()
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: '/docs/tab.pdf' }, '/default')
    expect(dialog.showSaveDialog).toHaveBeenCalledWith({ defaultPath: '/docs/tab.pdf' })
  })
})

describe('saveAsSuggestion', () => {
  it('suggests the source document folder with the new name (Word parity)', () => {
    expect(saveAsSuggestion(join('/work', 'report.docx'), 'report.docx')).toBe(
      join('/work', 'report.docx'),
    )
    expect(saveAsSuggestion(join('/work', 'report.docx'), 'copy.docx')).toBe(
      join('/work', 'copy.docx'),
    )
  })

  it('falls back to the bare name for a document that was never on disk', () => {
    expect(saveAsSuggestion(null, 'Untitled.docx')).toBe('Untitled.docx')
    expect(saveAsSuggestion(undefined, 'Untitled.docx')).toBe('Untitled.docx')
    expect(saveAsSuggestion('', 'Untitled.pptx')).toBe('Untitled.pptx')
  })

  it('beats the remembered directory when threaded through the save dialog', async () => {
    const dialog = fakeDialog({ showSaveDialog: pickedSave(join('/elsewhere', 'x.docx')) })
    // a pick in /elsewhere seeds the remembered directory…
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'x.docx' })
    // …but Save As of a document living in /work still opens in /work
    await showSaveDialogWithMemory(dialog, undefined, {
      defaultPath: saveAsSuggestion(join('/work', 'report.docx'), 'report.docx'),
    })
    expect(dialog.showSaveDialog).toHaveBeenLastCalledWith({
      defaultPath: join('/work', 'report.docx'),
    })
  })
})

describe('deferred save dialog directory suggestions', () => {
  it('resolves the fallback only when no stronger suggestion exists', async () => {
    const dialog = fakeDialog()
    const fallback = vi.fn(() => '/default')
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'file.docx' }, fallback)
    expect(fallback).toHaveBeenCalledOnce()
    expect(dialog.showSaveDialog).toHaveBeenCalledWith({
      defaultPath: join('/default', 'file.docx'),
    })
  })

  it('does not resolve a fallback for an explicit source folder', async () => {
    const dialog = fakeDialog()
    const fallback = vi.fn(() => {
      throw new Error('unavailable')
    })
    await showSaveDialogWithMemory(
      dialog,
      undefined,
      { defaultPath: '/source/file.docx' },
      fallback,
    )
    expect(fallback).not.toHaveBeenCalled()
  })

  it('does not resolve a fallback when the user already chose a directory', async () => {
    const dialog = fakeDialog({ showSaveDialog: pickedSave('/chosen/first.docx') })
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'first.docx' })
    const fallback = vi.fn(() => {
      throw new Error('unavailable')
    })
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'next.docx' }, fallback)
    expect(fallback).not.toHaveBeenCalled()
    expect(dialog.showSaveDialog).toHaveBeenLastCalledWith({
      defaultPath: join('/chosen', 'next.docx'),
    })
  })

  it('keeps the filename and opens the dialog if its optional fallback fails', async () => {
    const dialog = fakeDialog()
    await showSaveDialogWithMemory(dialog, undefined, { defaultPath: 'file.docx' }, () => {
      throw new Error('unavailable')
    })
    expect(dialog.showSaveDialog).toHaveBeenCalledWith({ defaultPath: 'file.docx' })
  })

  it('does not swallow an error from the actual native dialog', async () => {
    const error = new Error('dialog failed')
    const dialog = fakeDialog({ showSaveDialog: vi.fn().mockRejectedValue(error) })
    await expect(
      showSaveDialogWithMemory(dialog, undefined, {}, () => {
        throw new Error('unavailable')
      }),
    ).rejects.toBe(error)
  })
})

// Windows has no folder mode to refuse a new file with, and root is refused nothing.
describe.skipIf(process.platform === 'win32' || process.getuid?.() === 0)(
  'a save dialog for a document whose folder takes no new file',
  () => {
    it('starts in the fallback folder, under the same name', async () => {
      const folder = mkdtempSync(join(tmpdir(), 'eu-dialog-ro-'))
      chmodSync(folder, 0o555)
      try {
        const dialog = fakeDialog()
        await showSaveDialogWithMemory(
          dialog,
          undefined,
          { defaultPath: saveAsSuggestion(join(folder, 'report.docx'), 'report.docx') },
          '/fallback',
        )
        expect(dialog.showSaveDialog).toHaveBeenCalledWith({
          defaultPath: join('/fallback', 'report.docx'),
        })
      } finally {
        chmodSync(folder, 0o755)
        rmSync(folder, { recursive: true, force: true })
      }
    })

    it('does not go back to that folder when it is the one the last dialog was in', async () => {
      const folder = mkdtempSync(join(tmpdir(), 'eu-dialog-ro-'))
      chmodSync(folder, 0o555)
      try {
        const dialog = fakeDialog({ showOpenDialog: pickedOpen([join(folder, 'report.docx')]) })
        await showOpenDialogWithMemory(dialog, undefined, {})
        await showSaveDialogWithMemory(
          dialog,
          undefined,
          { defaultPath: join(folder, 'report.docx') },
          '/fallback',
        )
        expect(dialog.showSaveDialog).toHaveBeenCalledWith({
          defaultPath: join('/fallback', 'report.docx'),
        })
      } finally {
        chmodSync(folder, 0o755)
        rmSync(folder, { recursive: true, force: true })
      }
    })

    it('starts in the folder of the last dialog when that one takes a new file', async () => {
      const folder = mkdtempSync(join(tmpdir(), 'eu-dialog-ro-'))
      const other = mkdtempSync(join(tmpdir(), 'eu-dialog-rw-'))
      chmodSync(folder, 0o555)
      try {
        const dialog = fakeDialog({ showOpenDialog: pickedOpen([join(other, 'notes.docx')]) })
        await showOpenDialogWithMemory(dialog, undefined, {})
        await showSaveDialogWithMemory(
          dialog,
          undefined,
          { defaultPath: join(folder, 'report.docx') },
          '/fallback',
        )
        expect(dialog.showSaveDialog).toHaveBeenCalledWith({
          defaultPath: join(other, 'report.docx'),
        })
      } finally {
        chmodSync(folder, 0o755)
        rmSync(folder, { recursive: true, force: true })
        rmSync(other, { recursive: true, force: true })
      }
    })
  },
)
