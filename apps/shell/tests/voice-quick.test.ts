import { describe, expect, it } from 'vitest'
import { LANGS } from '@genoffice/i18n'
import {
  chineseNumber,
  DESK_SHORTCUTS,
  deskShortcut,
  QUICK_COMMANDS,
  QUICK_LANGUAGES,
} from '../src/main/voice/strings-voice-quick'
import {
  again,
  repeats,
  browserOnly,
  deskKeys,
  isHistoryItem,
  quickCommand,
  changesIn,
  redoFollowsUndo,
  undoIsOneStep,
} from '../src/main/voice/voice-quick'
import { asrPrompt, isStop, isWait, spokenKey } from '../src/main/voice/strings-voice'
import {
  isBrowser,
  isSpokenYes,
  missingPermissions,
  windowOnTop,
} from '../src/main/voice/voice-guard'
import { takesShortcut, type DeskElement } from '../src/main/voice/voice-desktop'

const to = (step: string) => ({ tool: 'move_view', args: { to: step } })
const page = (number: number) => ({ tool: 'move_view', args: { page: number } })

describe('commands run without the model', () => {
  it.each([
    ['下一页。', to('next')], // public-hygiene: fixture
    ['再下一页。', to('next')], // public-hygiene: fixture
    ['请翻到下一页', to('next')], // public-hygiene: fixture
    ['翻页', to('next')], // public-hygiene: fixture
    ['上一页吧', to('previous')], // public-hygiene: fixture
    ['往下翻一点', to('down')], // public-hygiene: fixture
    ['向上滚动', to('up')], // public-hygiene: fixture
    ['回到顶部', to('start')], // public-hygiene: fixture
    ['翻到最后一页', to('end')], // public-hygiene: fixture
    ['看一下第2页。', page(2)], // public-hygiene: fixture
    ['翻到第十二页', page(12)], // public-hygiene: fixture
    ['Next page, please.', to('next')],
    ['Go to page 7.', page(7)],
    ['次のページ', to('next')],
    ['放大页面', { tool: 'zoom_view', args: { to: 'in' } }], // public-hygiene: fixture
    ['撤销。', { tool: 'undo' }], // public-hygiene: fixture
    ['撤销上一步', { tool: 'undo' }], // public-hygiene: fixture
    ['Undo that.', { tool: 'undo' }],
    ['重做', { tool: 'redo' }], // public-hygiene: fixture
    ['\u56de\u5230\u9996\u9875。', { tool: 'home' }], // public-hygiene: fixture
    ['\u8bf7\u8fd4\u56de\u5230\u9996\u9875', { tool: 'home' }], // public-hygiene: fixture
    ['\u56de\u5230\u9996\u9801', { tool: 'home' }], // public-hygiene: fixture
    ['\u5411\u4e0b\u6efe\u52d5', to('down')], // public-hygiene: fixture
    ['\u7ffb\u5230\u7d50\u5c3e', to('end')], // public-hygiene: fixture
    ['\u53d6\u6d88\u5fa9\u539f', { tool: 'redo' }], // public-hygiene: fixture
    ['\u518d\u6765\u4e00\u6b21', { tool: 'again' }], // public-hygiene: fixture
    ['Back to home.', { tool: 'home' }],
    ['Again', { tool: 'again' }],
    ['Could you scroll down, please?', to('down')],
    ['Page five', page(5)],
    ['Go to slide twelve.', page(12)],
    ['Bitte n\u00e4chste Seite', to('next')],
    ['Seite 3', page(3)],
    ["Page suivante, s'il vous pla\u00eet.", to('next')],
    ['Deshacer', { tool: 'undo' }],
    [
      '\u0421\u043b\u0435\u0434\u0443\u044e\u0449\u0430\u044f \u0441\u0442\u0440\u0430\u043d\u0438\u0446\u0430',
      to('next'),
    ],
    ['3\u30da\u30fc\u30b8', page(3)],
    ['5. sayfa', page(5)],
    ['Cofnij', { tool: 'undo' }],
    ['Volgende pagina', to('next')],
  ])('takes %s', (said, command) => {
    expect(quickCommand(said, 'docs')).toEqual(command)
  })

  it.each([
    '下一页我看一下。', // public-hygiene: fixture
    '能翻得下一页吗？', // public-hygiene: fixture
    '下一页的标题加粗', // public-hygiene: fixture
    '删除第2页', // public-hygiene: fixture
    '在第2页插入图片', // public-hygiene: fixture
    '放大', // public-hygiene: fixture
    '放大一点', // public-hygiene: fixture
    '把图片放大', // public-hygiene: fixture
    'zoom in',
    '撤销加粗', // public-hygiene: fixture
    'undo the last three changes',
    '第0页', // public-hygiene: fixture
    '下一张', // public-hygiene: fixture
    'new page',
    'page zero',
    'page twenty one',
    'again and again',
    '',
    '。',
  ])('leaves "%s" to the model', (said) => {
    expect(quickCommand(said, 'docs')).toBeNull()
  })

  it('counts slides by the piece in a deck only', () => {
    expect(quickCommand('下一张', 'slides')).toEqual(to('next')) // public-hygiene: fixture
    expect(quickCommand('第三张幻灯片', 'slides')).toEqual(page(3)) // public-hygiene: fixture
  })

  it('leaves the pages of a workbook to the model', () => {
    expect(quickCommand('下一页', 'sheets')).toBeNull() // public-hygiene: fixture
    expect(quickCommand('第2页', 'sheets')).toBeNull() // public-hygiene: fixture
    expect(quickCommand('往下翻', 'sheets')).toEqual(to('down')) // public-hygiene: fixture
    expect(quickCommand('撤销', 'sheets')).toEqual({ tool: 'undo' }) // public-hygiene: fixture
  })

  it('reads numerals as they are spoken', () => {
    expect(
      ['二', '十', '十五', '二十', '九十九', '一百', '一百零三', '两百二十'].map(chineseNumber), // public-hygiene: fixture
    ).toEqual([2, 10, 15, 20, 99, 100, 103, 220])
    expect(chineseNumber('二三')).toBeNull() // public-hygiene: fixture
    expect(chineseNumber('百')).toBeNull() // public-hygiene: fixture
  })
})

describe('undo and redo', () => {
  const turn = (...did: string[]) => ({ said: '', reply: '', did })

  it('is one step only after a command that was one edit', () => {
    expect(undoIsOneStep([])).toBe(true)
    expect(undoIsOneStep([turn('apply_ops {}')])).toBe(true)
    expect(undoIsOneStep([turn('apply_ops {}'), turn('move_view {"to":"next"}')])).toBe(true)
    expect(undoIsOneStep([turn('apply_ops {}', 'insert_content {}')])).toBe(false)
    expect(undoIsOneStep([turn('ask_assistant {}')])).toBe(false)
    expect(undoIsOneStep([{ said: '', reply: '', panel: true }])).toBe(false)
    expect(undoIsOneStep([{ ...turn('undo {}'), quick: true }])).toBe(true)
    expect(undoIsOneStep([{ ...turn('press_keys {"keys":"cmd+v"}'), quick: true }])).toBe(false)
  })

  it('does not count moving the view as a change', () => {
    expect(changesIn(['move_view {"to":"next"}', 'zoom_view {}'])).toEqual([])
    expect(changesIn(['move_view {}', 'apply_ops {}'])).toEqual(['apply_ops {}'])
  })

  it('redoes only right after an undo', () => {
    expect(redoFollowsUndo([])).toBe(false)
    expect(redoFollowsUndo([turn('apply_ops {}')])).toBe(false)
    expect(redoFollowsUndo([{ ...turn('undo {}'), quick: true }])).toBe(true)
  })

  it('knows the menu item by its command or its shortcut, never a system role', () => {
    expect(isHistoryItem({ id: 'docs-cmd:undo', accelerator: 'Alt+U' }, 'undo')).toBe(true)
    expect(isHistoryItem({ id: 'docs-cmd:redo' }, 'undo')).toBe(false)
    expect(isHistoryItem({ id: '12', accelerator: 'CmdOrCtrl+Z' }, 'undo')).toBe(true)
    expect(isHistoryItem({ accelerator: 'Shift+CmdOrCtrl+Z' }, 'undo')).toBe(false)
    expect(isHistoryItem({ accelerator: 'Shift+CmdOrCtrl+Z' }, 'redo')).toBe(true)
    expect(isHistoryItem({ role: 'undo', accelerator: 'CmdOrCtrl+Z' }, 'undo')).toBe(false)
  })
})

const STOPS = ['停一下。', '听一下', '停下来', '先别弄了'] // public-hygiene: fixture

describe('stop words', () => {
  it('hold only as the whole utterance', () => {
    for (const said of [...STOPS, 'Stop it.']) {
      // public-hygiene: fixture
      expect(isStop(said)).toBe(true)
    }
    for (const said of ['停止加粗', '取消加粗', '别弄了标题']) expect(isStop(said)).toBe(false) // public-hygiene: fixture
  })
})

describe('missing permissions', () => {
  it('names what is not allowed and the call that asks for it', () => {
    expect(missingPermissions({ screen: true, control: true })).toBe('')
    const screen = missingPermissions({ screen: false, control: true })
    expect(screen).toContain('look_screen')
    expect(screen).not.toContain('read_window')
    expect(missingPermissions({ screen: false, control: false })).toContain(
      'call read_window or look_screen before any other step',
    )
  })
})

describe('shortcuts for the application in front', () => {
  it.each([
    ['Save.', 'save'],
    ['please save it', 'save'],
    ['\u4fdd\u5b58\u4e00\u4e0b\u3002', 'save'], // public-hygiene: fixture
    ['\u5e2e\u6211\u590d\u5236', 'copy'], // public-hygiene: fixture
    ['Paste', 'paste'],
    ['\u5168\u9009', 'selectAll'], // public-hygiene: fixture
    ['New tab', 'newTab'],
    ['\u6253\u5f00\u65b0\u6807\u7b7e\u9875', 'newTab'], // public-hygiene: fixture
    ['Refresh the page.', 'reload'],
  ])('%s', (said, shortcut) => {
    expect(deskShortcut(said)).toBe(shortcut)
  })

  it.each([
    'save as',
    'save it as report.txt',
    'copy the first line',
    'paste it into the form',
    '\u4fdd\u5b58\u5230\u684c\u9762', // public-hygiene: fixture
    '\u590d\u5236\u7b2c\u4e00\u884c', // public-hygiene: fixture
    'new tab with example.com',
    'cut',
    'cut the picture in half',
  ])('leaves "%s" to the model', (said) => {
    expect(deskShortcut(said)).toBeNull()
  })

  it('presses the keys of the system', () => {
    expect(deskKeys('save', true)).toBe('cmd+s')
    expect(deskKeys('newTab', false)).toBe('ctrl+t')
    expect(browserOnly('newTab')).toBe(true)
    expect(browserOnly('reload')).toBe(true)
    expect(browserOnly('save')).toBe(false)
  })

  it('knows a browser by either of its names', () => {
    expect(isBrowser({ app: 'Safari' })).toBe(true)
    expect(isBrowser({ app: 'Safari\u6d4f\u89c8\u5668', plain: 'Safari' })).toBe(true)
    expect(isBrowser({ app: 'Google Chrome' })).toBe(true)
    expect(isBrowser({ app: 'msedge.exe' })).toBe(true)
    expect(isBrowser({ app: 'TextEdit' })).toBe(false)
  })

  it('is for the window on top, never ours or a terminal', () => {
    const voice = (window: { app: string }): boolean => window.app === 'voice'
    const safari = { app: 'Safari', pid: 7 }
    expect(windowOnTop([{ app: 'voice', pid: 1 }, safari], 1, voice)).toBe(safari)
    expect(windowOnTop([{ app: 'GenOffice', pid: 1 }, safari], 1, voice)).toBeNull()
    expect(windowOnTop([{ app: 'Terminal', pid: 9 }, safari], 1, voice)).toBeNull()
  })

  it('is pressed only where the window was read and takes it plainly', () => {
    const field = (extra: Partial<DeskElement>): DeskElement =>
      ({ id: 1, role: 'AXTextField', bounds: { x: 0, y: 0, w: 1, h: 1 }, ...extra }) as DeskElement
    const none = { dialog: false }
    expect(takesShortcut(none, null, false)).toBe(true)
    expect(takesShortcut({ dialog: true }, null, false)).toBe(false)
    expect(takesShortcut(null, null, false)).toBe(false)
    expect(takesShortcut({}, null, false)).toBe(false)
    expect(takesShortcut(none, [field({ focused: true })], true)).toBe(true)
    expect(takesShortcut(none, [field({ focused: true, secure: true })], true)).toBe(false)
    expect(
      takesShortcut(none, [field({ focused: true, subrole: 'AXSecureTextField' })], true),
    ).toBe(false)
    expect(takesShortcut(none, null, true)).toBe(false)
    expect(takesShortcut(none, [field({})], true)).toBe(false)
  })
})

describe('what each language says', () => {
  const names = [...QUICK_COMMANDS.map(([name]) => name), ...DESK_SHORTCUTS]

  it('is there for every language of the interface', () => {
    expect(Object.keys(QUICK_LANGUAGES).sort()).toEqual([...LANGS].sort())
  })

  it.each(Object.entries(QUICK_LANGUAGES))('%s has words for every command', (_lang, words) => {
    for (const name of names) expect(words[name].length, name).toBeGreaterThan(0)
  })

  it('means one command by one phrase, in whichever language', () => {
    const meant = new Map<string, string>()
    for (const [lang, words] of Object.entries(QUICK_LANGUAGES)) {
      for (const name of names) {
        for (const text of words[name]) {
          const key = spokenKey(text)
          expect(meant.get(key) ?? name, `${lang}: ${text}`).toBe(name)
          meant.set(key, name)
        }
      }
    }
  })

  it('never takes a word that stops, waits or says yes', () => {
    for (const [lang, words] of Object.entries(QUICK_LANGUAGES)) {
      for (const name of names) {
        for (const text of words[name]) {
          expect(isStop(text) || isWait(text) || isSpokenYes(text), `${lang}: ${text}`).toBe(false)
        }
      }
    }
  })

  it.each(Object.entries(QUICK_LANGUAGES))('%s goes to a page by its number', (_lang, words) => {
    for (const text of words.page) {
      expect(quickCommand(text.replace('{n}', '4'), 'docs'), text).toEqual(page(4))
    }
  })

  it.each(Object.entries(QUICK_LANGUAGES))('%s is taken with its courtesies', (_lang, words) => {
    const said = `${words.before[0] ?? ''} ${words.next[0]} ${words.after[0] ?? ''}`
    expect(quickCommand(said, 'docs')).toEqual(to('next'))
  })
})

describe('again', () => {
  const step = { tool: 'move_view', args: { to: 'next' } } as const

  it('is the step just taken, in the same tab, for a quarter of a minute', () => {
    const last = { command: step, tab: 'a', at: 1000 }
    expect(again(last, 'a', 9000)).toEqual(step)
    expect(again(last, 'b', 9000)).toBeNull()
    expect(again(last, 'a', 17000)).toBeNull()
    expect(again(null, 'a', 9000)).toBeNull()
  })

  it('repeats a step of the view, never a place gone to', () => {
    expect(repeats(step)).toBe(true)
    expect(repeats({ tool: 'zoom_view', args: { to: 'in' } })).toBe(true)
    expect(repeats({ tool: 'move_view', args: { to: 'start' } })).toBe(false)
    expect(repeats({ tool: 'move_view', args: { page: 3 } })).toBe(false)
    expect(repeats({ tool: 'zoom_view', args: { to: 'fit' } })).toBe(false)
    expect(repeats({ tool: 'undo' })).toBe(false)
  })

  it('leaves the home page out of what an undo takes back', () => {
    expect(changesIn(['show_home {}'])).toEqual([])
  })
})

describe('the prompt for the recognizer', () => {
  it('goes along only where the interface is in simplified characters', () => {
    expect(asrPrompt('zh')).not.toBe('')
    expect(['en', 'zh-TW', 'ja', 'de'].map(asrPrompt)).toEqual(['', '', '', ''])
  })
})
