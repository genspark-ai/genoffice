import { spokenKey } from './strings-voice'
import ar from './i18n/quick/ar'
import cs from './i18n/quick/cs'
import de from './i18n/quick/de'
import en from './i18n/quick/en'
import es from './i18n/quick/es'
import fr from './i18n/quick/fr'
import he from './i18n/quick/he'
import hi from './i18n/quick/hi'
import hu from './i18n/quick/hu'
import id from './i18n/quick/id'
import it from './i18n/quick/it'
import ja from './i18n/quick/ja'
import ko from './i18n/quick/ko'
import ms from './i18n/quick/ms'
import nl from './i18n/quick/nl'
import pl from './i18n/quick/pl'
import pt from './i18n/quick/pt'
import ru from './i18n/quick/ru'
import th from './i18n/quick/th'
import tr from './i18n/quick/tr'
import vi from './i18n/quick/vi'
import zh from './i18n/quick/zh'
import zhTW from './i18n/quick/zh-TW'
import type { QuickWords } from './i18n/quick/words'

/**
 * Commands that mean one thing whatever is on the screen run without the model.
 * Only a whole utterance counts, and what could mean something else ("zoom in"
 * said of a picture) is left out: the model sees the screen. What each language
 * says is in i18n/quick, one file per language.
 * Electron-free, so it runs under vitest.
 */
export type QuickCommand =
  | { tool: 'move_view'; args: { to: string } | { page: number } }
  | { tool: 'zoom_view'; args: { to: string } }
  | { tool: 'undo' | 'redo' | 'home' | 'again' }

/** Shortcuts every application answers the same way; a tab is a browser's. */
export type DeskShortcut = 'save' | 'copy' | 'paste' | 'selectAll' | 'newTab' | 'reload'

export const QUICK_LANGUAGES: Record<string, QuickWords> = {
  en,
  zh,
  'zh-TW': zhTW,
  ja,
  ko,
  fr,
  de,
  es,
  pt,
  it,
  ru,
  ar,
  th,
  id,
  ms,
  vi,
  tr,
  pl,
  cs,
  nl,
  he,
  hi,
  hu,
}
const ALL = Object.values(QUICK_LANGUAGES)

type Phrases = Exclude<keyof QuickWords, 'page' | 'numbers' | 'before' | 'after'>

const move = (to: string): QuickCommand => ({ tool: 'move_view', args: { to } })
const zoom = (to: string): QuickCommand => ({ tool: 'zoom_view', args: { to } })

export const QUICK_COMMANDS: Array<[Phrases, QuickCommand]> = [
  ['next', move('next')],
  ['previous', move('previous')],
  ['down', move('down')],
  ['up', move('up')],
  ['start', move('start')],
  ['end', move('end')],
  ['zoomIn', zoom('in')],
  ['zoomOut', zoom('out')],
  ['zoomFit', zoom('fit')],
  ['undo', { tool: 'undo' }],
  ['redo', { tool: 'redo' }],
  ['home', { tool: 'home' }],
  ['again', { tool: 'again' }],
]
export const DESK_SHORTCUTS: DeskShortcut[] = [
  'save',
  'copy',
  'paste',
  'selectAll',
  'newTab',
  'reload',
]

const spoken = <T>(pairs: Array<[Phrases, T]>): Map<string, T> =>
  new Map(
    ALL.flatMap((words) =>
      pairs.flatMap(([name, value]) =>
        words[name].map((text) => [spokenKey(text), value] as const),
      ),
    ),
  )

const EXACT = spoken(QUICK_COMMANDS)
const DESK = spoken(DESK_SHORTCUTS.map((shortcut) => [shortcut, shortcut]))

const escaped = (text: string): string => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
// the longest first, so a courtesy is not left half taken off
const anyOf = (texts: string[]): string =>
  [...new Set(texts.map(spokenKey))]
    .filter(Boolean)
    .sort((one, other) => other.length - one.length)
    .map(escaped)
    .join('|')

const BEFORE = new RegExp(`^(?:${anyOf(ALL.flatMap((words) => words.before))})+`)
const AFTER = new RegExp(`(?:${anyOf(ALL.flatMap((words) => words.after))})+$`)

/** What was said, and what is left of it without its courtesies: a short one may also be the end of a word. */
function readings(said: string): string[] {
  const whole = spokenKey(said)
  const led = whole.replace(BEFORE, '')
  return [...new Set([whole, led, whole.replace(AFTER, ''), led.replace(AFTER, '')])]
}

/** The shortcut a whole utterance plainly asks for in the application in front. */
export function deskShortcut(said: string): DeskShortcut | null {
  for (const key of readings(said)) {
    const shortcut = DESK.get(key)
    if (shortcut) return shortcut
  }
  return null
}

const GO = '(?:翻到|翻回|翻|跳到|跳转到|转到|切到|切换到|去|看|看一下|看看|回到|到|显示)?'
const SCROLL = '(?:翻动|翻動|翻|滚动|滾動|滚|滾|滑动|滑動|滑|捲動|捲)'
const PAGE = '(?:[页頁]|[张張](?:幻灯片|投影片)?|[页頁]幻灯片)'
const VIEW = '(?:页面|頁面|文档|文檔|视图|檢視|显示|顯示)'
const CHINESE: Array<[RegExp, QuickCommand]> = (
  [
    [`${GO}下一?${PAGE}|(?:往下|向下|往后|向后|往後|向後)翻一?[页頁]|翻[页頁]`, move('next')],
    [`${GO}上一?${PAGE}|(?:往上|向上|往前|向前)翻一?[页頁]`, move('previous')],
    [`[往向]下${SCROLL}(?:一?[点點]|一些|一屏)?`, move('down')],
    [`[往向]上${SCROLL}(?:一?[点點]|一些|一屏)?`, move('up')],
    [
      '(?:回到|返回|翻到|滚到|滾到|滚动到|滾動到|捲到|跳到|拉到)(?:文档|文檔)?的?(?:最?开头|最?開頭|顶部|頂部|最上面|最顶上|最頂上|最前面)',
      move('start'),
    ],
    [
      '(?:翻到|滚到|滾到|滚动到|滾動到|捲到|跳到|拉到)(?:文档|文檔)?的?(?:末尾|结尾|結尾|底部|最下面|最底下|最后面|最後面)',
      move('end'),
    ],
    [`${GO}(?:最后|最後)一${PAGE}`, move('end')],
    [`(?:放大|拉大)${VIEW}|(?:把)?${VIEW}(?:放大|调大|調大)`, zoom('in')],
    [`(?:缩小|縮小)${VIEW}|(?:把)?${VIEW}(?:缩小|縮小|调小|調小)`, zoom('out')],
    ['(?:适合|适应|適合|適應)(?:页面|頁面|窗口|視窗)?(?:宽度|寬度)', zoom('fit')],
    ['撤销|撤銷|撤消|(?:撤销|撤銷)(?:上|刚才|剛才)一?步|復原', { tool: 'undo' }],
    ['重做|取消撤销|取消撤銷|取消復原', { tool: 'redo' }],
  ] as Array<[string, QuickCommand]>
).map(([core, command]) => [new RegExp(`^(?:${core})$`), command])

const HAN_NUMBER = '[一二两三四五六七八九十百]+'
const CHINESE_PAGE = new RegExp(`^${GO}第([0-9]+|${HAN_NUMBER})${PAGE}$`)
const ENGLISH_PAGE = /^(?:(?:go|jump|turn)to|show(?:me)?)?(?:page|slide)(?:number)?([0-9]+)$/

const NUMBER_WORDS = new Map(
  ALL.flatMap((words) =>
    (words.numbers ?? []).map((word, index) => [spokenKey(word), index + 1] as const),
  ),
)
// stands where the number is until the phrase is a pattern: spokenKey leaves it alone
const NUMBER_SLOT = '\ue000'
const NUMBER = `([0-9]+|${HAN_NUMBER}|${anyOf([...NUMBER_WORDS.keys()])})`
const PAGE_PHRASES = [
  ...new Set(
    ALL.flatMap((words) => words.page).map((text) => spokenKey(text.replace('{n}', NUMBER_SLOT))),
  ),
]
  .sort((one, other) => other.length - one.length)
  .map((text) => escaped(text).replace(NUMBER_SLOT, NUMBER))
const SPOKEN_PAGE = new RegExp(`^(?:${PAGE_PHRASES.join('|')})$`)

const DIGITS = '零一二三四五六七八九'
/** Numerals up to 999 as speech writes them; null for one that is not well formed. */
export function chineseNumber(text: string): number | null {
  const found = /^(?:(.)百)?(?:([一二两三四五六七八九])?(十))?零?([一二三四五六七八九])?$/.exec(
    text.replace(/^两百/, '二百'),
  )
  if (!found) return null
  const digit = (char: string | undefined): number => (char ? DIGITS.indexOf(char) : 0)
  const hundreds = digit(found[1])
  const value = hundreds * 100 + (found[3] ? (digit(found[2]) || 1) * 10 : 0) + digit(found[4])
  return hundreds >= 0 && value > 0 ? value : null
}

/** The number a page was asked for by, as digits, as a word or in Han numerals; null for none that is well formed. */
function pageNumber(text: string): number | null {
  if (/^[0-9]+$/.test(text)) return Number(text) || null
  return NUMBER_WORDS.get(text) ?? chineseNumber(text)
}

/** What a whole utterance plainly asks for in a tab of this kind, before anything on the screen is considered. */
export function plainCommand(said: string, kind: string): QuickCommand | null {
  for (const key of readings(said)) {
    const exact = EXACT.get(key)
    if (exact) return exact
    // outside a deck, "the next one" counted as a sheet may be a picture or a table
    if (kind !== 'slides' && /[张張]$/.test(key)) return null
    const page =
      CHINESE_PAGE.exec(key)?.[1] ??
      ENGLISH_PAGE.exec(key)?.[1] ??
      SPOKEN_PAGE.exec(key)?.slice(1).find(Boolean)
    if (page) {
      const number = pageNumber(page)
      return number ? { tool: 'move_view', args: { page: number } } : null
    }
    const chinese = CHINESE.find(([pattern]) => pattern.test(key))
    if (chinese) return chinese[1]
  }
  return null
}
