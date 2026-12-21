import {
  ENTER_SAFE_FIELD_WORDS,
  OVERWRITE_WORDS,
  RISKY_CONTROL_WORDS,
  SPOKEN_YES,
  YES_ONLY_ELSEWHERE,
  folded,
} from './strings-voice'

/**
 * What the voice agent may do in another application without asking: a press
 * that sends, submits, deletes or pays, and an Enter that could submit, wait
 * for a spoken yes. Decided here, in code, not left to the model.
 */

const escaped = (word: string): string => word.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
const UNSPACED =
  /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Thai}]/u
const whole = (word: string): RegExp =>
  new RegExp(`(^|[^\\p{L}\\p{M}])${escaped(word)}([^\\p{L}\\p{M}]|$)`, 'u')

/** part of a longer word still counts, except for a word written in plain Latin letters: "delete" is not in "undeleted" */
const within = (word: string): ((text: string) => boolean) => {
  const plain = /^[a-z ]+$/.test(word)
  const sought = folded(word)
  if (!plain) return (text) => text.includes(sought)
  const re = whole(sought)
  return (text) => re.test(text)
}
/** a word of its own only, where the script puts spaces between words: the Russian for address is not in the one for addressee */
const alone = (word: string): ((text: string) => boolean) => {
  if (UNSPACED.test(word)) return (text) => text.includes(word)
  const re = whole(word)
  return (text) => re.test(text)
}

// a missed risky word acts without asking, so those match loosely; a wrongly safe field does too, so those match strictly
const RISKY = RISKY_CONTROL_WORDS.map(within)
const SAFE = ENTER_SAFE_FIELD_WORDS.map((word) => alone(folded(word)))

export function riskyControl(label: string): boolean {
  const text = folded(label)
  return RISKY.some((has) => has(text))
}

const OVERWRITES = OVERWRITE_WORDS.map(within)

/** Replace, overwrite: on a button of a dialog it writes over an existing file, elsewhere (find and replace) it does not. */
export function overwritesFile(label: string): boolean {
  const text = folded(label)
  return OVERWRITES.some((has) => has(text))
}

/** A button of a dialog that sends, deletes or pays, or that writes over an existing file. */
export const riskyDialogButton = (label: string): boolean =>
  riskyControl(label) || overwritesFile(label)

export function enterIsSafe(role: string, label: string): boolean {
  const text = folded(label)
  return role === 'searchfield' || SAFE.some((has) => has(text))
}

/** an apostrophe or a hyphen in the middle of a yes is not heard */
const bare = (text: string): string =>
  folded(text)
    .replace(/[\p{P}]/gu, '')
    .replace(/\s+/g, ' ')
    .trim()
const YES = new Set(SPOKEN_YES.map(bare))

/** `lang`: the language the application runs in, which decides the words that are a yes only elsewhere */
export function isSpokenYes(said: string, lang = ''): boolean {
  const word = bare(said)
  return YES.has(word) && !YES_ONLY_ELSEWHERE[word]?.includes(lang.split('-')[0]!)
}

export interface YesGate {
  /** called with every command: anything but a yes drops the action that was waiting; `during` marks words said while a command runs */
  heard(said: string, during?: boolean): void
  /** the action a yes would let through now */
  waiting(): string | null
  /** true when this action may run now; otherwise it is the one now waiting for a yes */
  allows(action: string, said: string): boolean
  /** a question the screen itself put: a yes as the next command lets this action through */
  offer(action: string): void
}

export function createYesGate(lang: () => string = () => ''): YesGate {
  let waiting: string | null = null
  // what was waiting when this yes was said: a call refused under a yes is not answered by that same yes
  let asked: string | null = null
  let offered = new Set<string>()
  let answered = new Set<string>()
  return {
    heard(said, during = false) {
      const yes = isSpokenYes(said, lang())
      if (!yes) waiting = null
      if (yes && during) return
      asked = yes ? waiting : null
      // a question the model put itself is the one this yes answers
      answered = yes && !waiting ? offered : new Set()
      offered = new Set()
    },
    waiting: () => waiting,
    allows(action, said) {
      if ((asked === action || answered.has(action)) && isSpokenYes(said, lang())) {
        waiting = null
        asked = null
        answered = new Set()
        return true
      }
      waiting = action
      return false
    },
    offer(action) {
      offered.add(action)
    },
  }
}

/** Terminals are never operated: a shell there would run whatever was typed into it. */
const BLOCKED_APPS = [
  /^terminal$/i,
  /^iterm2?$/i,
  /^warp$/i,
  /^alacritty$/i,
  /^kitty$/i,
  /^hyper$/i,
  /^ghostty$/i,
  /^wezterm/i,
  /^tabby$/i,
  /windows ?terminal/i,
  /^(conhost|openconsole|mintty)(\.exe)?$/i,
  /^cmd(\.exe)?$/i,
  /^powershell/i,
  /^pwsh/i,
  /^wt(\.exe)?$/i,
]

export function blockedApp(name: string): boolean {
  return BLOCKED_APPS.some((pattern) => pattern.test(name.trim()))
}

/** by the shown name or the bundle's: a translated system shows Terminal under another name */
export function isTerminal(app: { app: string; plain?: string }): boolean {
  return blockedApp(app.app) || blockedApp(app.plain ?? '')
}

/**
 * The other application whose window lies on top of GenOffice's, by the order of the
 * windows on screen; null when GenOffice is on top. A terminal is never worked, so it
 * does not count, and neither does the voice window, which floats above everything.
 */
export function appOnTop<W extends { app: string; pid: number }>(
  windows: W[],
  ownPid: number,
  voiceWindow: (window: W) => boolean,
): string | null {
  const top = windows.find((window) => !(window.pid === ownPid && voiceWindow(window)))
  return !top || top.pid === ownPid || !top.app || isTerminal(top) ? null : top.app
}

/** A calculator has nothing to send, delete or pay for: its Delete and = keys are digits' neighbours. */
const KEYPAD_APPS = [
  /^calculator$/i,
  /^calc(\.exe)?$/i,
  /^calculatorapp(\.exe)?$/i,
  /^\u8ba1\u7b97\u5668$/,
]

export function isKeypad(app: { app: string; plain?: string } | null): boolean {
  return KEYPAD_APPS.some(
    (pattern) => pattern.test(app?.app.trim() ?? '') || pattern.test(app?.plain?.trim() ?? ''),
  )
}

const RISKY_KEYS = /(^|\+)(return|enter|delete|backspace|forwarddelete)$/

/** a key press that could send, submit or delete on its own */
export function riskyKeys(combo: string): boolean {
  return RISKY_KEYS.test(combo.toLowerCase().replace(/\s+/g, ''))
}

const SYSTEMS: Partial<Record<NodeJS.Platform, string>> = {
  darwin: 'macOS',
  win32: 'Windows',
  linux: 'Linux',
}

/** Which applications a computer has and what it calls them follow its system and display language. */
export function computerLine(platform: NodeJS.Platform, language: string): string {
  const system = SYSTEMS[platform]
  if (!system) return ''
  return `\nThis computer runs ${system}${language ? `; its display language is ${language}` : ''}. Its own applications are that system's, under the names that language gives them.`
}
