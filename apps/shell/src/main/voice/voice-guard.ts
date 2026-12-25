import {
  ASKING_BACK,
  CONSENT_FILLERS,
  ENTER_KEY_WORDS,
  ENTER_SAFE_FIELD_WORDS,
  OVERWRITE_WORDS,
  PRESS_WORDS,
  RISKY_CONTROL_KINDS,
  RISKY_CONTROL_WORDS,
  type RiskKind,
  SIGN_IN_WORDS,
  SPOKEN_KIND_WORDS,
  SPOKEN_YES,
  YES_ONLY_ELSEWHERE,
  folded,
} from './strings-voice'

/**
 * What the voice agent may do in another application without asking: a press
 * that sends, submits, deletes, pays or signs in, an Enter that could submit and
 * text for a password field wait for a spoken yes. Decided here, in code, not left to the model.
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
const RISKY = [...RISKY_CONTROL_WORDS, ...SIGN_IN_WORDS].map(within)
const SAFE = ENTER_SAFE_FIELD_WORDS.map((word) => alone(folded(word)))

export function riskyControl(label: string): boolean {
  // "Sign-in" and "Log_out" are the words of "sign in" and "log out"
  const text = folded(label).replace(/[-_\u2010\u2011]+/g, ' ')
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

/** what an action waiting for the user's answer is called: the words on what it presses, and what pressing it does */
export interface ConsentTarget {
  names: string[]
  kinds: RiskKind[]
}

const KIND_WORDS = new Map<RiskKind, readonly string[]>([
  ...(Object.entries(RISKY_CONTROL_KINDS) as Array<[RiskKind, readonly string[]]>),
  ['overwrite', OVERWRITE_WORDS],
])
const KINDS = [...KIND_WORDS].map(([kind, words]) => ({ kind, has: words.map(within) }))

/** What pressing a control with this label does, as far as its words tell. */
export function riskKinds(label: string): RiskKind[] {
  const text = folded(label)
  return KINDS.filter(({ has }) => has.some((test) => test(text))).map(({ kind }) => kind)
}

const DELETING_KEYS = /(^|\+)(delete|backspace|forwarddelete)$/

/** the keys that delete name no button, but the user may still answer "delete it" */
export const keyKinds = (combo: string): RiskKind[] =>
  DELETING_KEYS.test(combo.toLowerCase().replace(/\s+/g, '')) ? ['delete'] : []

const spaced = (text: string): string =>
  ` ${folded(text)
    .replace(/[\p{P}\p{S}]/gu, ' ')
    .replace(/\s+/g, ' ')
    .trim()} `

/** Takes every occurrence of `phrase` out of `text`: anywhere in a script written without spaces, as whole words elsewhere. */
function without(text: string, phrase: string): string {
  if (UNSPACED.test(phrase)) return text.split(phrase).join(' ')
  return text.replace(
    new RegExp(`(?<![\\p{L}\\p{M}\\p{N}])${escaped(phrase)}(?![\\p{L}\\p{M}\\p{N}])`, 'gu'),
    ' ',
  )
}

const longestFirst = (phrases: Iterable<string>): string[] =>
  [...new Set([...phrases].map((phrase) => spaced(phrase).trim()).filter(Boolean))].sort(
    (a, b) => b.length - a.length,
  )
const FILLERS = longestFirst(CONSENT_FILLERS)
const PRESSES = longestFirst(PRESS_WORDS)
const ASKS_BACK = ASKING_BACK.map((phrase) => spaced(phrase).trim())
// "send it" in so many words: a yes to sending, and to nothing else
const KIND_ONLY_YES = new Set(Object.values(SPOKEN_KIND_WORDS).flat().map(bare))
// a browser's warning is named by what is wrong ("unsafe"): saying that word is an objection, not a go-ahead
const NAMED_BY_KIND = (kind: RiskKind): boolean => kind !== 'proceed'
const QUESTION = /[?\uff1f\u00bf\u061f]/

const ENTER_KEYS = /(^|\+)(return|enter)$/

/** what the key a combination ends on is called in an answer: "press Enter" to a question about Enter */
export const keyNames = (combo: string): string[] =>
  ENTER_KEYS.test(combo.toLowerCase().replace(/\s+/g, '')) ? [...ENTER_KEY_WORDS] : []

/**
 * Whether what was said lets `target` go ahead: a yes, or the action called by its name
 * ("delete it", "click Delete"), with nothing beside them but words that change neither.
 * Whatever else is in the sentence (a "don't", another thing to do, another thing to do it to)
 * makes it no answer, and so does putting it as a question.
 */
export function spokenConsent(said: string, target: ConsentTarget, lang = ''): boolean {
  if (QUESTION.test(said)) return false
  const base = lang.split('-')[0]!
  const yes = SPOKEN_YES.filter(
    (word) => !YES_ONLY_ELSEWHERE[bare(word)]?.includes(base) && !KIND_ONLY_YES.has(bare(word)),
  )
  // however the recognizer punctuates it ("O.K.")
  if (yes.some((word) => bare(word) === bare(said))) return true
  const names = longestFirst([
    ...target.kinds
      .filter(NAMED_BY_KIND)
      .flatMap((kind) => [...(KIND_WORDS.get(kind) ?? []), ...(SPOKEN_KIND_WORDS[kind] ?? [])]),
    ...target.names,
  ])
  const yeses = longestFirst(yes)
  // a script without spaces first: a word of it taken out leaves the Latin word written right after it standing alone
  const unspacedFirst = (phrases: string[]): string[] => [
    ...phrases.filter((phrase) => UNSPACED.test(phrase)),
    ...phrases.filter((phrase) => !UNSPACED.test(phrase)),
  ]
  let rest = spaced(said)
  if (ASKS_BACK.some((phrase) => rest.includes(phrase))) return false
  let agreed = false
  let named = false
  let pressed = false
  for (const phrase of unspacedFirst(longestFirst([...names, ...yeses, ...FILLERS, ...PRESSES]))) {
    const left = without(rest, phrase)
    if (left === rest) continue
    rest = left
    if (names.includes(phrase)) named = true
    else if (yeses.includes(phrase)) agreed = true
    else if (PRESSES.includes(phrase)) pressed = true
  }
  if (rest.trim()) return false
  // "click" goes with the name of what is clicked: "click OK" is about another button
  return named || (agreed && !pressed)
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
  /** the question was put on a card and is over, however it ended: nothing waits for a yes any more */
  drop(): void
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
    drop() {
      waiting = null
      asked = null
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
export function windowOnTop<W extends { app: string; pid: number }>(
  windows: W[],
  ownPid: number,
  voiceWindow: (window: W) => boolean,
): W | null {
  const top = windows.find((window) => !(window.pid === ownPid && voiceWindow(window)))
  return !top || top.pid === ownPid || !top.app || isTerminal(top) ? null : top
}

export const appOnTop = <W extends { app: string; pid: number }>(
  windows: W[],
  ownPid: number,
  voiceWindow: (window: W) => boolean,
): string | null => windowOnTop(windows, ownPid, voiceWindow)?.app ?? null

const BROWSERS = [
  /^safari$/i,
  /^google chrome/i,
  /^chrome(\.exe)?$/i,
  /^chromium/i,
  /^microsoft edge/i,
  /^msedge(\.exe)?$/i,
  /^firefox(\.exe)?$/i,
  /^arc$/i,
  /^brave/i,
  /^opera/i,
  /^vivaldi/i,
]

export function isBrowser(app: { app: string; plain?: string }): boolean {
  return BROWSERS.some(
    (pattern) => pattern.test(app.app.trim()) || pattern.test(app.plain?.trim() ?? ''),
  )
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

export const isFinder = (app: { plain?: string } | null): boolean => app?.plain === 'Finder'

/** Enter in Finder opens a name for editing or keeps it, as long as no dialog of Finder is up: ask `onlyRenames`. */
export const enterRenames = (app: { plain?: string } | null, combo: string): boolean =>
  isFinder(app) && /^(return|enter)$/i.test(combo)

const RISKY_KEYS = /(^|\+)(return|enter|delete|backspace|forwarddelete)$/

/** a key press that could send, submit or delete on its own */
export function riskyKeys(combo: string): boolean {
  return RISKY_KEYS.test(combo.toLowerCase().replace(/\s+/g, ''))
}

const MODIFIER: Record<string, string> = {
  command: 'cmd',
  meta: 'cmd',
  win: 'cmd',
  control: 'ctrl',
  option: 'alt',
}

/** A key press that puts text where the keyboard is: a character, alone or with the keys that only change which one, or a paste. */
export function typesText(combo: string): boolean {
  // spelled as the model spells them: "Shift + _7" is pressed as shift+7
  const parts = combo
    .toLowerCase()
    .replace(/\s+/g, '')
    .split(/\+(?=.)/)
    .map((part) => part.replace(/[_-]/g, '') || part)
    .map((part) => MODIFIER[part] ?? part)
  const key = parts.pop() ?? ''
  const held = new Set(parts)
  // with Shift or Option it pastes as plain text or to match the style
  if (key === 'v' && (held.has('cmd') || held.has('ctrl'))) return true
  if (key === 'insert' && held.size === 1 && held.has('shift')) return true
  if ([...key].length !== 1 && key !== 'space') return false
  if (held.has('cmd')) return false
  // AltGr is Ctrl and Alt together
  return !held.has('ctrl') || held.has('alt')
}

const SYSTEMS: Partial<Record<NodeJS.Platform, string>> = {
  darwin: 'macOS',
  win32: 'Windows',
  linux: 'Linux',
}

/** Told before the first step, so a task that needs a missing permission does not stop halfway. */
export function missingPermissions(may: { screen: boolean; control: boolean }): string {
  const missing = [
    ...(may.control
      ? []
      : [
          'read or operate other applications (read_window and the tools that act on what it lists)',
        ]),
    ...(may.screen ? [] : ['see the whole screen (look_screen, click_point, drag_point)']),
  ]
  if (!missing.length) return ''
  const first = [...(may.control ? [] : ['read_window']), ...(may.screen ? [] : ['look_screen'])]
  return (
    `\nmacOS does not allow GenOffice to ${missing.join(', nor to ')} yet. ` +
    `When the command cannot be done without that, call ${first.join(' or ')} before any other step: it asks for the permission. Then tell the user what to turn on, and leave the rest undone. ` +
    'Everything else works as usual.'
  )
}

/** Which applications a computer has and what it calls them follow its system and display language. */
export function computerLine(platform: NodeJS.Platform, language: string): string {
  const system = SYSTEMS[platform]
  if (!system) return ''
  return `\nThis computer runs ${system}${language ? `; its display language is ${language}` : ''}. Its own applications are that system's, under the names that language gives them.`
}
