import { execFile, spawn } from 'node:child_process'
import { createInterface } from 'node:readline'
import { existsSync, statSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { enterRenames, isFinder } from './voice-guard'

/**
 * Reads and operates other applications through the desktop sidecar in
 * apps/shell/native (Swift + accessibility on macOS, UI Automation on
 * Windows; one subcommand per run, JSON on stdout).
 */

interface Bounds {
  x: number
  y: number
  w: number
  h: number
}

export interface DeskElement {
  id: number
  role: string
  bounds: Bounds
  interactive?: boolean
  title?: string
  description?: string
  value?: string
  placeholder?: string
  identifier?: string
  /** Windows: the name the application's author gave the control, the same in every display language; some applications make one up per run, so it is never what an element is found again by */
  automationId?: string
  /** the text inside a row that has no name of its own: what it is listed by, never what it is found by */
  caption?: string
  disabled?: boolean
  focused?: boolean
  selected?: boolean
  /** Windows, from a search of the whole window: scrolled out of view, where a click would land on something else */
  offscreen?: boolean
  /** Windows: a password field */
  secure?: boolean
  /** macOS: a password field of a web page is a text field with the subrole of a secure one */
  subrole?: string
}

export interface DeskTree {
  app: string
  /** the name the system language does not change; macOS only */
  plain?: string
  pid: number
  /** id: the window's own id, macOS only; 0 when the system gave none */
  window: { title: string; bounds: Bounds; id?: number }
  elements: DeskElement[]
  truncated?: boolean
  find?: string
}

type Reply = Record<string, unknown>

const mac = process.platform === 'darwin'
const FILE = mac ? 'desktop-sidecar' : process.platform === 'win32' ? 'desktop-sidecar.exe' : null
const RUN_TIMEOUT_MS = 20_000

export function desktopAvailable(): boolean {
  return FILE !== null
}

function exec(file: string, args: string[], timeout: number, asNode = false): Promise<string> {
  return new Promise((resolve, reject) =>
    execFile(
      file,
      args,
      {
        timeout,
        maxBuffer: 16 * 1024 * 1024,
        encoding: 'utf8',
        // process.execPath is Electron: without this it starts another app instead of running the script
        ...(asNode ? { env: { ...process.env, ELECTRON_RUN_AS_NODE: '1' } } : {}),
      },
      (error, stdout, stderr) => {
        // a failed command still prints its {"error": …} line
        if (stdout.trim()) resolve(stdout)
        else reject(new Error(stderr.trim() || error?.message || 'no output'))
      },
    ),
  )
}

let binary: Promise<string | null> | null = null

/** Packaged: Resources/native. Dev: next to the source, compiled when missing or older than it. */
function sidecarPath(): Promise<string | null> {
  binary ??= (async () => {
    if (!FILE) return null
    const packaged = process.resourcesPath && join(process.resourcesPath, 'native', FILE)
    if (packaged && existsSync(packaged)) return packaged
    const dir = join(dirname(fileURLToPath(import.meta.url)), '../../native')
    const built = join(dir, FILE)
    const source = join(dir, mac ? 'desktop-sidecar.swift' : 'desktop-sidecar-win.cs')
    if (!existsSync(source)) return existsSync(built) ? built : null
    if (!existsSync(built) || statSync(built).mtimeMs < statSync(source).mtimeMs) {
      if (mac) await exec('swiftc', ['-O', source, '-o', built], 300_000).catch(() => '')
      else await exec(process.execPath, [join(dir, 'build-win.mjs')], 300_000, true).catch(() => '')
    }
    return existsSync(built) ? built : null
  })()
  return binary
}

/** what the user sees happen: typing is left out, it follows a click that was already waited for */
const PACED_COMMANDS = new Set(['click', 'drag', 'scroll', 'key', 'press', 'set-value', 'rename'])
export const SLOW_MS = 900
let slowly: (() => Promise<void>) | null = null

/**
 * Slow: a wait before each action, after the overlay's pointer has shown where it lands.
 * The wait throws when the command was stopped meanwhile, so the action does not follow it.
 */
export function setSlowPace(wait: (() => Promise<void>) | null): void {
  slowly = wait
}

export async function sidecar(args: string[]): Promise<Reply> {
  const path = await sidecarPath()
  if (!path) throw new Error('operating other applications is not available on this system')
  if (slowly && PACED_COMMANDS.has(args[0] ?? '')) await slowly()
  const pointer = POINTER_COMMANDS.has(args[0] ?? '')
  if (pointer) placing += 1
  const out = await exec(path, args, RUN_TIMEOUT_MS).finally(() => {
    if (!pointer) return
    placing -= 1
    placedAt = Date.now()
  })
  let reply: Reply
  try {
    reply = JSON.parse(out.trim().split('\n').pop() ?? '') as Reply
  } catch {
    throw new Error(`the desktop helper answered with no JSON: ${out.slice(0, 200)}`)
  }
  if (reply.error === 'the screen is locked') {
    throw new Error(
      'The screen is locked: nothing in other applications can be read or operated until the user unlocks it. Do not try again in this command.',
    )
  }
  if (typeof reply.error === 'string') throw new Error(reply.error)
  return reply
}

/**
 * Windows flags what SendInput sends as injected, but a pointer the helper places with SetCursorPos
 * may arrive unflagged: while a command of ours moves the pointer, and just after, a move is ours.
 */
const POINTER_COMMANDS = new Set(['click', 'move', 'drag', 'scroll'])
const POINTER_SETTLE_MS = 150
let placing = 0
let placedAt = 0
const placingPointer = (): boolean =>
  !mac && (placing > 0 || Date.now() - placedAt < POINTER_SETTLE_MS)

/**
 * The user's own mouse and keyboard, reported while this runs: the helper's events are left out.
 * Without the helper, or without leave to watch, nothing is reported and the command acts as before.
 */
export function watchInput(onInput: (kind: 'key' | 'mouse') => void): () => void {
  let stopped = false
  let end = (): void => {}
  void sidecarPath().then((path) => {
    if (!path || stopped) return
    const child = spawn(path, ['watch-input'], { stdio: ['pipe', 'pipe', 'ignore'] })
    child.on('error', () => {})
    // a helper that has already gone answers the closing of its stdin with an error
    child.stdin.on('error', () => {})
    createInterface({ input: child.stdout }).on('line', (line) => {
      const kind = /"input":"(key|mouse)"/.exec(line)?.[1]
      if (!kind || stopped) return
      if (kind === 'mouse' && placingPointer()) return
      onInput(kind as 'key' | 'mouse')
    })
    // closing its stdin ends it; the kill is for a helper that does not notice
    end = () => {
      child.stdin.end()
      child.kill()
    }
  })
  return () => {
    stopped = true
    end()
  }
}

export const needsAccessibility = (error: unknown): boolean =>
  error instanceof Error && error.message.startsWith('accessibility permission missing')

let askedAccessibility = false

/** Shows the system prompt that lists GenOffice under Accessibility, once a run: a grant left by a differently signed build never passes, and the prompt would return on every read. */
export async function requestAccessibility(): Promise<void> {
  if (!mac || askedAccessibility) return
  askedAccessibility = true
  await sidecar(['request-access', 'accessibility']).catch(() => undefined)
}

/** Whether a helper started now may see the screen: GenOffice itself keeps the answer it got at launch. */
export async function screenAllowedNow(): Promise<boolean> {
  const reply = await sidecar(['perms']).catch(() => null)
  return (reply as { screenRecording?: unknown } | null)?.screenRecording === true
}

let mayControl = false

/** Whether other applications may be read and operated; asked again until they may. True when it cannot be told. */
export async function accessibilityAllowed(): Promise<boolean> {
  if (!mac || mayControl) return true
  const reply = await sidecar(['perms']).catch(() => null)
  const allowed = (reply as { accessibility?: unknown } | null)?.accessibility
  mayControl = allowed === true
  return allowed !== false
}

interface DeskWindow {
  id?: number
  pid: number
  app: string
  /** the bundle's name, which a translated system does not change (macOS) */
  plain?: string
  title: string
  bounds: Bounds
}

/** GenOffice's own windows on screen, front first: its dialogs are among them, which Electron does not list. */
export async function ownWindows(ownPid: number): Promise<Array<{ id: number; bounds: Bounds }>> {
  // its own print panel is a window of the modal panel level, which the plain list leaves out
  const reply = await sidecar(
    process.platform === 'darwin' ? ['windows', '--panels', '1'] : ['windows'],
  )
  return ((reply.windows ?? []) as DeskWindow[])
    .filter((w) => w.pid === ownPid)
    .map((w) => ({ id: Number(w.id), bounds: w.bounds }))
}

/**
 * A translated system shows an application under a name its process does not carry (Camera is
 * WindowsCamera, titled by the display language), so the title stands in where no process matches.
 */
export function windowNamed<T extends { app: string; title?: string }>(
  windows: T[],
  name: string,
): T | undefined {
  const want = name.trim().toLowerCase()
  if (!want) return undefined
  const title = (w: T): string => (w.title ?? '').toLowerCase()
  return (
    windows.find((w) => w.app.toLowerCase() === want) ??
    windows.find((w) => w.app.toLowerCase().includes(want)) ??
    windows.find((w) => title(w) === want) ??
    windows.find(
      (w) =>
        /\s[-\u2013\u2014]\s$/.test(title(w).slice(0, -want.length)) && title(w).endsWith(want),
    )
  )
}

/** The front window that is not ours, or the front window of the application named. */
async function outsideWindow(app: string | undefined, ownPid: number): Promise<DeskWindow> {
  const reply = await sidecar(['windows'])
  const windows = ((reply.windows ?? []) as DeskWindow[]).filter((w) => w.pid !== ownPid)
  if (!app) {
    const front = windows[0]
    if (!front) throw new Error('no other application has a window open')
    return front
  }
  const found = windowNamed(windows, app)
  if (found) return found
  const names = [...new Set(windows.map((w) => w.app))].join(', ')
  throw new Error(`no window of "${app}" is open. Open now: ${names || 'nothing'}`)
}

/** The application whose window a click at this screen point lands in; null over the desktop. */
export interface DeskApp {
  app: string
  pid: number
  plain: string
  /** Which window of the application it is: its frame in screen points (macOS), its handle (Windows). */
  frame?: { x: number; y: number; w: number; h: number }
  handle?: string
}

export async function appAt(x: number, y: number): Promise<DeskApp | null> {
  const reply = await sidecar([
    'window-at',
    '--x',
    String(Math.round(x)),
    '--y',
    String(Math.round(y)),
  ])
  return reply.window === true
    ? {
        app: String(reply.app ?? ''),
        pid: Number(reply.pid),
        plain: String(reply.plain ?? ''),
        ...(reply.frame ? { frame: reply.frame as DeskApp['frame'] } : {}),
        ...(typeof reply.handle === 'string' ? { handle: reply.handle } : {}),
      }
    : null
}

/** The application the keyboard goes to now. */
export async function frontApp(): Promise<DeskApp> {
  const reply = await sidecar(['windows'])
  return {
    app: String(reply.frontApp ?? ''),
    pid: Number(reply.frontPid),
    plain: String(reply.frontPlain ?? ''),
  }
}

/** The real pointer at a screen point: for windows that expose no controls. */
const HELD: Record<string, string> = {
  shift: 'shift',
  cmd: 'cmd',
  command: 'cmd',
  meta: 'cmd',
  ctrl: 'ctrl',
  control: 'ctrl',
  alt: 'alt',
  option: 'alt',
}

/** The keys held during a click or a drag ("shift", "cmd+shift"), as the sidecar takes them. */
export function heldKeys(value: unknown): string {
  const parts = (typeof value === 'string' ? value : '')
    .toLowerCase()
    .split(/[+,\s]+/)
    .filter(Boolean)
  const keys = parts.map((part) => HELD[part])
  if (keys.some((key) => !key))
    throw new Error('hold takes shift, cmd, ctrl and alt, joined with +.')
  return [...new Set(keys)].join(',')
}

export type ClickWay = 'left' | 'right' | 'hover' | 'double' | 'middle' | 'triple'

const clickArgs = (way: ClickWay, held: string): string[] => {
  if (!mac && (way === 'middle' || way === 'triple' || held))
    throw new Error(
      'A middle click, a triple click and a click with a key held are not available on Windows yet.',
    )
  return [
    ...(way === 'right' ? ['--button', 'right'] : way === 'middle' ? ['--button', 'middle'] : []),
    ...(way === 'double' ? ['--double'] : way === 'triple' ? ['--clicks', '3'] : []),
    ...(held ? ['--modifiers', held] : []),
  ]
}

export async function clickAt(
  x: number,
  y: number,
  double: boolean,
  way: ClickWay = 'left',
  held = '',
): Promise<void> {
  const at = ['--x', String(Math.round(x)), '--y', String(Math.round(y))]
  if (way === 'hover') await sidecar(['move', ...at])
  else
    await sidecar(['click', ...at, ...clickArgs(double && way === 'left' ? 'double' : way, held)])
}

const dragArgs = (from: { x: number; y: number }, to: { x: number; y: number }): string[] => [
  'drag',
  '--from-x',
  String(Math.round(from.x)),
  '--from-y',
  String(Math.round(from.y)),
  '--to-x',
  String(Math.round(to.x)),
  '--to-y',
  String(Math.round(to.y)),
]

/** The real pointer, pressed at one screen point and let go at another. */
export async function dragAt(
  from: { x: number; y: number },
  to: { x: number; y: number },
  held = '',
): Promise<void> {
  if (held && !mac) throw new Error('A drag with a key held is not available on Windows yet.')
  await sidecar([...dragArgs(from, to), ...(held ? ['--modifiers', held] : [])])
}

/** The real keyboard, into whatever has the focus. */
export async function typeAtFocus(
  text: string,
  enter: boolean,
  hold: () => Promise<void>,
  // a system dialog takes a key event per character as keys, and closes on some of them
  asText = false,
): Promise<void> {
  const each = process.platform === 'darwin' && !asText ? ['--each', 'true'] : []
  // in short pieces, so a stop or a change of focus takes effect between them
  const chars = [...text]
  for (let i = 0; i < chars.length; i += 40) {
    await hold()
    await sidecar(['type', '--text', chars.slice(i, i + 40).join(''), ...each])
  }
  if (enter) await hold()
  if (enter) await sidecar(['key', '--combo', 'return'])
}

/** The windows on screen, front first, each as what tells it from the others; empty when they cannot be listed. */
export async function windowOrder(): Promise<DeskApp[]> {
  if (!desktopAvailable()) return []
  const reply = await sidecar(['windows']).catch(() => null)
  return ((reply?.windows ?? []) as DeskWindow[]).map((w) => ({
    app: w.app,
    pid: w.pid,
    plain: w.plain ?? '',
    ...(mac
      ? { frame: { x: w.bounds.x, y: w.bounds.y, w: w.bounds.w, h: w.bounds.h } }
      : { handle: String(w.id ?? '') }),
  }))
}

const ROW_ROLES = new Set(['AXRow', 'AXCell'])

/** the window read last: its numbered elements are what the actions refer to */
let last: DeskTree | null = null
let lastSearched = false

export async function readTree(options: {
  app?: string
  find?: string
  ownPid: number
}): Promise<DeskTree> {
  const window = await outsideWindow(options.app, options.ownPid)
  last = listedTree((await sidecar(walkArgs(window.pid, options.find))) as unknown as DeskTree)
  lastSearched = Boolean(options.find)
  return last
}

const LIST_MAX = 400
const WALK_MAX = 2000

const walkArgs = (pid: number, find?: string): string[] =>
  find
    ? ['ax-tree', '--pid', String(pid), '--max', '250', '--find', find]
    : ['ax-tree', '--pid', String(pid), '--max', String(WALK_MAX)]

const onScreen = (bounds: Bounds, window: Bounds): boolean =>
  bounds.x < window.x + window.w &&
  bounds.x + bounds.w > window.x &&
  bounds.y < window.y + window.h &&
  bounds.y + bounds.h > window.y

const inside = (inner: Bounds, outer: Bounds): boolean =>
  inner.x >= outer.x &&
  inner.y >= outer.y &&
  inner.x + inner.w <= outer.x + outer.w &&
  inner.y + inner.h <= outer.y + outer.h

const CAPTION_MAX = 80

/**
 * A sidebar or list row has no name: what it says is a text inside it, which
 * cannot be pressed. The row takes that text as its caption and the text is
 * not listed again. A row holding a whole line of table cells stays as it was.
 */
function captioned(elements: DeskElement[]): DeskElement[] {
  const texts = elements.filter((element) => element.role === 'AXStaticText' && labelOf(element))
  const taken = new Set<DeskElement>()
  const captions = new Map<DeskElement, string>()
  for (const row of elements) {
    if (row.role !== 'AXRow' || labelOf(row)) continue
    const held = texts.filter((text) => !taken.has(text) && inside(text.bounds, row.bounds))
    const caption = held.map(labelOf).join(' ')
    if (!held.length || held.length > 3 || caption.length > CAPTION_MAX) continue
    captions.set(row, caption)
    for (const text of held) taken.add(text)
  }
  if (!captions.size) return elements
  return elements
    .filter((element) => !taken.has(element))
    .map((element) =>
      captions.has(element) ? { ...element, caption: captions.get(element)! } : element,
    )
}

/**
 * What of a window is listed: a long page has more than fits, and what is on
 * the screen goes first so that scrolling brings the rest into the list.
 */
export function listedTree(tree: DeskTree, max = LIST_MAX): DeskTree {
  const named = captioned(tree.elements ?? []).filter(
    (element) => labelOf(element) || !ROW_ROLES.has(element.role),
  )
  let kept = named
  if (named.length > max) {
    const shown = named.filter((element) => onScreen(element.bounds, tree.window.bounds))
    const keep = new Set(shown.slice(0, max))
    for (const element of named) {
      if (keep.size >= max) break
      keep.add(element)
    }
    kept = named.filter((element) => keep.has(element))
  }
  return {
    ...tree,
    elements: kept.map((element, index) => ({ ...element, id: index + 1 })),
    truncated: Boolean(tree.truncated) || named.length > max,
  }
}

/** Where the window read last is on the screen, in the sidecar's units. */
export function lastWindowBounds(): Bounds | null {
  return last?.window?.bounds ?? null
}

/** the window read last, unless only what matched a search was read */
export const lastTree = (): DeskTree | null => (lastSearched ? null : last)

export function lastApp(): DeskApp | null {
  return last ? { app: last.app, pid: last.pid, plain: last.plain ?? '' } : null
}

export function labelOf(element: DeskElement): string {
  return (
    element.title ||
    element.description ||
    element.placeholder ||
    element.value ||
    element.caption ||
    ''
  )
}

/** The listed button, checkbox or link of that application's window at a screen point, if one is there. */
export function controlAt(pid: number, x: number, y: number): number | null {
  if (last?.pid !== pid) return null
  const hit = last.elements.find(
    ({ role, bounds, disabled, offscreen }) =>
      !disabled &&
      !offscreen &&
      /button|checkbox|link/i.test(role) &&
      x >= bounds.x &&
      x <= bounds.x + bounds.w &&
      y >= bounds.y &&
      y <= bounds.y + bounds.h,
  )
  return hit?.id ?? null
}

/** the window of that application as it is now, read apart from the list the model works from: that one may be a search or cut short */
async function elementsNow(pid: number): Promise<DeskElement[]> {
  const tree = await sidecar(walkArgs(pid)).catch(() => null)
  return (tree as unknown as DeskTree | null)?.elements ?? []
}

const NAME_MAX = 60
/** what an element is called, not what it holds: a text area full of words is not named by them */
const nameOf = (element: DeskElement): string =>
  element.title ||
  element.description ||
  element.caption ||
  (/text$/i.test(element.role) && (element.value?.length ?? 0) <= NAME_MAX ? element.value : '') ||
  ''

/** What the application itself calls the thing at a screen point: the smallest named element there, '' when it exposes none. */
export async function labelAt(pid: number, x: number, y: number): Promise<string> {
  const there = (await elementsNow(pid))
    .filter(
      ({ bounds }) =>
        x >= bounds.x && x <= bounds.x + bounds.w && y >= bounds.y && y <= bounds.y + bounds.h,
    )
    .filter(nameOf)
    .sort((a, b) => a.bounds.w * a.bounds.h - b.bounds.w * b.bounds.h)
  return there[0] ? nameOf(there[0]) : ''
}

export const isSecureField = (element: DeskElement): boolean =>
  element.secure === true ||
  element.role === 'AXSecureTextField' ||
  element.subrole === 'AXSecureTextField'

export async function secureAt(pid: number, x: number, y: number): Promise<boolean> {
  return (await elementsNow(pid)).some(
    (element) =>
      isSecureField(element) &&
      x >= element.bounds.x &&
      x <= element.bounds.x + element.bounds.w &&
      y >= element.bounds.y &&
      y <= element.bounds.y + element.bounds.h,
  )
}

export async function secureFocused(pid: number): Promise<boolean> {
  return (await elementsNow(pid)).some((element) => element.focused && isSecureField(element))
}

/** The label of the button, checkbox or link the keyboard is on, which Space presses: '' when it is on none. */
export async function focusedButton(pid: number): Promise<string> {
  const focused = (await elementsNow(pid)).find(
    ({ focused, role }) => focused && /button|checkbox|link|menuitem/i.test(role),
  )
  return focused ? nameOf(focused) : ''
}

export function listed(id: number): { tree: DeskTree; element: DeskElement } {
  const element = last?.elements.find((entry) => entry.id === id)
  if (!last || !element) throw new Error('no such control: read the window first')
  if (element.disabled) throw new Error('that control is disabled now')
  return { tree: last, element }
}

const CHANGED = 'the window has changed since it was read: read it again and use the new numbers'
const changed = (error: unknown): boolean =>
  error instanceof Error && /^(stale|gone|ambiguous):/.test(error.message)

const handle = (tree: DeskTree, element: DeskElement): string[] => [
  '--pid',
  String(tree.pid),
  '--role',
  element.role,
  '--x',
  String(element.bounds.x),
  '--y',
  String(element.bounds.y),
  '--w',
  String(element.bounds.w),
  '--h',
  String(element.bounds.h),
  ...(tree.window.id ? ['--win-id', String(tree.window.id)] : []),
  ...(element.title ? ['--title', element.title] : []),
  ...(element.identifier ? ['--identifier', element.identifier] : []),
]

/** macOS posts events to the application itself, so the user keeps the pointer and the focus */
const toApp = (tree: DeskTree): string[] => (mac ? ['--target-pid', String(tree.pid)] : [])

const middle = (bounds: Bounds): string[] => [
  '--x',
  String(Math.round(bounds.x + bounds.w / 2)),
  '--y',
  String(Math.round(bounds.y + bounds.h / 2)),
]

/** Windows delivers input to the window in front: the application that was read has to be the one there. */
async function inFront(tree: { app: string; pid: number }, always = false): Promise<void> {
  if (mac && !always) return
  const front = async (): Promise<boolean> => (await sidecar(['windows'])).frontPid === tree.pid
  if (await front()) return
  await sidecar(['focus', '--pid', String(tree.pid)])
  if (!(await front())) {
    throw new Error(`${tree.app} could not be brought to the front, so nothing was sent`)
  }
}

/** Puts an application back in front, whichever system this is. */
export const bringForward = (app: { app: string; pid: number }): Promise<void> => inFront(app, true)

/** A click lands on the screen: a control scrolled out of view has nothing there to hit. */
export function inView(element: DeskElement): void {
  if (!element.offscreen) return
  throw new Error(
    'that control is scrolled out of view: scroll the window until it shows, read it again, then use its new number',
  )
}

async function clickElement(tree: DeskTree, element: DeskElement): Promise<void> {
  inView(element)
  await inFront(tree)
  await sidecar(['click', ...middle(element.bounds), ...toApp(tree)])
}

/** A real click lands on whatever is at the point: the control must still be where it was listed. */
async function stillThere(tree: DeskTree, element: DeskElement): Promise<void> {
  // read the way the list was, or a control only a search reaches would look gone
  const now = (await sidecar(walkArgs(tree.pid, tree.find))) as unknown as DeskTree
  // a row is known by the text inside it: another row in the same place is not the same row
  const same = captioned(now.elements ?? []).some(
    (entry) =>
      entry.role === element.role &&
      entry.title === element.title &&
      entry.description === element.description &&
      entry.identifier === element.identifier &&
      entry.caption === element.caption &&
      entry.bounds.x === element.bounds.x &&
      entry.bounds.y === element.bounds.y &&
      entry.bounds.w === element.bounds.w &&
      entry.bounds.h === element.bounds.h,
  )
  if (!same) throw new Error(CHANGED)
}

/** The accessibility press where the platform has one, a click on the control otherwise. */
export async function pressElement(id: number, pointer = false, later = false): Promise<void> {
  const { tree, element } = listed(id)
  // after an earlier press of the same call the control has to be where the list had it
  if (later && !pointer) await stillThere(tree, element)
  if (pointer) {
    inView(element)
    // the real pointer, on the application brought forward: some controls answer nothing else
    await inFront(tree, true)
    await stillThere(tree, element)
    await sidecar(['click', ...middle(element.bounds)])
    return
  }
  if (!mac) return clickElement(tree, element)
  try {
    await sidecar(['press', ...handle(tree, element)])
  } catch (error) {
    if (changed(error)) throw new Error(CHANGED, { cause: error })
    // a click posted to the application is dropped where there is no press (a file in a folder window)
    await pressElement(id, true)
  }
}

export type PointerWay = ClickWay

/** The real pointer on a listed control, other than a plain click: its context menu, a double click, or resting on it. */
export async function pointElement(id: number, way: PointerWay, held = ''): Promise<void> {
  const { tree, element } = listed(id)
  inView(element)
  await inFront(tree, true)
  await stillThere(tree, element)
  const at = middle(element.bounds)
  if (way === 'hover') await sidecar(['move', ...at])
  else await sidecar(['click', ...at, ...clickArgs(way, held)])
}

const centre = (bounds: Bounds): { x: number; y: number } => ({
  x: bounds.x + bounds.w / 2,
  y: bounds.y + bounds.h / 2,
})

/** Drags a listed control onto another of the same list, or by a distance on the screen. */
export async function dragElement(
  id: number,
  to: { id: number } | { dx: number; dy: number },
  held = '',
): Promise<void> {
  if (held && !mac) throw new Error('A drag with a key held is not available on Windows yet.')
  const { tree, element } = listed(id)
  inView(element)
  const from = centre(element.bounds)
  let end: { x: number; y: number }
  if ('id' in to) {
    const onto = listed(to.id)
    if (onto.tree !== tree) throw new Error(CHANGED)
    inView(onto.element)
    end = centre(onto.element.bounds)
  } else {
    end = { x: from.x + to.dx, y: from.y + to.dy }
  }
  await inFront(tree, true)
  await stillThere(tree, element)
  await sidecar([...dragArgs(from, end), ...(held ? ['--modifiers', held] : [])])
}

/** Moves or resizes the window read last, in screen points; returns where it is afterwards. */
export async function moveWindow(frame: {
  x?: number
  y?: number
  width?: number
  height?: number
}): Promise<Bounds> {
  const tree = target()
  if (!mac) throw new Error('not available on Windows yet: drag the window by its title bar')
  const now = tree.window.bounds
  const moved = frame.x !== undefined || frame.y !== undefined
  const sized = frame.width !== undefined || frame.height !== undefined
  const reply = await sidecar([
    'window-frame',
    '--pid',
    String(tree.pid),
    ...(tree.window.id ? ['--win-id', String(tree.window.id)] : []),
    ...(moved ? ['--x', String(frame.x ?? now.x), '--y', String(frame.y ?? now.y)] : []),
    ...(sized ? ['--w', String(frame.width ?? now.w), '--h', String(frame.height ?? now.h)] : []),
  ])
  return reply.bounds as Bounds
}

/** Sets what a control holds through accessibility: a slider's or a stepper's number, a field's text. */
export async function setElement(id: number, value: string): Promise<string> {
  const { tree, element } = listed(id)
  if (!mac) throw new Error('not available on this system: drag the control, or type into it')
  // typing into it asks the user first
  if (isSecureField(element)) throw new Error('That is a password field: type_in_control it.')
  try {
    const reply = await sidecar(['set-value', ...handle(tree, element), '--text', value])
    return typeof reply.value === 'string' ? reply.value : value
  } catch (error) {
    if (changed(error)) throw new Error(CHANGED, { cause: error })
    throw error
  }
}

export async function typeInElement(
  id: number,
  text: string,
  options: { enter: boolean; append: boolean },
): Promise<void> {
  const { tree, element } = listed(id)
  if (mac && isFinder(tree) && element.role === 'AXTextField') {
    const reply = await sidecar([
      'rename',
      ...handle(tree, element),
      '--text',
      text,
      ...(options.append ? ['--append'] : []),
      ...(options.enter ? ['--enter'] : []),
      ...toApp(tree),
    ]).catch((error: unknown) => {
      throw changed(error) ? new Error(CHANGED, { cause: error }) : error
    })
    if (reply.dialog === true) throw new Error(`Not renamed yet. ${await appDialog('', tree.pid)}`)
    if (reply.name === true) return
  }
  const set = async (): Promise<boolean> => {
    if (!mac || options.append) return false
    try {
      await sidecar(['set-value', ...handle(tree, element), '--text', text])
      return true
    } catch (error) {
      if (changed(error)) throw new Error(CHANGED, { cause: error })
      return false
    }
  }
  if (!(await set())) {
    await clickElement(tree, element)
    await inFront(tree)
    if (!options.append) {
      await sidecar(['key', '--combo', mac ? 'cmd+a' : 'ctrl+a', ...toApp(tree)])
    } else if (mac) {
      // the click leaves the caret where it fell; an element that will not place it is typed into as it is
      await sidecar(['caret-end', ...handle(tree, element)]).catch(() => {})
    }
    await sidecar(['type', '--text', text, ...toApp(tree)])
  }
  if (options.enter) {
    await inFront(tree)
    await sidecar(['key', '--combo', 'return', ...toApp(tree)])
  }
}

function target(): DeskTree {
  if (!last) throw new Error('read the window first')
  return last
}

/** every listed element: the top of the list is the application's own bars, which a scroll leaves where they are */
const where = (tree: DeskTree): string =>
  tree.elements.map((e) => `${e.role}${e.bounds.x},${e.bounds.y}${labelOf(e)}`).join('|')

/**
 * The window as it is now, not as it was listed: what changed since then is
 * not the scroll's doing. The list the model holds numbers from stays as it is.
 */
const peek = async (pid: number): Promise<DeskTree> =>
  listedTree((await sidecar(walkArgs(pid))) as unknown as DeskTree)

/** which way of scrolling an application answered to last time, so the ones it ignores are not tried again */
const scrollWay = new Map<string, number>()

/**
 * Scrolls one screenful, by whichever way this application answers to, and
 * returns the window once it has come to rest; `moved` is false at the end of
 * the page.
 */
export type ScrollWay = 'down' | 'up' | 'left' | 'right'

export async function scrollWindow(
  direction: ScrollWay,
  pages: number,
  ownPid: number,
): Promise<{ tree: DeskTree | null; moved: boolean }> {
  const tree = target()
  const at = middle(tree.window.bounds)
  const down = direction === 'down'
  const sideways = direction === 'left' || direction === 'right'
  const by = 600 * pages * (direction === 'up' || direction === 'left' ? -1 : 1)
  const dx = String(sideways ? by : 0)
  const dy = String(sideways ? 0 : by)
  const pause = (ms: number): Promise<void> => new Promise((resolve) => setTimeout(resolve, ms))
  const read = (): Promise<DeskTree> => readTree({ app: tree.app, ownPid })
  if (!mac) {
    await inFront(tree)
    const before = where(await peek(tree.pid))
    await sidecar(['scroll', '--dx', dx, '--dy', dy, ...at])
    await pause(500)
    const now = await read().catch(() => null)
    return { tree: now, moved: !now || where(now) !== before }
  }
  const paged = async (): Promise<void> => {
    for (let page = 0; page < pages; page++)
      await sidecar(['key', '--combo', down ? 'pagedown' : 'pageup', ...toApp(tree)])
  }
  const ways = [
    () => sidecar(['scroll', '--dx', dx, '--dy', dy, ...at, ...toApp(tree)]),
    // the page keys only go up and down
    ...(sideways ? [] : [paged]),
    // the wheel itself: goes to whatever window is under that point
    () => sidecar(['scroll', '--dx', dx, '--dy', dy, ...at]),
  ]
  const key = `${tree.plain || tree.app}${sideways ? ' sideways' : ''}`
  const first = scrollWay.get(key) ?? 0
  const before = where(await peek(tree.pid))
  let now: DeskTree | null = tree
  for (const way of [first, ...ways.keys()].filter((n, i, all) => all.indexOf(n) === i)) {
    await ways[way]!()
    await pause(300)
    // a window that cannot be read now has been scrolled all the same: no other way is sent after it
    now = await read().catch(() => null)
    if (!now) return { tree: null, moved: true }
    if (where(now) === before) continue
    scrollWay.set(key, way)
    // a smooth scroll is still moving at the first look
    await pause(300)
    return { tree: await read().catch(() => null), moved: true }
  }
  return { tree: now, moved: false }
}

const KEY_NAMES: Record<string, string> = {
  pgdn: 'pagedown',
  pgup: 'pageup',
  arrowdown: 'down',
  arrowup: 'up',
  arrowleft: 'left',
  arrowright: 'right',
  del: 'forwarddelete',
  command: 'cmd',
  control: 'ctrl',
  option: 'alt',
}

/** "Page_Down", "Cmd + Shift + T": the spellings a model produces, as the sidecar names them */
export function keyCombo(keys: string): string {
  return keys
    .toLowerCase()
    .split('+')
    .map((part) => part.replace(/[\s_-]/g, ''))
    .map((part) => KEY_NAMES[part] ?? part)
    .join('+')
}

/** Keys and menus of Finder act on the folder window in front: it has to be the one that was read. */
async function sameFolder(tree: DeskTree): Promise<void> {
  if (!mac || !isFinder(tree) || !tree.window.id) return
  const now = (await sidecar(['ax-tree', '--pid', String(tree.pid), '--max', '1']).catch(
    () => null,
  )) as unknown as DeskTree | null
  if (now?.window.id !== tree.window.id) {
    throw new Error(
      'Not done: another Finder window is in front of the one that was read. Read the window again and check it is the right folder.',
    )
  }
}

export async function pressKeys(combo: string, system = false): Promise<void> {
  // a shortcut the system answers goes to the keyboard itself, not to one application
  if (system) {
    await sidecar(['key', '--combo', keyCombo(combo)])
    return
  }
  try {
    // an application in the background ignores the shortcuts of its menus: Save stays disabled there
    await inFront(target(), mac && /(^|\+)cmd(\+|$)/.test(keyCombo(combo)))
    await sameFolder(target())
    await sidecar(['key', '--combo', keyCombo(combo), ...toApp(target())])
  } catch (error) {
    if (error instanceof Error && /not a running application/.test(error.message)) {
      throw new Error(
        'the application read last is no longer running: read_window the one the keys are for',
        { cause: error },
      )
    }
    throw error
  }
}

/** A shortcut for an application that was not read: the one whose window is on top. */
export async function pressKeysIn(app: { app: string; pid: number }, combo: string): Promise<void> {
  await inFront(app, true)
  await sidecar([
    'key',
    '--combo',
    keyCombo(combo),
    ...(mac ? ['--target-pid', String(app.pid)] : []),
  ])
}

const macOnly = (): void => {
  if (!mac) throw new Error('this is only available on macOS for now')
}

interface MenuEntry {
  title?: string
  submenu?: boolean
  disabled?: boolean
  checked?: boolean
}

/** The item a menu path would choose, as the application names it; null when the path only lists. */
export async function menuTarget(path: string): Promise<string | null> {
  macOnly()
  const reply = await sidecar(['menu', '--pid', String(target().pid), '--path', path, '--resolve'])
  return typeof reply.would === 'string' ? reply.would : null
}

/** Lists the menu bar or one menu, or picks the item the path ends at. */
export async function appMenu(path: string): Promise<string> {
  macOnly()
  const tree = target()
  // in the background its items are listed as disabled, and choosing one does nothing
  await inFront(tree, true)
  if (path) await sameFolder(tree)
  const reply = await sidecar([
    'menu',
    '--pid',
    String(tree.pid),
    ...(path ? ['--path', path] : []),
  ])
  if (reply.pressed) return `Chose ${String(reply.pressed)}.`
  const rows = ((reply.items ?? []) as MenuEntry[]).map((item) => {
    const flags = [
      item.submenu ? 'has a submenu' : '',
      item.disabled ? 'disabled' : '',
      item.checked ? 'checked' : '',
    ].filter(Boolean)
    return `- ${item.title ?? ''}${flags.length ? ` (${flags.join(', ')})` : ''}`
  })
  const head = typeof reply.path === 'string' && reply.path ? `Menu ${reply.path}:` : 'Menu bar:'
  return `${head}\n${rows.join('\n')}`
}

interface DialogReply {
  dialog?: boolean
  pressed?: string
  title?: string
  text?: string
  buttons?: string[]
  fields?: Array<{ role?: string; title?: string; value?: string; placeholder?: string }>
}

/** The button a name would press, as the dialog labels it. */
export async function dialogTarget(button: string, pid = target().pid): Promise<string> {
  macOnly()
  const reply = await sidecar(['dialog', '--pid', String(pid), '--button', button, '--resolve'])
  if (typeof reply.would !== 'string') throw new Error('No dialog is open.')
  return reply.would
}

/** Reads the dialog or sheet in front, or presses one of its buttons. */
function describeDialog(reply: DialogReply): string {
  const fields = (reply.fields ?? []).map((field) =>
    [
      '-',
      plainRole(field.role ?? ''),
      ...[field.title, field.value, field.placeholder].filter(Boolean).map((v) => quoted(v!)),
    ].join(' '),
  )
  return [
    `Dialog "${reply.title ?? ''}"`,
    reply.text ?? '',
    ...fields,
    `Buttons: ${(reply.buttons ?? []).join(' / ')}`,
  ]
    .filter(Boolean)
    .join('\n')
}

/** Whether that application has a dialog, a sheet or an alert open. */
export async function dialogOpen(pid: number): Promise<boolean> {
  if (!mac) return false
  const reply = (await sidecar(['dialog', '--pid', String(pid)]).catch(
    () => null,
  )) as DialogReply | null
  return reply?.dialog === true
}

/** A shortcut pressed without the model needs a window that was read: no dialog up, and for a paste the keyboard in a field that is not a password's. */
export function takesShortcut(
  dialog: { dialog?: boolean } | null,
  elements: DeskElement[] | null,
  paste: boolean,
): boolean {
  if (dialog?.dialog !== false) return false
  if (!paste) return true
  const focused = elements?.filter((element) => element.focused) ?? []
  return focused.length > 0 && !focused.some(isSecureField)
}

export async function shortcutClear(pid: number, paste: boolean): Promise<boolean> {
  const dialog = (await sidecar(['dialog', '--pid', String(pid)]).catch(
    () => null,
  )) as DialogReply | null
  if (!paste || !takesShortcut(dialog, null, false)) return takesShortcut(dialog, null, false)
  const tree = (await sidecar(walkArgs(pid)).catch(() => null)) as unknown as DeskTree | null
  return takesShortcut(dialog, tree?.elements ?? null, true)
}

/** whether Enter there only renames; a Finder that cannot be read may have a dialog up */
export async function onlyRenames(
  app: { plain?: string; pid: number } | null,
  combo: string,
): Promise<boolean> {
  if (!mac || !app || !enterRenames(app, combo)) return false
  const reply = (await sidecar(['dialog', '--pid', String(app.pid)]).catch(
    () => null,
  )) as DialogReply | null
  return reply?.dialog === false
}

const RAISED = /^Pressing ".*" brought up this[^\n]*\n[\s\S]*\nButtons: (.*)$/

/** the buttons of the dialog a press brought up, when that is what `appDialog` answered */
export function raisedButtons(answer: string): string[] {
  return RAISED.exec(answer)?.[1]?.split(' / ') ?? []
}

export async function appDialog(button: string, pid = target().pid): Promise<string> {
  macOnly()
  const read = (): Promise<DialogReply> =>
    sidecar(['dialog', '--pid', String(pid)]) as Promise<DialogReply>
  if (!button) {
    const reply = await read()
    return reply.dialog === true ? describeDialog(reply) : 'No dialog is open.'
  }
  const before = await read().catch(() => null)
  try {
    const reply = (await sidecar([
      'dialog',
      '--pid',
      String(pid),
      '--button',
      button,
    ])) as DialogReply
    if (reply.pressed) return `Pressed "${reply.pressed}".`
    return reply.dialog === true ? describeDialog(reply) : 'No dialog is open.'
  } catch (error) {
    // a press that brings up an alert of its own (replace the file?) never comes back as done
    const now = await read().catch(() => null)
    if (now?.dialog !== true || !before || describeDialog(now) === describeDialog(before))
      throw error
    return `Pressing "${button}" brought up this, and nothing is done until it is answered:\n${describeDialog(now)}`
  }
}

export interface DeskText {
  app: string
  window: { title: string }
  text: string
  offset: number
  total: number
  cut?: boolean
}

export const TEXT_PAGE = 6000

/** The text of a window from top to bottom, scrolled-out parts included. */
export async function readText(options: {
  app?: string
  ownPid: number
  offset?: number
  limit?: number
}): Promise<DeskText> {
  const window = await outsideWindow(options.app, options.ownPid)
  const text = (await sidecar([
    'ax-text',
    '--pid',
    String(window.pid),
    '--offset',
    String(options.offset ?? 0),
    '--limit',
    String(options.limit ?? TEXT_PAGE),
  ])) as unknown as DeskText
  return text
}

/** One page of a window's text, with where it stands in the whole. */
export function describeText(text: DeskText, size = TEXT_PAGE): string {
  const head = `Text of the window "${text.window.title}" of ${text.app || 'an application'}`
  if (!text.total) return `${head}:\n(nothing readable)`
  const pages = Math.ceil(text.total / size)
  const page = Math.floor(text.offset / size) + 1
  const more =
    page < pages
      ? `\n(page ${page} of ${pages}: read it with page ${page + 1} for what follows)`
      : ''
  const cut = text.cut && page >= pages ? '\n(the window was too long to read to its end)' : ''
  return `${head}${pages > 1 ? `, page ${page} of ${pages}` : ''}:\n${text.text}${more}${cut}`
}

export async function openApp(name: string): Promise<string> {
  const reply = await sidecar(['open-app', name])
  return typeof reply.app === 'string' && reply.app ? reply.app : name
}

const quoted = (text: string): string => JSON.stringify(text.slice(0, 200))
const plainRole = (role: string): string => role.replace(/^AX/, '').toLowerCase()
const TEXT_ROLES = new Set(['AXStaticText', 'AXHeading', 'AXText'])

/** One line per element: numbered controls the model can name, plain text as it reads on screen. */
const hidden = (element: DeskElement): string => (element.offscreen ? ' (out of view)' : '')

export function describeTree(tree: DeskTree): string {
  const lines: string[] = []
  let before = ''
  for (const element of tree.elements) {
    const label = labelOf(element)
    if (TEXT_ROLES.has(element.role)) {
      // a link or a button is followed by its own caption as text
      if (label && label !== before) {
        lines.push((element.role === 'AXHeading' ? `# ${label}` : label) + hidden(element))
      }
      before = label
      continue
    }
    if (element.role === 'AXImage') {
      lines.push(`(picture) ${label}${hidden(element)}`)
      continue
    }
    if (!label && ROW_ROLES.has(element.role)) continue
    const parts = [`[${element.id}] ${plainRole(element.role)}`]
    const name = element.title || element.description || element.placeholder || element.caption
    if (name) parts.push(quoted(name))
    if (element.value && element.value !== name) parts.push(`= ${quoted(element.value)}`)
    const flags = [
      element.disabled ? 'disabled' : '',
      element.offscreen ? 'out of view' : '',
      element.selected ? 'selected' : '',
      element.focused ? 'focused' : '',
      isSecureField(element) && element.role !== 'AXSecureTextField' ? 'password' : '',
    ].filter(Boolean)
    if (flags.length) parts.push(`(${flags.join(', ')})`)
    lines.push(parts.join(' '))
    before = label
  }
  const head = `Window "${tree.window.title}" of ${tree.app || 'an application'}:`
  const found = tree.find !== undefined ? `\n(only what contains "${tree.find}")` : ''
  const tail = !tree.truncated
    ? ''
    : tree.find !== undefined
      ? '\n(more of the window contains it than is listed here: look for something more exact)'
      : '\n(the window has more than is listed here, what is on the screen first: scroll it for what is further down, or read it with find for one thing in it)'
  return lines.length
    ? `${head}${found}\n${lines.join('\n')}${tail}`
    : `${head}${found}\n(nothing readable)`
}

/** Whether a small BGRA picture differs from an earlier one of the same size around a point. */
export function patchChanged(
  before: Uint8Array,
  now: Uint8Array,
  width: number,
  x: number,
  y: number,
  radius = 6,
): boolean {
  // a picture of another size is another screen: nothing in the old one can be trusted
  if (before.length !== now.length || !width) return true
  const height = before.length / 4 / width
  let moved = 0
  for (let row = Math.max(0, Math.round(y) - radius); row <= Math.round(y) + radius; row++) {
    if (row >= height) break
    for (let col = Math.max(0, Math.round(x) - radius); col <= Math.round(x) + radius; col++) {
      if (col >= width) break
      const at = (row * width + col) * 4 + 1
      if (Math.abs(before[at]! - now[at]!) > 24 && ++moved >= 5) return true
    }
  }
  return false
}
