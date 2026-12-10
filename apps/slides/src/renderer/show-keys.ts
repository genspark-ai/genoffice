/**
 * Pure key handling for slide shows (PowerPoint for Mac keyset): navigation keys, B / . and W / ,
 * blackout toggles, digits + Enter go-to, H for a hidden slide, E to erase ink, pointer keys. No React/DOM dependency so the mapping is unit-testable.
 */

import { IS_MAC_PLATFORM, isCommandKey } from '@genoffice/ui/command-key'

export type ShowScreen = 'none' | 'black' | 'white'

/** 'arrow' is PowerPoint's Automatic; 'visible' its Visible, which here shows the arrow the same way */
export type ShowPointer =
  'arrow' | 'visible' | 'hidden' | 'pen' | 'laser' | 'highlighter' | 'eraser'

/** Automatic hides the arrow once the mouse has rested this long; any move brings it back */
export const POINTER_IDLE_MS = 3000

/** the pointers that draw on or wipe the slide instead of clicking it */
export const isInkPointer = (p: ShowPointer): p is 'pen' | 'highlighter' | 'eraser' =>
  p === 'pen' || p === 'highlighter' || p === 'eraser'

/** Modifier keys of the keydown; Cmd and Ctrl count as the same chord key */
export interface ShowKeyMods {
  metaKey?: boolean
  ctrlKey?: boolean
  altKey?: boolean
}

export interface ShowKeyState {
  screen: ShowScreen
  /** Digits typed so far for "number + Enter" go-to */
  digits: string
}

export const INITIAL_SHOW_KEYS: ShowKeyState = { screen: 'none', digits: '' }

export type ShowKeyAction =
  | { type: 'exit' }
  | { type: 'next' }
  | { type: 'prev' }
  | { type: 'first' }
  | { type: 'last' }
  /** 1-based slide number as printed in the deck */
  | { type: 'goto'; slideNumber: number }
  /** H: play the slide after this one when it is hidden */
  | { type: 'nextHidden' }
  | { type: 'eraseInk' }
  | { type: 'pointer'; mode: ShowPointer | 'toggle' }
  /** Key consumed without navigating (digit buffered, buffer cleared, screen toggled or restored) */
  | { type: 'none' }

const NONE: ShowKeyAction = { type: 'none' }

const NAV_KEYS: Record<string, 'next' | 'prev' | 'first' | 'last'> = {
  ArrowRight: 'next',
  ArrowDown: 'next',
  ' ': 'next',
  Enter: 'next',
  PageDown: 'next',
  n: 'next',
  ArrowLeft: 'prev',
  ArrowUp: 'prev',
  PageUp: 'prev',
  p: 'prev',
  Backspace: 'prev',
  Delete: 'prev',
  Home: 'first',
  End: 'last',
}

const SCREEN_KEYS: Record<string, ShowScreen> = {
  b: 'black',
  '.': 'black',
  w: 'white',
  ',': 'white',
}

/** ⌘ chords on the Mac, Ctrl chords elsewhere: P pen, L laser pointer, A arrow, H and I hide
 *  the pointer (on the Mac ⌘H is the system's Hide, so there it is ⌃H, as in PowerPoint for Mac);
 *  the eraser and the highlighter have none */
const POINTER_CHORDS: Record<string, ShowPointer> = {
  p: 'pen',
  l: 'laser',
  a: 'arrow',
  h: 'hidden',
  i: 'hidden',
}

/** Maps a keydown to the next state + action; null = not a show key (leave the event alone) */
export function reduceShowKey(
  state: ShowKeyState,
  rawKey: string,
  mods: ShowKeyMods = {},
  mac = IS_MAC_PLATFORM,
): { state: ShowKeyState; action: ShowKeyAction } | null {
  const key = rawKey.length === 1 ? rawKey.toLowerCase() : rawKey
  if (mods.altKey) return null
  if (mods.metaKey || mods.ctrlKey) {
    const keys = { metaKey: !!mods.metaKey, ctrlKey: !!mods.ctrlKey }
    // the Mac's one Control chord; any other leaves the key alone rather than reading as plain
    if (mac && !keys.metaKey)
      return key === 'h' ? { state, action: { type: 'pointer', mode: 'hidden' } } : null
    if (!isCommandKey(keys, mac)) return null
    if (key === '.') return { state, action: { type: 'exit' } }
    if (mac && key === 'h') return null
    const mode = POINTER_CHORDS[key]
    return mode ? { state, action: { type: 'pointer', mode } } : null
  }
  if (key === 'Escape' || key === '-') {
    if (state.digits) return { state: { ...state, digits: '' }, action: NONE }
    return { state, action: { type: 'exit' } }
  }
  // Blacked out: any key restores the slide and is otherwise swallowed
  if (state.screen !== 'none') return { state: { screen: 'none', digits: '' }, action: NONE }
  if (/^[0-9]$/.test(key)) {
    return { state: { ...state, digits: (state.digits + key).slice(-4) }, action: NONE }
  }
  const screen = SCREEN_KEYS[key]
  if (screen) return { state: { screen, digits: '' }, action: NONE }
  if (key === 'Enter' && state.digits) {
    return {
      state: { ...state, digits: '' },
      action: { type: 'goto', slideNumber: parseInt(state.digits, 10) },
    }
  }
  if (key === 'h') return { state: { ...state, digits: '' }, action: { type: 'nextHidden' } }
  if (key === 'e') return { state: { ...state, digits: '' }, action: { type: 'eraseInk' } }
  if (key === '=') {
    return { state: { ...state, digits: '' }, action: { type: 'pointer', mode: 'toggle' } }
  }
  const nav = NAV_KEYS[key]
  if (!nav) return null
  return { state: { ...state, digits: '' }, action: { type: nav } }
}

/** Toggle a blackout screen (menu / toolbar path): same screen again restores the slide */
export function toggleScreen(
  state: ShowKeyState,
  screen: Exclude<ShowScreen, 'none'>,
): ShowKeyState {
  return { screen: state.screen === screen ? 'none' : screen, digits: '' }
}

/**
 * Play-order position for a typed slide number (1-based, numbered as in the deck). Like
 * PowerPoint, a hidden slide's number lands on the next slide the show does play, and a number
 * past the end lands on the show's last slide.
 */
export function gotoPosition(slideNumber: number, order: readonly number[]): number | null {
  if (!Number.isFinite(slideNumber) || slideNumber < 1 || order.length === 0) return null
  const target = slideNumber - 1
  let best = -1
  for (let p = 0; p < order.length; p++) {
    const idx = order[p]!
    if (idx >= target && (best < 0 || idx < order[best]!)) best = p
  }
  return best >= 0 ? best : order.length - 1
}

/** Audience-window input (click / nav key relayed to the presenter): a blackout restores first */
export function reduceAudienceNav(
  state: ShowKeyState,
  action: 'next' | 'prev' | 'exit',
): { state: ShowKeyState; action: ShowKeyAction } {
  if (action === 'exit') return { state, action: { type: 'exit' } }
  if (state.screen !== 'none') return { state: INITIAL_SHOW_KEYS, action: NONE }
  return { state: { ...state, digits: '' }, action: { type: action } }
}

/** = shows or hides the pointer; any other mode is set as asked */
export function nextPointer(current: ShowPointer, mode: ShowPointer | 'toggle'): ShowPointer {
  if (mode !== 'toggle') return mode
  return current === 'hidden' ? 'arrow' : 'hidden'
}

/** Stack of play-order positions left behind by navigation ("Last Viewed" walks it back) */
export function pushVisited(stack: readonly number[], pos: number): number[] {
  if (stack[stack.length - 1] === pos) return [...stack]
  return [...stack.slice(-99), pos]
}

/**
 * Where a click in the audience window lands on the slide, 0..1 of its box;
 * null beside the slide, where a click only moves the show on.
 */
export function slideClickPoint(
  box: { left: number; top: number; width: number; height: number },
  clientX: number,
  clientY: number,
): { x: number; y: number } | null {
  if (box.width <= 0 || box.height <= 0) return null
  const x = (clientX - box.left) / box.width
  const y = (clientY - box.top) / box.height
  return x < 0 || y < 0 || x > 1 || y > 1 ? null : { x, y }
}

/**
 * Whether the show may move at all: advance, go back, jump, restart or end.
 * Not while the keep-ink question is up: only its answer ends the show.
 */
export const showMayMove = (asking: boolean): boolean => !asking

/**
 * What holds a show still: the keep-ink question, a presentation it linked to
 * being put up, or that presentation playing over it.
 */
export type ShowHold = 'question' | 'loading' | 'linked' | null

export const showHold = (s: { asking: boolean; loading: boolean; linked: boolean }): ShowHold =>
  s.asking ? 'question' : s.loading ? 'loading' : s.linked ? 'linked' : null

/** every way something reaches a show: all of them pass `heldInput` */
export type ShowInput = 'key' | 'click' | 'hover' | 'menu' | 'ink' | 'timer' | 'audience'

/**
 * What a held show does with an input: nothing reaches it. A key is also taken
 * (`consume`) while a linked presentation loads, when nothing else is there to
 * take it; the question and the linked show have key handling of their own.
 */
export function heldInput(hold: ShowHold, input: ShowInput): 'run' | 'drop' | 'consume' {
  if (hold == null) return 'run'
  return input === 'key' && hold === 'loading' ? 'consume' : 'drop'
}

/**
 * What a click on the slide does in Presenter View, in its own pane or sent
 * from the audience window: nothing while the show may not move or a pen tool
 * or the laser is up, lift a black or white screen, else act (an object's
 * action, a trigger, or next).
 */
export function slideClickDoes(
  toolUp: boolean,
  screen: ShowScreen,
  asking = false,
): 'nothing' | 'restore' | 'act' {
  if (toolUp || !showMayMove(asking)) return 'nothing'
  return screen === 'none' ? 'act' : 'restore'
}

/**
 * The presenter state the audience window draws: the latest one, once the deck
 * it counts in is read here; until then the one drawn last, so the slide on
 * screen stays while a linked presentation (or the deck it returns to) loads.
 */
export const audienceSync = <S extends { deck?: number }>(
  sent: S | null,
  loadedDeck: number | null,
  last: S | null,
): S | null => (sent && loadedDeck === (sent.deck ?? 0) ? sent : last)
