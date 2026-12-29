import { useEffect, useSyncExternalStore } from 'react'
import {
  DEFAULT_AI_PANEL_PREFS,
  aiPanelZoom,
  normalizeAiPanelPrefs,
  sameAiPanelPrefs,
  toneDirective,
  type AiPanelPrefs,
  type AiReplyStyle,
} from './ai-panel-prefs'

let current: AiPanelPrefs = DEFAULT_AI_PANEL_PREFS
const listeners = new Set<() => void>()
let prefsWriter: ((patch: Partial<AiPanelPrefs>) => Promise<unknown>) | null = null

/** Each editor registers its own bridge to the shell's app-settings.json prefs. */
export function registerAiPanelPrefsWriter(
  write: (patch: Partial<AiPanelPrefs>) => Promise<unknown>,
): void {
  prefsWriter = write
}

/** Persist a reply-style change; the shell broadcasts the update back through onAiPanelPrefsChanged. */
export async function setAiPanelReplyStyle(style: AiReplyStyle): Promise<void> {
  if (!prefsWriter) return
  const next = normalizeAiPanelPrefs({ ...current, replyStyle: style })
  if (sameAiPanelPrefs(next, current)) return
  applyAiPanelPrefs(next)
  try {
    await prefsWriter({ replyStyle: style })
  } catch {
    // the shell will not broadcast a failed save; keep the local state only if it was already accepted
  }
}

/** Append the active reply-style directive to an app's systemSuffix (e.g. its language directive). */
export function aiReplyStyleSuffix(base?: () => string): string {
  return (base?.() ?? '') + toneDirective(current.replyStyle)
}

function subscribe(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

/**
 * Renderer-side entry for the shell's AI panel preferences: mirrors the font
 * size onto `<html data-ai-font-size>` plus `--ai-font-zoom` (see
 * ai-panel-prefs.css) and feeds `useAiPanelPrefs()` consumers such as the
 * composer's spellcheck flag.
 */
export function applyAiPanelPrefs(raw: unknown): void {
  const next = normalizeAiPanelPrefs(raw)
  if (sameAiPanelPrefs(next, current)) return
  current = next
  if (typeof document !== 'undefined') {
    const html = document.documentElement
    html.dataset.aiPanelSide = next.side
    if (next.fontSize === 'default') {
      delete html.dataset.aiFontSize
      html.style.removeProperty('--ai-font-zoom')
    } else {
      html.dataset.aiFontSize = next.fontSize
      html.style.setProperty('--ai-font-zoom', String(aiPanelZoom(next)))
    }
  }
  for (const listener of listeners) listener()
}

/** Panels meet the window edge on either side; each app retains its own width limits. */
export function aiPanelWidthAtPointer(clientX: number): number {
  return current.side === 'right' ? window.innerWidth - clientX : clientX
}

/**
 * Initial open state of an app's AI panel: the app's remembered last state,
 * unless the user turned off "open the AI panel in new documents". Call after
 * the shell prefs have been applied (the apps await them before first render).
 */
export function aiPanelInitiallyOpen(storageKey: string): boolean {
  if (!current.showAiSidebar) return false
  if (!current.openInNewDocs) return false
  return localStorage.getItem(storageKey) !== '0'
}

/** Persist the panel state for `aiPanelInitiallyOpen`; a no-op while the setting is off so the memory survives */
export function rememberAiPanelOpen(storageKey: string, open: boolean): void {
  if (!current.openInNewDocs) return
  localStorage.setItem(storageKey, open ? '1' : '0')
}

export function useAiPanelPrefs(): AiPanelPrefs {
  return useSyncExternalStore(
    subscribe,
    () => current,
    () => DEFAULT_AI_PANEL_PREFS,
  )
}

/**
 * An editor's AI dock reads the "show the AI sidebar" switch through this hook:
 * pass the panel's own setter (`true` = panel visible) and it returns whether
 * the switch is currently on.
 *
 * The switch is a soft hide, the way Word treats the Copilot pane — an explicit
 * Ask-AI action (ribbon, context menu, shortcut) still opens the panel, so this
 * hook never gates the panel itself. Turning the switch *off* is the one thing
 * that closes it: every entry point only ever asks to open, so a panel left open
 * behind an off switch could not be re-opened or dismissed and only a reload
 * recovered. That close is remembered like any other (`rememberAiPanelOpen`), so
 * turning the switch back on leaves the panel closed rather than resurrecting it.
 */
export function useAiSidebarEnabled(setOpen: (open: boolean) => void): boolean {
  const enabled = useAiPanelPrefs().showAiSidebar
  useEffect(() => {
    if (!enabled) setOpen(false)
  }, [enabled, setOpen])
  return enabled
}
