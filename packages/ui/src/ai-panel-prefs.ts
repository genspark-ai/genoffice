export const AI_FONT_SIZES = ['default', 'large', 'xlarge', 'custom'] as const
export const AI_REPLY_STYLES = ['default', 'humorous', 'professional'] as const
export type AiPanelSide = 'left' | 'right'
export type AiFontSize = (typeof AI_FONT_SIZES)[number]
export type AiReplyStyle = (typeof AI_REPLY_STYLES)[number]

/** Body text size of `.ai-chat` in every app's stylesheet; the presets scale from it */
export const AI_FONT_BASE_PX = 14
export const AI_CUSTOM_FONT_MIN_PX = 10
export const AI_CUSTOM_FONT_MAX_PX = 32

const PRESET_ZOOM: Record<Exclude<AiFontSize, 'custom'>, number> = {
  default: 1,
  large: 1.15,
  xlarge: 1.3,
}

/** AI panel display preferences, persisted by the shell in app-settings.json */
export interface AiPanelPrefs {
  readonly side: AiPanelSide
  readonly fontSize: AiFontSize
  /** Body text size in px, used only when `fontSize` is `'custom'` */
  readonly customFontSize: number
  readonly spellcheck: boolean
  /** Off: every new document opens with the panel collapsed, ignoring the remembered state */
  readonly openInNewDocs: boolean
  /** Off: the panel and its rail button are hidden and new documents never open
   * it, the way Word treats the Copilot pane — an explicit Ask-AI action (ribbon,
   * context menu, shortcut) still opens the panel for the current document, and
   * turning the switch off closes one that was already open (for users who want
   * a plain editor without a broken Ask-AI) */
  readonly showAiSidebar: boolean
  /** Off: the floating AI-edit chip that follows the text selection is hidden.
   * The chip is a quick Ask-AI entry; users who find it in the way can turn it
   * off here without losing the AI panel itself. */
  readonly showAiAskTrigger: boolean
  /** Voice of chat replies only: default, humorous or professional; never changes edits or tool output */
  readonly replyStyle: AiReplyStyle
}

export const DEFAULT_AI_PANEL_PREFS: AiPanelPrefs = {
  side: 'left',
  fontSize: 'default',
  customFontSize: AI_FONT_BASE_PX,
  spellcheck: true,
  openInNewDocs: true,
  showAiSidebar: true,
  showAiAskTrigger: true,
  replyStyle: 'default',
}

export function isAiFontSize(value: unknown): value is AiFontSize {
  return typeof value === 'string' && (AI_FONT_SIZES as readonly string[]).includes(value)
}

export function isAiReplyStyle(value: unknown): value is AiReplyStyle {
  return typeof value === 'string' && (AI_REPLY_STYLES as readonly string[]).includes(value)
}

/** System-prompt suffix for the chosen reply style; `default` adds nothing. */
export function toneDirective(style: AiReplyStyle): string {
  if (style === 'humorous') {
    return (
      '\n\nUse a warm, witty and lightly playful tone in your chat replies (a gentle joke or vivid turn of phrase when it fits), ' +
      'without sacrificing accuracy, clarity or brevity. Only the reply’s voice changes: never alter tool calls, document edits, ' +
      'formatting, citations or JSON output.'
    )
  }
  if (style === 'professional') {
    return (
      '\n\nUse a precise, professional and formal tone in your chat replies: structured, concise and matter-of-fact, ' +
      'with no slang, jokes or casual asides. Only the reply’s voice changes: never alter tool calls, document edits, ' +
      'formatting, citations or JSON output.'
    )
  }
  return ''
}

export function clampAiCustomFontSize(value: unknown): number | null {
  const n = typeof value === 'string' ? Number(value) : value
  if (typeof n !== 'number' || !Number.isFinite(n)) return null
  return Math.min(AI_CUSTOM_FONT_MAX_PX, Math.max(AI_CUSTOM_FONT_MIN_PX, Math.round(n)))
}

/** Effective body text size in px for the given preferences */
export function aiPanelFontPx(prefs: AiPanelPrefs): number {
  return prefs.fontSize === 'custom'
    ? prefs.customFontSize
    : Math.round(AI_FONT_BASE_PX * PRESET_ZOOM[prefs.fontSize])
}

/** Block zoom applied to the chat log and composer (see ai-panel-prefs.css) */
export function aiPanelZoom(prefs: AiPanelPrefs): number {
  return prefs.fontSize === 'custom'
    ? prefs.customFontSize / AI_FONT_BASE_PX
    : PRESET_ZOOM[prefs.fontSize]
}

export function sameAiPanelPrefs(a: AiPanelPrefs, b: AiPanelPrefs): boolean {
  return (
    a.side === b.side &&
    a.fontSize === b.fontSize &&
    a.customFontSize === b.customFontSize &&
    a.spellcheck === b.spellcheck &&
    a.openInNewDocs === b.openInNewDocs &&
    a.showAiSidebar === b.showAiSidebar &&
    a.showAiAskTrigger === b.showAiAskTrigger &&
    a.replyStyle === b.replyStyle
  )
}

/** Fills in defaults for missing or malformed fields (settings file, IPC payloads) */
export function normalizeAiPanelPrefs(raw: unknown): AiPanelPrefs {
  const obj = raw !== null && typeof raw === 'object' ? (raw as Record<string, unknown>) : {}
  return {
    side: obj.side === 'right' ? 'right' : 'left',
    fontSize: isAiFontSize(obj.fontSize) ? obj.fontSize : DEFAULT_AI_PANEL_PREFS.fontSize,
    customFontSize:
      clampAiCustomFontSize(obj.customFontSize) ?? DEFAULT_AI_PANEL_PREFS.customFontSize,
    spellcheck:
      typeof obj.spellcheck === 'boolean' ? obj.spellcheck : DEFAULT_AI_PANEL_PREFS.spellcheck,
    openInNewDocs:
      typeof obj.openInNewDocs === 'boolean'
        ? obj.openInNewDocs
        : DEFAULT_AI_PANEL_PREFS.openInNewDocs,
    showAiSidebar:
      typeof obj.showAiSidebar === 'boolean'
        ? obj.showAiSidebar
        : DEFAULT_AI_PANEL_PREFS.showAiSidebar,
    showAiAskTrigger:
      typeof obj.showAiAskTrigger === 'boolean'
        ? obj.showAiAskTrigger
        : DEFAULT_AI_PANEL_PREFS.showAiAskTrigger,
    replyStyle: isAiReplyStyle(obj.replyStyle) ? obj.replyStyle : DEFAULT_AI_PANEL_PREFS.replyStyle,
  }
}
