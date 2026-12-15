import { useCallback, useEffect, useId, useRef, useState } from 'react'
import type { KeyboardEvent as ReactKeyboardEvent, ReactNode } from 'react'
import {
  AI_CUSTOM_FONT_MAX_PX,
  AI_CUSTOM_FONT_MIN_PX,
  DEFAULT_AI_PANEL_PREFS,
  Dropdown,
  aiPanelFontPx,
  clampAiCustomFontSize,
  useDismissablePopover,
} from '@onedesk/ui'
import type { AiFontSize, AiPanelPrefs, AiPanelSide } from '@onedesk/ui'
import type { FileAssociationsState } from '../../shared/home-api'
import { getProviderAdapter, thinkingShapeFor } from '@onedesk/ai-provider/browser'
import type {
  DecisionEndpoint,
  DefaultAppStatus,
  FileSearchSettings,
  PdfDefaultZoom,
} from '../../shared/home-api'
import {
  AUTHOR_NAME_MAX,
  CSV_IMPORT_DEFAULT_LIMIT_MB,
  CSV_IMPORT_LIMIT_CHOICES_MB,
  isCloudflareEndpoint,
} from '../../shared/home-api'
import type { UpdateUiState } from '../../shared/update-api'
import {
  DEFAULT_MAX_OUTPUT_TOKENS,
  MAX_MAX_OUTPUT_TOKENS,
  MIN_MAX_OUTPUT_TOKENS,
  activeCustomEndpoint,
  clampMaxOutputTokens,
  customEndpointLabel,
  newCustomEndpointId,
  removeCustomEndpoint,
  selectCustomEndpoint,
  upsertCustomEndpoint,
  AI_CUSTOM_PROTOCOLS,
  isAiNetworkError,
} from '@onedesk/ai-provider/browser'
import type {
  AiCustomCompat,
  AiCustomEndpoint,
  AiCustomModelProfile,
  AiCustomProtocol,
  AiMediaProviderId,
  AiMediaProviderMeta,
  AiMediaSettings,
  AiProtocol,
  AiSearchProviderMeta,
  AiSearchSettings,
  AiSettings,
} from '@onedesk/ai-provider'
import { useI18n } from './locale'
import type { StringKey, TFunc } from './locale'
import type {
  AccountStatus,
  AiCatalogEntry,
  AuthorNameSetting,
  DocTheme,
  UiTheme,
} from '../../shared/home-api'
import { ProviderLogo } from './provider-logos'
import { IntegrationsPane, skillUpdateDue } from './IntegrationsPane'
import { FoundSkills } from './FoundSkills'
import { CountUp, useSlidingIndicator } from './settings-fx'
import {
  MEASUREMENT_UNITS,
  isMeasurementUnit,
  type MeasurementUnit,
  type MeasurementUnitState,
} from '@onedesk/ui/measurement'

const UNIT_LABEL_KEYS = {
  in: 'setUnitIn',
  cm: 'setUnitCm',
  mm: 'setUnitMm',
  pt: 'setUnitPt',
  pi: 'setUnitPi',
} as const satisfies Record<MeasurementUnit, string>
import { PersonIcon } from './PersonIcon'
import './settings.css'
import './settings-skin.css'
import './settings-fx.css'

// ── Settings modal (opened from the account menu) ─────────
// OneDesk-style two-pane dialog: section nav on the left, fields on the right.
// All values go through the existing home IPC; nothing is stored locally.

// sorted by ISO 639 language code — native-script labels have no natural
// shared alphabet, so the code is the ordering key
const LANG_OPTIONS = [
  { value: 'ar', label: 'العربية' },
  { value: 'cs', label: 'Čeština' },
  { value: 'de', label: 'Deutsch' },
  { value: 'en', label: 'English' },
  { value: 'es', label: 'Español' },
  { value: 'fr', label: 'Français' },
  { value: 'he', label: 'עברית' },
  { value: 'hu', label: 'Magyar' },
  { value: 'hi', label: 'हिन्दी' },
  { value: 'id', label: 'Bahasa Indonesia' },
  { value: 'it', label: 'Italiano' },
  { value: 'ja', label: '日本語' },
  { value: 'ko', label: '한국어' },
  { value: 'ms', label: 'Bahasa Melayu' },
  { value: 'nl', label: 'Nederlands' },
  { value: 'pl', label: 'Polski' },
  { value: 'pt', label: 'Português' },
  { value: 'ru', label: 'Русский' },
  { value: 'th', label: 'ไทย' },
  { value: 'tr', label: 'Türkçe' },
  { value: 'vi', label: 'Tiếng Việt' },
  { value: 'zh', label: '简体中文' },
  { value: 'zh-TW', label: '繁體中文' },
] as const

// GenMail's option order: follow-system first, then the manual picks
const THEME_OPTIONS = [
  { value: 'system', labelKey: 'themeSystem' },
  { value: 'light', labelKey: 'themeLight' },
  { value: 'dark', labelKey: 'themeDark' },
] as const satisfies readonly { value: UiTheme; labelKey: StringKey }[]

// Document page theme (onedesk#1811): the canvas/paper preference the editors follow;
// 'follow' keeps the pre-existing behavior of riding the UI theme
const DOC_THEME_OPTIONS = [
  { value: 'follow', labelKey: 'docThemeFollowApp' },
  { value: 'light', labelKey: 'themeLight' },
  { value: 'dark', labelKey: 'themeDark' },
] as const satisfies readonly { value: DocTheme; labelKey: StringKey }[]

const AI_FONT_SIZE_OPTIONS = [
  { value: 'default', labelKey: 'aiFontSizeDefault' },
  { value: 'large', labelKey: 'aiFontSizeLarge' },
  { value: 'xlarge', labelKey: 'aiFontSizeXLarge' },
  { value: 'custom', labelKey: 'aiFontSizeCustom' },
] as const satisfies readonly { value: AiFontSize; labelKey: StringKey }[]

const CHANNEL_OPTIONS = [
  { value: 'stable', labelKey: 'channelStable' },
  { value: 'beta', labelKey: 'channelBeta' },
] as const satisfies readonly { value: 'stable' | 'beta'; labelKey: StringKey }[]

/** GitHub-style abbreviated stargazer count (2591 → "2.6k") — the number is
 * social proof, not a metric; the cached/exact value would only look stale */
function formatStars(n: number): string {
  if (n < 1000) return String(n)
  const k = n / 1000
  return `${k >= 100 ? Math.round(k) : (Math.round(k * 10) / 10).toString().replace(/\.0$/, '')}k`
}

/** px stepper for the custom AI panel text size; in-range values apply live,
 * out-of-range or partial input is clamped on blur */
function CustomFontSizeInput({
  value,
  label,
  onCommit,
}: {
  value: number
  label: string
  onCommit: (px: number) => void
}) {
  const [draft, setDraft] = useState(String(value))
  const [editing, setEditing] = useState(false)
  const shown = editing ? draft : String(value)
  const commit = (raw: string) => {
    const px = clampAiCustomFontSize(raw)
    if (px !== null && px !== value) onCommit(px)
  }
  return (
    <label className="set-num">
      <input
        type="number"
        className="set-input set-num-input"
        aria-label={label}
        min={AI_CUSTOM_FONT_MIN_PX}
        max={AI_CUSTOM_FONT_MAX_PX}
        step={1}
        value={shown}
        onFocus={() => {
          setDraft(String(value))
          setEditing(true)
        }}
        onChange={(e) => {
          setDraft(e.target.value)
          const n = Number(e.target.value)
          if (Number.isInteger(n) && n >= AI_CUSTOM_FONT_MIN_PX && n <= AI_CUSTOM_FONT_MAX_PX) {
            onCommit(n)
          }
        }}
        onBlur={() => {
          commit(draft)
          setEditing(false)
        }}
        onKeyDown={(e) => {
          if (e.key === 'Enter') e.currentTarget.blur()
        }}
      />
      <span className="set-num-unit">px</span>
    </label>
  )
}

export type SectionId =
  'account' | 'aiModel' | 'aiMedia' | 'general' | 'integrations' | 'skills' | 'about'

/** temporarily hide the account pane (nav entry, footer chip, default landing) */
const SHOW_ACCOUNT_SECTION = false

const SECTIONS: readonly { id: SectionId; labelKey: StringKey }[] = [
  { id: 'account', labelKey: 'setSecAccount' },
  { id: 'aiModel', labelKey: 'setSecAiModel' },
  { id: 'aiMedia', labelKey: 'setSecAiMedia' },
  { id: 'general', labelKey: 'setSecGeneral' },
  { id: 'integrations', labelKey: 'setSecIntegrations' },
  { id: 'skills', labelKey: 'setSecSkills' },
  { id: 'about', labelKey: 'setSecAbout' },
]

function SectionIcon({ id }: { id: SectionId }) {
  if (id === 'aiModel') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <path
          d="M8 1.8 9.5 6l4.2 1.5L9.5 9 8 13.2 6.5 9 2.3 7.5 6.5 6 8 1.8Z"
          stroke="currentColor"
          strokeWidth="1.3"
          strokeLinejoin="round"
        />
        <path
          d="M12.8 11.2v3M11.3 12.7h3"
          stroke="currentColor"
          strokeWidth="1.3"
          strokeLinecap="round"
        />
      </svg>
    )
  }
  if (id === 'aiMedia') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <rect x="2" y="3" width="12" height="10" rx="1.5" stroke="currentColor" strokeWidth="1.3" />
        <path
          d="M2.5 11.5 6 8l2.5 2.5L10.5 9l3 2.8"
          stroke="currentColor"
          strokeWidth="1.3"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
        <circle cx="10.5" cy="6" r="1.1" fill="currentColor" />
      </svg>
    )
  }
  if (id === 'account') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <circle cx="8" cy="5.2" r="2.9" stroke="currentColor" strokeWidth="1.3" />
        <path
          d="M2.7 13.6a5.5 5.5 0 0 1 10.6 0"
          stroke="currentColor"
          strokeWidth="1.3"
          strokeLinecap="round"
        />
      </svg>
    )
  }
  if (id === 'skills') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <path
          d="M3 3.5h6.5l3.5 3.5v5.5a1 1 0 0 1-1 1H3a1 1 0 0 1-1-1v-8a1 1 0 0 1 1-1Z"
          stroke="currentColor"
          strokeWidth="1.3"
          strokeLinejoin="round"
        />
        <path d="M9.5 3.5V7H13" stroke="currentColor" strokeWidth="1.3" strokeLinejoin="round" />
        <path d="M5 10.5h6" stroke="currentColor" strokeWidth="1.3" strokeLinecap="round" />
      </svg>
    )
  }
  if (id === 'integrations') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <path
          d="M5.5 2v3M10.5 2v3M4 5h8v2.5a4 4 0 0 1-8 0V5ZM8 11.5V14"
          stroke="currentColor"
          strokeWidth="1.3"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </svg>
    )
  }
  if (id === 'general') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <path
          d="M2 5h8M13 5h1M2 11h1M6 11h8"
          stroke="currentColor"
          strokeWidth="1.3"
          strokeLinecap="round"
        />
        <circle cx="11.5" cy="5" r="1.7" stroke="currentColor" strokeWidth="1.3" />
        <circle cx="4.5" cy="11" r="1.7" stroke="currentColor" strokeWidth="1.3" />
      </svg>
    )
  }
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <circle cx="8" cy="8" r="6.3" stroke="currentColor" strokeWidth="1.3" />
      <path d="M8 7.4v3.4" stroke="currentColor" strokeWidth="1.3" strokeLinecap="round" />
      <circle cx="8" cy="5.1" r="0.8" fill="currentColor" />
    </svg>
  )
}

/** label-over-value field row with an optional right-aligned action */
function Field({
  label,
  value,
  valueTitle,
  action,
}: {
  label: string
  value: ReactNode
  valueTitle?: string
  action?: ReactNode
}) {
  return (
    <div className="set-field">
      <div className="set-field-text">
        <div className="set-field-label">{label}</div>
        <div className="set-field-value" data-tip={valueTitle}>
          {value}
        </div>
      </div>
      {action}
    </div>
  )
}

/**
 * Long enough that typing an address does not fire a request per keystroke,
 * short enough that the picker is populated by the time the eye reaches it.
 */
const CUSTOM_MODELS_DEBOUNCE_MS = 400

/** replace one catalog entry's model list, leaving every other entry untouched */
function foldModels(providerId: string, models: string[]) {
  return (current: AiCatalogEntry[]): AiCatalogEntry[] =>
    current.map((entry) =>
      entry.id === providerId ? { ...entry, models, defaultModel: '' } : entry,
    )
}

/**
 * Model field for a user-hosted endpoint: a free-text input plus a caret
 * opening the endpoint's live model list in shared gs-dd popover chrome.
 * Both ways stay open — picking a listed model only pre-fills the box, any id
 * remains typeable, and an endpoint configured long ago edits exactly like a
 * fresh one.
 */
function ModelCombobox({
  value,
  options,
  ariaLabel,
  placeholder,
  onChange,
}: {
  value: string
  options: readonly string[]
  ariaLabel: string
  placeholder?: string
  onChange: (model: string) => void
}) {
  const [open, setOpen] = useState(false)
  const [active, setActive] = useState(0)
  const wrapRef = useRef<HTMLSpanElement>(null)
  const inputRef = useRef<HTMLInputElement>(null)
  const listId = useId()
  useDismissablePopover(open, () => setOpen(false), { inside: () => [wrapRef.current] })
  const openList = () => {
    const pinned = options.indexOf(value)
    setActive(pinned >= 0 ? pinned : 0)
    setOpen(true)
  }
  const pick = (index: number) => {
    const model = options[index]
    if (model === undefined) return
    setOpen(false)
    onChange(model)
    inputRef.current?.focus()
  }
  const onKeyDown = (e: ReactKeyboardEvent<HTMLInputElement>) => {
    if (!open) {
      if (e.key === 'ArrowDown' && options.length > 0) {
        e.preventDefault()
        openList()
      }
      return
    }
    if (e.key === 'Escape') setOpen(false)
    else if (e.key === 'ArrowDown') {
      e.preventDefault()
      setActive((i) => (i + 1) % options.length)
    } else if (e.key === 'ArrowUp') {
      e.preventDefault()
      setActive((i) => (i - 1 + options.length) % options.length)
    } else if (e.key === 'Enter') {
      e.preventDefault()
      pick(active)
    } else return
    // handled keys stay ours while the list is open: a bubbling Escape would
    // close the hosting settings modal
    e.stopPropagation()
  }
  return (
    <span ref={wrapRef} className="set-model-combo">
      <input
        ref={inputRef}
        id="set-ai-model"
        className="set-input"
        type="text"
        value={value}
        placeholder={placeholder}
        spellCheck={false}
        autoComplete="off"
        aria-label={ariaLabel}
        onChange={(e) => onChange(e.target.value)}
        onKeyDown={onKeyDown}
      />
      <button
        type="button"
        className="set-model-combo-caret"
        aria-label={ariaLabel}
        aria-haspopup="listbox"
        aria-expanded={open}
        aria-controls={open ? listId : undefined}
        tabIndex={-1}
        onMouseDown={(e) => e.preventDefault()}
        onClick={() => (open ? setOpen(false) : openList())}
      >
        <svg width="11" height="11" viewBox="0 0 24 24" fill="none">
          <path
            d="M5.5 9.25 12 15.75l6.5-6.5"
            stroke="currentColor"
            strokeWidth="2.6"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      </button>
      {open && (
        <div className="set-model-combo-pop" role="listbox" id={listId}>
          {options.map((m, i) => (
            <button
              key={m}
              type="button"
              role="option"
              tabIndex={-1}
              aria-selected={m === value}
              className={`gs-dd-item${m === value ? ' selected' : ''}${i === active ? ' active' : ''}`}
              onMouseEnter={() => setActive(i)}
              onMouseDown={(e) => e.preventDefault()}
              onClick={() => pick(i)}
            >
              {m}
            </button>
          ))}
        </div>
      )}
    </span>
  )
}

/** AI model pane: provider / model / key / base URL, saved to userData/ai-settings.json */
function AiModelPane({ t }: { t: TFunc }) {
  const [catalog, setCatalog] = useState<AiCatalogEntry[]>(
    () => window.aiOffice.getAiProviders?.() ?? [],
  )
  const [settings, setSettings] = useState<AiSettings | null>(null)
  const [dirty, setDirty] = useState(false)
  const [saved, setSaved] = useState(false)
  const [testing, setTesting] = useState(false)
  const [testResult, setTestResult] = useState<{ ok: boolean; error?: string } | null>(null)
  /** Connection-test state of the proofreading service, kept independent of the model provider's testResult */
  const [proofreadTesting, setProofreadTesting] = useState(false)
  const [proofreadTestResult, setProofreadTestResult] = useState<{
    ok: boolean
    error?: string
  } | null>(null)
  /** free-typed value of the output-cap field; committed (and clamped) on blur */
  const [maxTokensDraft, setMaxTokensDraft] = useState<string | null>(null)

  const refreshCodexModels = useCallback(async (cliPath = '', selectedModel = '') => {
    if (!window.aiOffice.getCodexModels) return
    const live = await window.aiOffice.getCodexModels(cliPath)
    setCatalog((current) =>
      current.map((entry) => {
        if (entry.id !== 'codex') return entry
        const models =
          selectedModel && !live.models.includes(selectedModel)
            ? [selectedModel, ...live.models]
            : live.models
        return { ...entry, models, defaultModel: live.defaultModel }
      }),
    )
  }, [])

  // Re-read on every outside write (composer model chip) while the form has no
  // unsaved edits; a dirty form keeps the user's draft and saves it as is.
  const dirtyRef = useRef(dirty)
  dirtyRef.current = dirty
  /** bumped on every outside reload so a connection test that was still running reports nothing */
  const testSeqRef = useRef(0)
  /** likewise for the proofread service test */
  const proofreadTestSeqRef = useRef(0)
  useEffect(() => {
    let alive = true
    const load = () => {
      void window.aiOffice.getAiSettings?.().then((s) => {
        if (!alive || !s) return
        testSeqRef.current += 1
        setTesting(false)
        setTestResult(null)
        proofreadTestSeqRef.current += 1
        setProofreadTesting(false)
        setProofreadTestResult(null)
        setSaved(false)
        // The switch is disabled with onedesk, so never present it stranded
        // off. Display-only: s.provider may be the activeProvider fallback for
        // a half-configured BYOK selection, so writing anything back here would
        // clobber the stored choice — the main process heals a genuine legacy
        // onedesk+off file itself, judged on the raw stored provider.
        if (s.provider === 'onedesk' && s.onedeskToolsEnabled === false) {
          s = { ...s, onedeskToolsEnabled: true }
        }
        setSettings(s)
        const codex = s.providers.codex
        if (codex) {
          void refreshCodexModels(codex.cliPath ?? '', codex.model).catch(() => undefined)
        }
      })
    }
    load()
    const off = window.aiOffice.onAiSettingsChanged?.(() => {
      if (!dirtyRef.current) load()
    })
    return () => {
      alive = false
      off?.()
    }
  }, [refreshCodexModels])

  // A user-hosted endpoint gets the same live model list as Codex, asked of the
  // endpoint itself. Keyed on the catalog's `needsBaseUrl` flag rather than on
  // the literal 'custom' id, so it follows the slot rather than the name, and
  // stays a no-op while any other provider is selected — a local server saved
  // months ago is never contacted while OneDesk is in use. Aggregators flagged
  // `liveModels` (OpenRouter) join in at their default address, their shipped
  // list standing in until the catalog answers.
  const liveEntry = catalog.find(
    (entry) => entry.id === settings?.provider && (entry.needsBaseUrl || entry.liveModels),
  )
  const endpointProvider = liveEntry?.id
  const endpointConfig = settings ? settings.providers[settings.provider] : undefined
  const endpointBaseUrl =
    (endpointConfig?.baseUrl ?? '').trim() ||
    (liveEntry?.liveModels ? liveEntry.defaultBaseUrl : '')
  /** the lists as shipped, restored when a live list is withdrawn */
  const shippedModelsRef = useRef(new Map(catalog.map((entry) => [entry.id, entry.models])))
  const endpointApiKey = endpointConfig?.apiKey ?? ''
  // The probe speaks the endpoint's declared protocol: an Anthropic- or
  // Gemini-shaped gateway answers a different route, and the list it returns
  // is the only model source the picker has.
  const endpointApi = endpointConfig?.profile?.api
  // The stored model decides where the pin goes below, but changing it must not
  // send another request, so it is read when the reply lands rather than keyed on.
  const selectedModelRef = useRef('')
  useEffect(() => {
    selectedModelRef.current = endpointConfig?.model ?? ''
  })
  /** the address that produced the list currently folded in; '' when none is */
  const listedForRef = useRef('')
  /** the capability declarations that probe answered with, for the save merge */
  const probedProfilesRef = useRef<AiCustomModelProfile[] | undefined>(undefined)

  useEffect(() => {
    if (!endpointProvider) return
    // A list belonging to a different server — or to no server, once the address
    // is cleared — is misinformation, so it goes the moment the address changes:
    // the free-text box is the honest thing to show while the answer is unknown.
    if (listedForRef.current && listedForRef.current !== endpointBaseUrl) {
      listedForRef.current = ''
      probedProfilesRef.current = undefined
      setCatalog(foldModels(endpointProvider, shippedModelsRef.current.get(endpointProvider) ?? []))
    }
    if (!endpointBaseUrl || !window.aiOffice.getCustomModels) return
    let cancelled = false
    const timer = setTimeout(() => {
      void window.aiOffice
        .getCustomModels(endpointBaseUrl, endpointApiKey, endpointApi)
        .then((live) => {
          // A server that will not answer leaves the current list alone: a blip
          // must not wipe a picker mid-use.
          if (cancelled || !live || live.models.length === 0) return
          // A hand-typed id is pinned to the top so it never vanishes from the
          // picker. The catalog is the only thing written — writing settings
          // here would revert whatever the user typed while the probe was in
          // flight, since `updateConfig` rebuilds them from its own render.
          const selected = selectedModelRef.current.trim()
          const models =
            selected && !live.models.includes(selected) ? [selected, ...live.models] : live.models
          listedForRef.current = endpointBaseUrl
          probedProfilesRef.current = live.profiles
          setCatalog(foldModels(endpointProvider, models))
        })
        .catch(() => undefined)
    }, CUSTOM_MODELS_DEBOUNCE_MS)
    // React's own cleanup drops a superseded reply, so a slow answer from the
    // previous address can never overwrite a fast one from the current address.
    return () => {
      cancelled = true
      clearTimeout(timer)
    }
  }, [endpointProvider, endpointBaseUrl, endpointApiKey, endpointApi])

  if (!settings) return null
  const provider = settings.provider
  const meta = catalog.find((c) => c.id === provider)
  const config = settings.providers[provider] ?? {
    apiKey: '',
    model: meta?.defaultModel ?? '',
    baseUrl: undefined,
    cliPath: undefined,
  }
  const isOneDesk = provider === 'onedesk'
  const isCodex = provider === 'codex'

  const touch = () => {
    setDirty(true)
    setSaved(false)
    setTestResult(null)
  }
  const endpoint = meta?.needsBaseUrl ? activeCustomEndpoint(settings) : undefined
  /** Patch the active endpoint's declarative profile (protocol, headers, timeouts, switches). */
  const updateEndpointProfile = (patch: Partial<AiCustomEndpoint>) => {
    if (!endpoint) return
    setSettings(upsertCustomEndpoint(settings, { ...endpoint, ...patch }))
    touch()
  }
  /** Remove a key from the endpoint entirely, so the shipped heuristic answers again. */
  const clearEndpointProfileKey = (
    key: 'compat' | 'modelProfiles' | 'apiKeyEnv' | 'idleTimeoutMs',
  ) => {
    if (!endpoint) return
    const next = { ...endpoint }
    delete next[key]
    setSettings(upsertCustomEndpoint(settings, next))
    touch()
  }
  const endpointCompat = endpoint?.compat ?? {}
  /** The tri-state image-input control: undefined keeps the shipped heuristic. */
  const endpointVision = endpointCompat.vision
  const headersText = Object.entries(endpoint?.headers ?? {})
    .map(([k, v]) => `${k}: ${v}`)
    .join('\n')
  const modelsText = JSON.stringify(endpoint?.modelProfiles ?? [], null, 2)
  // The route the configured endpoint will actually take decides whether the
  // two upper effort rungs are offerable: only the OpenAI Responses API takes
  // `xhigh`/`max`, while chat-completions gateways 400 on them.
  let thinkingProtocol: AiProtocol | undefined
  try {
    thinkingProtocol = getProviderAdapter(provider).resolveEndpoint(config).protocol
  } catch {
    thinkingProtocol = undefined
  }
  // the model's family effort surface: the field only renders for families
  // with a knob (codex runs its own CLI, so its reasoning is not ours to set)
  const thinkingLevels = isCodex ? [] : thinkingShapeFor(config.model, thinkingProtocol).levels
  const storedThinking = config.thinking?.[config.model]
  // a stored pick this family (or route) no longer offers reads as the model
  // default instead of showing an unsendable level as selected
  const thinkingValue = thinkingLevels.find((level) => level === storedThinking) ?? ''
  const updateConfig = (patch: Partial<typeof config>) => {
    if (meta?.needsBaseUrl) {
      // the slot mirrors the active endpoint, so the edit lands on the endpoint
      const base = endpoint ?? {
        id: newCustomEndpointId(),
        name: '',
        baseUrl: config.baseUrl ?? '',
        apiKey: config.apiKey,
        model: config.model,
      }
      const { cliPath: _cli, ...fields } = patch
      setSettings(upsertCustomEndpoint(settings, { ...base, ...fields }, true))
    } else {
      setSettings({
        ...settings,
        providers: { ...settings.providers, [provider]: { ...config, ...patch } },
      })
    }
    touch()
  }
  const addEndpoint = () => {
    setSettings(
      upsertCustomEndpoint(
        settings,
        { id: newCustomEndpointId(), name: '', baseUrl: '', apiKey: '', model: '' },
        true,
      ),
    )
    touch()
  }
  const renameEndpoint = (name: string) => {
    if (!endpoint) return
    setSettings(upsertCustomEndpoint(settings, { ...endpoint, name }))
    touch()
  }
  const pickEndpoint = (id: string) => {
    setSettings(selectCustomEndpoint(settings, id))
    touch()
  }
  const deleteEndpoint = () => {
    if (!endpoint) return
    setSettings(removeCustomEndpoint(settings, endpoint.id))
    touch()
  }
  /** Commit the output-cap input: clamp what was typed and drop a no-op edit */
  const commitMaxTokens = () => {
    if (maxTokensDraft === null) return
    setMaxTokensDraft(null)
    const next = clampMaxOutputTokens(Number.parseInt(maxTokensDraft, 10))
    if (next === (settings.maxOutputTokens ?? DEFAULT_MAX_OUTPUT_TOKENS)) return
    setSettings({ ...settings, maxOutputTokens: next })
    touch()
  }
  const selectProvider = (id: AiSettings['provider']) => {
    // cloud tools cannot be off with onedesk (chat runs through onedesk anyway)
    setSettings({
      ...settings,
      provider: id,
      ...(id === 'onedesk' ? { onedeskToolsEnabled: true } : {}),
    })
    touch()
  }
  const save = () => {
    let toSave = settings
    if (endpoint && listedForRef.current && listedForRef.current === endpoint.baseUrl) {
      const live = (meta?.models ?? []).filter((m) => m !== endpoint.model)
      // The probe's capability facts refresh the cache beside the id list —
      // never the user's declarations, which stay exactly as typed. A model
      // the server stops serving stops being described on the next probe.
      const probed = probedProfilesRef.current
      const { models: _models, probedProfiles: _probedProfiles, ...declarations } = endpoint
      toSave = upsertCustomEndpoint(settings, {
        ...declarations,
        ...(live.length > 0 ? { models: live } : {}),
        ...(probed && probed.length > 0 ? { probedProfiles: probed } : {}),
      })
    }
    window.aiOffice
      .setAiSettings?.(toSave)
      .then(() => {
        setSettings(toSave)
        setDirty(false)
        setSaved(true)
      })
      .catch((error) => {
        window.alert(error instanceof Error ? error.message : String(error))
      })
  }
  const test = () => {
    const seq = ++testSeqRef.current
    setTesting(true)
    setTestResult(null)
    window.aiOffice
      .testAiSettings?.(settings)
      .then((r) => {
        if (seq !== testSeqRef.current) return
        setTestResult(r ?? { ok: false })
        if (r?.ok && isCodex) {
          void refreshCodexModels(config.cliPath ?? '', config.model).catch(() => undefined)
        }
      })
      .catch((error) => {
        if (seq !== testSeqRef.current) return
        setTestResult({ ok: false, error: error instanceof Error ? error.message : String(error) })
      })
      .finally(() => {
        if (seq === testSeqRef.current) setTesting(false)
      })
  }
  const testProofread = () => {
    const seq = ++proofreadTestSeqRef.current
    setProofreadTesting(true)
    setProofreadTestResult(null)
    window.aiOffice
      .testProofreadSettings?.({
        baseUrl: settings.proofread?.baseUrl?.trim() ?? '',
        token: settings.proofread?.token ?? '',
      })
      .then((r) => {
        if (seq !== proofreadTestSeqRef.current) return
        setProofreadTestResult(r ?? { ok: false })
      })
      .catch((error) => {
        if (seq !== proofreadTestSeqRef.current) return
        setProofreadTestResult({
          ok: false,
          error: error instanceof Error ? error.message : String(error),
        })
      })
      .finally(() => {
        if (seq === proofreadTestSeqRef.current) setProofreadTesting(false)
      })
  }

  /** A transport-level failure reaches the pane as a bare `TypeError: fetch failed`,
   * which reads as app breakage; classify it like the chat panels do and show the
   * localized network hint instead. */
  const testErrorText = (error?: string): string =>
    error && isAiNetworkError(error) ? t('setAiTestNetwork') : error || t('setAiTestFail')

  /** The thinking-effort dropdown sits directly after its provider's model
   * field — on a user-hosted endpoint that is after Base URL too — so it renders
   * once per shape, right after the model control, instead of a fixed position
   * before the credential fields. */
  const thinkingField =
    thinkingLevels.length > 0 ? (
      <div className="set-field">
        <div className="set-field-text">
          <label className="set-field-label" htmlFor="set-ai-thinking">
            {t('setAiThinking')}
          </label>
        </div>
        <select
          id="set-ai-thinking"
          className="set-input"
          value={thinkingValue}
          onChange={(e) => {
            const thinking = { ...(config.thinking ?? {}) }
            if (e.target.value === '') delete thinking[config.model]
            else thinking[config.model] = e.target.value
            updateConfig({ thinking: Object.keys(thinking).length > 0 ? thinking : undefined })
          }}
        >
          <option value="">{t('setAiThinkingDefault')}</option>
          {thinkingLevels.map((level) => (
            <option key={level} value={level}>
              {level === 'none' ? t('setAiSwitchOff') : level}
            </option>
          ))}
        </select>
      </div>
    ) : null

  return (
    <>
      <div className="set-pane-head">
        <h3 className="set-pane-title">{t('setSecAiModel')}</h3>
        <div className="set-pane-actions">
          <AiStatusPill
            status={
              testing
                ? { kind: 'testing', text: t('setAiTesting') }
                : testResult
                  ? testResult.ok
                    ? { kind: 'ok', text: t('setAiTestOk') }
                    : { kind: 'err', text: testErrorText(testResult.error) }
                  : saved
                    ? { kind: 'ok', text: t('setAiSaved') }
                    : null
            }
          />
          <button className="set-btn" disabled={testing} onClick={test}>
            {t('setAiTest')}
          </button>
          <button className="set-btn primary" disabled={!dirty} onClick={save}>
            {t('setAiSave')}
          </button>
        </div>
      </div>
      <div className="set-field">
        <div className="set-field-text">
          <label className="set-field-label">{t('setAiProvider')}</label>
        </div>
        <Dropdown
          className="set-dd"
          value={provider}
          ariaLabel={t('setAiProvider')}
          options={catalog.map((c) => ({
            value: c.id,
            label: c.label,
            render: (
              <>
                <ProviderLogo id={c.id} />
                {c.label}
              </>
            ),
          }))}
          onPick={(v) => selectProvider(v as AiSettings['provider'])}
        />
      </div>
      <div className="set-field-desc set-ai-note">
        {isOneDesk ? t('setAiOneDeskHint') : isCodex ? t('setAiCodexHint') : t('setAiByokNote')}
      </div>
      {meta?.needsBaseUrl && (
        <>
          <div className="set-field">
            <div className="set-field-text">
              <div className="set-field-stack">
                <label className="set-field-label">{t('setAiEndpoint')}</label>
                <div className="set-field-desc">{t('setAiEndpointHint')}</div>
              </div>
            </div>
            <div className="set-ai-endpoint-row">
              {endpoint && (
                <Dropdown
                  className="set-dd"
                  value={endpoint.id}
                  ariaLabel={t('setAiEndpoint')}
                  options={(settings.customEndpoints ?? []).map((e) => ({
                    value: e.id,
                    label: customEndpointLabel(e, meta.label),
                  }))}
                  onPick={pickEndpoint}
                />
              )}
              <button className="set-btn" type="button" onClick={addEndpoint}>
                {t('setAiEndpointAdd')}
              </button>
              {endpoint && (
                <button className="set-btn" type="button" onClick={deleteEndpoint}>
                  {t('setAiEndpointRemove')}
                </button>
              )}
            </div>
          </div>
          {endpoint && (
            <div className="set-field">
              <div className="set-field-text">
                <label className="set-field-label" htmlFor="set-ai-endpoint-name">
                  {t('setAiEndpointName')}
                </label>
              </div>
              <input
                id="set-ai-endpoint-name"
                className="set-input"
                type="text"
                value={endpoint.name}
                placeholder={customEndpointLabel(endpoint, meta.label)}
                spellCheck={false}
                onChange={(e) => renameEndpoint(e.target.value)}
              />
            </div>
          )}
        </>
      )}
      {/* user-hosted endpoints order their card Base URL → API Key → model; the
          shared providers keep the model first */}
      {meta && !meta.needsBaseUrl && (
        <div className="set-field">
          <div className="set-field-text">
            <label className="set-field-label">{t('setAiModelId')}</label>
          </div>
          {meta.models.length > 0 ? (
            <Dropdown
              className="set-dd"
              value={config.model || meta.defaultModel}
              ariaLabel={t('setAiModelId')}
              options={meta.models.map((m) => ({
                value: m,
                label: m,
              }))}
              onPick={(m) => updateConfig({ model: m })}
              searchPlaceholder={meta.models.length > 12 ? t('setAiModelSearch') : undefined}
            />
          ) : (
            <input
              id="set-ai-model"
              className="set-input"
              type="text"
              value={config.model}
              placeholder="model-id"
              spellCheck={false}
              onChange={(e) => updateConfig({ model: e.target.value })}
            />
          )}
        </div>
      )}
      {!meta?.needsBaseUrl && thinkingField}
      {isCodex ? (
        <div className="set-field">
          <div className="set-field-text">
            <div className="set-field-stack">
              <label className="set-field-label" htmlFor="set-ai-cli-path">
                {t('setAiCodexPath')}
              </label>
              <div className="set-field-desc">{t('setAiCodexPathHint')}</div>
            </div>
          </div>
          <input
            id="set-ai-cli-path"
            className="set-input"
            type="text"
            value={config.cliPath ?? ''}
            placeholder={t('setAiCodexAutoPlaceholder')}
            spellCheck={false}
            autoComplete="off"
            onChange={(e) => updateConfig({ cliPath: e.target.value.trim() })}
            onBlur={(e) => {
              const cliPath = e.target.value.trim()
              void refreshCodexModels(cliPath, config.model).catch(() => undefined)
            }}
          />
        </div>
      ) : !isOneDesk ? (
        <>
          <div className="set-field">
            <div className="set-field-text">
              <div className="set-field-stack">
                <label className="set-field-label" htmlFor="set-ai-key">
                  {t('setAiApiKey')}
                </label>
                <div className="set-field-desc">{t('setAiKeyHint')}</div>
              </div>
            </div>
            <input
              id="set-ai-key"
              className="set-input"
              type="password"
              value={config.apiKey}
              placeholder={meta?.keyPlaceholder ?? 'API Key'}
              spellCheck={false}
              autoComplete="off"
              onChange={(e) => updateConfig({ apiKey: e.target.value.trim() })}
            />
          </div>
          <div className="set-field">
            <div className="set-field-text">
              <div className="set-field-stack">
                <label className="set-field-label" htmlFor="set-ai-base-url">
                  {t('setAiBaseUrl')}
                </label>
                {!meta?.needsBaseUrl && (
                  <div className="set-field-desc">{t('setAiBaseUrlHint')}</div>
                )}
              </div>
            </div>
            <input
              id="set-ai-base-url"
              className="set-input"
              type="text"
              value={config.baseUrl ?? ''}
              placeholder={meta?.needsBaseUrl ? 'https://…/v1' : meta?.defaultBaseUrl}
              spellCheck={false}
              onChange={(e) => updateConfig({ baseUrl: e.target.value.trim() })}
            />
          </div>
          {meta?.needsBaseUrl && (
            <div className="set-field">
              <div className="set-field-text">
                <label className="set-field-label">{t('setAiModelId')}</label>
              </div>
              {meta.models.length > 0 ? (
                <ModelCombobox
                  value={config.model}
                  options={meta.models}
                  ariaLabel={t('setAiModelId')}
                  placeholder="model-id"
                  onChange={(model) => updateConfig({ model })}
                />
              ) : (
                <input
                  id="set-ai-model"
                  className="set-input"
                  type="text"
                  value={config.model}
                  placeholder="model-id"
                  spellCheck={false}
                  onChange={(e) => updateConfig({ model: e.target.value })}
                />
              )}
            </div>
          )}
          {meta?.needsBaseUrl && thinkingField}

          {endpoint && (
            <>
              <div className="set-field">
                <div className="set-field-text">
                  <div className="set-field-stack">
                    <label className="set-field-label">{t('setAiApiProtocol')}</label>
                    <div className="set-field-desc">{t('setAiApiProtocolHint')}</div>
                  </div>
                </div>
                <Dropdown
                  className="set-dd"
                  value={endpoint.api ?? 'openai-compatible'}
                  ariaLabel={t('setAiApiProtocol')}
                  options={AI_CUSTOM_PROTOCOLS.map((api) => ({
                    value: api,
                    label: t(PROTOCOL_LABEL_KEYS[api]),
                  }))}
                  onPick={(api) => updateEndpointProfile({ api: api as AiCustomProtocol })}
                />
              </div>
              <div className="set-field set-ai-profile-field">
                <div className="set-field-text">
                  <div className="set-field-stack">
                    <label className="set-field-label">{t('setAiCompatTitle')}</label>
                    <div className="set-field-desc">{t('setAiCompatEchoHint')}</div>
                  </div>
                </div>
                <div className="set-ai-profile-switches">
                  <ProfileSwitch
                    label={t('setAiCompatOmitTemp')}
                    value={endpointCompat.omitTemperature}
                    onChange={(on) =>
                      updateEndpointProfile({
                        compat: applySwitch(endpointCompat, 'omitTemperature', on),
                      })
                    }
                    texts={{
                      on: t('setAiSwitchOn'),
                      off: t('setAiSwitchOff'),
                      auto: t('setAiSwitchAuto'),
                    }}
                  />
                  <ProfileSwitch
                    label={t('setAiCompatEchoReasoning')}
                    value={endpointCompat.echoReasoning}
                    onChange={(on) =>
                      updateEndpointProfile({
                        compat: applySwitch(endpointCompat, 'echoReasoning', on),
                      })
                    }
                    texts={{
                      on: t('setAiSwitchOn'),
                      off: t('setAiSwitchOff'),
                      auto: t('setAiSwitchAuto'),
                    }}
                  />
                  <ProfileSwitch
                    label={t('setAiCompatMaxCompletion')}
                    value={endpointCompat.useMaxCompletionTokens}
                    onChange={(on) =>
                      updateEndpointProfile({
                        compat: applySwitch(endpointCompat, 'useMaxCompletionTokens', on),
                      })
                    }
                    texts={{
                      on: t('setAiSwitchOn'),
                      off: t('setAiSwitchOff'),
                      auto: t('setAiSwitchAuto'),
                    }}
                  />
                  <div className="set-ai-profile-row">
                    <span className="set-ai-profile-label">{t('setAiCompatVision')}</span>
                    <Dropdown
                      className="set-dd"
                      value={endpointVision === undefined ? 'auto' : endpointVision ? 'yes' : 'no'}
                      ariaLabel={t('setAiCompatVision')}
                      options={[
                        { value: 'auto', label: t('setAiCompatVisionAuto') },
                        { value: 'yes', label: t('setAiCompatVisionYes') },
                        { value: 'no', label: t('setAiCompatVisionNo') },
                      ]}
                      onPick={(v) =>
                        updateEndpointProfile({
                          compat: applySwitch(
                            endpointCompat,
                            'vision',
                            v === 'auto' ? undefined : v === 'yes',
                          ),
                        })
                      }
                    />
                  </div>
                </div>
              </div>
              <ProfileBlobField
                fieldId="set-ai-endpoint-headers"
                label={t('setAiEndpointHeaders')}
                hint={t('setAiEndpointHeadersHint')}
                bad={t('setAiEndpointHeadersBad')}
                text={headersText}
                placeholder={'X-Tenant: office'}
                multiline
                onCommit={(text) => {
                  const headers = parseHeaderLines(text)
                  if (!headers) return false
                  updateEndpointProfile({ headers })
                  return true
                }}
              />
              <div className="set-field">
                <div className="set-field-text">
                  <div className="set-field-stack">
                    <label className="set-field-label" htmlFor="set-ai-endpoint-idle">
                      {t('setAiEndpointIdleTimeout')}
                    </label>
                    <div className="set-field-desc">{t('setAiEndpointIdleTimeoutHint')}</div>
                  </div>
                </div>
                <input
                  id="set-ai-endpoint-idle"
                  className="set-input set-num-input"
                  type="number"
                  min={1}
                  max={600}
                  step={10}
                  value={
                    endpoint.idleTimeoutMs === undefined
                      ? ''
                      : Math.round(endpoint.idleTimeoutMs / 1000)
                  }
                  placeholder="180"
                  onChange={(e) => {
                    const raw = e.target.value.trim()
                    if (!raw) {
                      clearEndpointProfileKey('idleTimeoutMs')
                      return
                    }
                    const seconds = Number.parseInt(raw, 10)
                    if (!Number.isFinite(seconds)) return
                    updateEndpointProfile({
                      idleTimeoutMs: Math.max(1, Math.min(600, seconds)) * 1000,
                    })
                  }}
                />
              </div>
              <div className="set-field">
                <div className="set-field-text">
                  <div className="set-field-stack">
                    <label className="set-field-label" htmlFor="set-ai-endpoint-key-env">
                      {t('setAiEndpointKeyEnv')}
                    </label>
                    <div className="set-field-desc">{t('setAiEndpointKeyEnvHint')}</div>
                  </div>
                </div>
                <input
                  id="set-ai-endpoint-key-env"
                  className="set-input"
                  type="text"
                  value={endpoint.apiKeyEnv ?? ''}
                  placeholder="GW_API_KEY"
                  spellCheck={false}
                  autoComplete="off"
                  onChange={(e) => {
                    const name = e.target.value.trim()
                    if (!name) {
                      clearEndpointProfileKey('apiKeyEnv')
                      return
                    }
                    updateEndpointProfile({ apiKeyEnv: name })
                  }}
                />
              </div>
              <ProfileBlobField
                fieldId="set-ai-endpoint-models"
                label={t('setAiEndpointModels')}
                hint={
                  probedProfilesRef.current?.length
                    ? t('setAiEndpointModelsProbed')
                    : t('setAiEndpointModelsHint')
                }
                bad={t('setAiEndpointModelsBad')}
                text={modelsText}
                placeholder={MODEL_DECLARATION_PLACEHOLDER}
                multiline
                onCommit={(text) => {
                  if (!text.trim()) {
                    clearEndpointProfileKey('modelProfiles')
                    return true
                  }
                  try {
                    const parsed = JSON.parse(text)
                    if (!Array.isArray(parsed)) return false
                    updateEndpointProfile({
                      modelProfiles: parsed as AiCustomEndpoint['modelProfiles'],
                    })
                    return true
                  } catch {
                    return false
                  }
                }}
              />
            </>
          )}
        </>
      ) : null}
      <div className="set-field">
        <div className="set-field-text">
          <div className="set-field-stack">
            <label className="set-field-label" htmlFor="set-ai-max-tokens">
              {t('setAiMaxTokens')}
            </label>
            <div className="set-field-desc">{t('setAiMaxTokensDesc')}</div>
          </div>
        </div>
        <input
          id="set-ai-max-tokens"
          className="set-input"
          type="number"
          min={MIN_MAX_OUTPUT_TOKENS}
          max={MAX_MAX_OUTPUT_TOKENS}
          step={1024}
          value={maxTokensDraft ?? String(settings.maxOutputTokens ?? DEFAULT_MAX_OUTPUT_TOKENS)}
          onChange={(e) => setMaxTokensDraft(e.target.value)}
          onBlur={commitMaxTokens}
        />
      </div>
      <div className="set-field">
        <div className="set-field-text">
          <div className="set-field-stack">
            <div className="set-field-label">{t('setAiOneDeskTools')}</div>
            <div className="set-field-desc">{t('setAiOneDeskToolsDesc')}</div>
          </div>
        </div>
        {/* locked on with the onedesk provider — chat runs through onedesk anyway */}
        <button
          className="set-switch"
          role="switch"
          aria-checked={settings.onedeskToolsEnabled !== false}
          aria-label={t('setAiOneDeskTools')}
          disabled={isOneDesk}
          onClick={() => {
            setSettings({
              ...settings,
              onedeskToolsEnabled: settings.onedeskToolsEnabled === false,
            })
            touch()
          }}
        />
      </div>
      {/* second card: the proofread pass gets its own settings block */}
      <div className="set-config-block">
        <div className="set-config-head">
          <div className="set-field-stack">
            <div className="set-field-label">{t('setAiProofreadTitle')}</div>
            <div className="set-field-desc">{t('setAiProofreadDesc')}</div>
          </div>
        </div>
        <div className="set-pane-actions">
          <AiStatusPill
            status={
              proofreadTesting
                ? { kind: 'testing', text: t('setAiTesting') }
                : proofreadTestResult
                  ? proofreadTestResult.ok
                    ? { kind: 'ok', text: t('setAiTestOk') }
                    : { kind: 'err', text: testErrorText(proofreadTestResult.error) }
                  : null
            }
          />
          <button
            className="set-btn"
            disabled={proofreadTesting || !(settings.proofread?.baseUrl ?? '').trim()}
            onClick={testProofread}
          >
            {t('setAiTest')}
          </button>
        </div>
        <div className="set-field">
          <div className="set-field-text">
            <div className="set-field-stack">
              <label className="set-field-label" htmlFor="set-ai-proofread-url">
                {t('setAiProofreadUrl')}
              </label>
            </div>
          </div>
          <input
            id="set-ai-proofread-url"
            className="set-input"
            type="text"
            value={settings.proofread?.baseUrl ?? ''}
            placeholder="https://langfixer.jiulu.ltd"
            spellCheck={false}
            autoComplete="off"
            onChange={(e) => {
              setSettings({
                ...settings,
                proofread: {
                  ...settings.proofread,
                  baseUrl: e.target.value.trim(),
                  token: settings.proofread?.token ?? '',
                },
              })
              touch()
            }}
          />
        </div>
        <div className="set-field">
          <div className="set-field-text">
            <div className="set-field-stack">
              <label className="set-field-label" htmlFor="set-ai-proofread-token">
                {t('setAiProofreadToken')}
              </label>
            </div>
          </div>
          <input
            id="set-ai-proofread-token"
            className="set-input"
            type="password"
            value={settings.proofread?.token ?? ''}
            placeholder="lf_…"
            spellCheck={false}
            autoComplete="off"
            onChange={(e) => {
              setSettings({
                ...settings,
                proofread: {
                  ...settings.proofread,
                  baseUrl: settings.proofread?.baseUrl ?? '',
                  token: e.target.value.trim(),
                },
              })
              touch()
            }}
          />
        </div>
        <div className="set-field">
          <div className="set-field-text">
            <div className="set-field-stack">
              <div className="set-field-label">{t('setAiProofreadDeepScan')}</div>
              <div className="set-field-desc">{t('setAiProofreadDeepScanDesc')}</div>
            </div>
          </div>
          {/* absent means on: only an explicit false in ai-settings.json turns this off */}
          <button
            className="set-switch"
            role="switch"
            aria-checked={settings.proofread?.deepScan !== false}
            aria-label={t('setAiProofreadDeepScan')}
            onClick={() => {
              setSettings({
                ...settings,
                proofread: {
                  ...settings.proofread,
                  baseUrl: settings.proofread?.baseUrl ?? '',
                  token: settings.proofread?.token ?? '',
                  deepScan: settings.proofread?.deepScan === false,
                },
              })
              touch()
            }}
          />
        </div>
        <div className="set-field">
          <div className="set-field-text">
            <div className="set-field-stack">
              <div className="set-field-label">{t('setAiProofreadRecheck')}</div>
              <div className="set-field-desc">{t('setAiProofreadRecheckDesc')}</div>
            </div>
          </div>
          <button
            className="set-switch"
            role="switch"
            aria-checked={settings.proofread?.aiRecheck !== false}
            aria-label={t('setAiProofreadRecheck')}
            onClick={() => {
              setSettings({
                ...settings,
                proofread: {
                  ...settings.proofread,
                  baseUrl: settings.proofread?.baseUrl ?? '',
                  token: settings.proofread?.token ?? '',
                  aiRecheck: settings.proofread?.aiRecheck === false,
                },
              })
              touch()
            }}
          />
        </div>
      </div>

      {/* third card: the PDF parse backend for the proofread chain. The
          baseUrl+token pair follows the proofread card's pattern; the MinerU
          adapter itself lands in phase two — until then mineru falls back to
          the local parse inside @onedesk/pdf-parse. */}
      <div className="set-config-block">
        <div className="set-config-head">
          <div className="set-field-stack">
            <div className="set-field-label">{t('setPdfParseTitle')}</div>
            <div className="set-field-desc">{t('setPdfParseDesc')}</div>
          </div>
        </div>
        <div className="set-field">
          <div className="set-field-text">
            <div className="set-field-stack">
              <div className="set-field-label">{t('setPdfParseBackend')}</div>
            </div>
          </div>
          <div className="set-pane-actions">
            <button
              className={`set-btn${(settings.pdfParse?.backend ?? 'local') === 'local' ? ' primary' : ''}`}
              aria-pressed={(settings.pdfParse?.backend ?? 'local') === 'local'}
              onClick={() => {
                setSettings({
                  ...settings,
                  pdfParse: { ...(settings.pdfParse ?? {}), backend: 'local' },
                })
                touch()
              }}
            >
              {t('setPdfParseBackendLocal')}
            </button>
            <button
              className={`set-btn${settings.pdfParse?.backend === 'mineru' ? ' primary' : ''}`}
              aria-pressed={settings.pdfParse?.backend === 'mineru'}
              onClick={() => {
                setSettings({
                  ...settings,
                  pdfParse: { ...(settings.pdfParse ?? {}), backend: 'mineru' },
                })
                touch()
              }}
            >
              {t('setPdfParseBackendMineru')}
            </button>
          </div>
        </div>
        {settings.pdfParse?.backend === 'mineru' && (
          <>
            <div className="set-field">
              <div className="set-field-text">
                <div className="set-field-stack">
                  <label className="set-field-label" htmlFor="set-pdf-parse-mineru-url">
                    {t('setPdfParseMineruUrl')}
                  </label>
                </div>
              </div>
              <input
                id="set-pdf-parse-mineru-url"
                className="set-input"
                type="text"
                value={settings.pdfParse?.mineru?.baseUrl ?? ''}
                placeholder="http://127.0.0.1:8720"
                spellCheck={false}
                autoComplete="off"
                onChange={(e) => {
                  setSettings({
                    ...settings,
                    pdfParse: {
                      ...(settings.pdfParse ?? { backend: 'mineru' }),
                      mineru: {
                        baseUrl: e.target.value.trim(),
                        token: settings.pdfParse?.mineru?.token ?? '',
                      },
                    },
                  })
                  touch()
                }}
              />
            </div>
            <div className="set-field">
              <div className="set-field-text">
                <div className="set-field-stack">
                  <label className="set-field-label" htmlFor="set-pdf-parse-mineru-token">
                    {t('setPdfParseMineruToken')}
                  </label>
                </div>
              </div>
              <input
                id="set-pdf-parse-mineru-token"
                className="set-input"
                type="password"
                value={settings.pdfParse?.mineru?.token ?? ''}
                placeholder="lf_…"
                spellCheck={false}
                autoComplete="off"
                onChange={(e) => {
                  setSettings({
                    ...settings,
                    pdfParse: {
                      ...(settings.pdfParse ?? { backend: 'mineru' }),
                      mineru: {
                        baseUrl: settings.pdfParse?.mineru?.baseUrl ?? '',
                        token: e.target.value.trim(),
                      },
                    },
                  })
                  touch()
                }}
              />
            </div>
          </>
        )}
      </div>
    </>
  )
}

type Capability = 'image' | 'analysis' | 'video' | 'search'
/** a tested block: the four capabilities plus the decision-model reranker of the local file search */
type TestedBlock = Capability | 'rerank'
/** where an outside entry point (e.g. the home list's rerank button) lands when it opens the modal */
export interface SettingsTarget {
  section: SectionId
  block?: TestedBlock
}
type TestResult = { ok: boolean; error?: string }

/** Jev routes first (OpenRouter is the default), then the other decision-model servers */
const DECISION_ENDPOINTS: { value: DecisionEndpoint; label: string }[] = [
  { value: 'openrouter', label: 'Jev (OpenRouter)' },
  { value: 'direct', label: 'Jev (TypeSafe API)' },
  { value: 'perplexity', label: 'Perplexity (v1 27B)' },
  { value: 'perplexity-v12', label: 'Perplexity (v1.2)' },
  { value: 'perplexity-flash', label: 'Perplexity (Flash v1.2)' },
  { value: 'liquid', label: 'Liquid AI (d1)' },
  { value: 'liquid-ultra', label: 'Liquid AI (d1-ultra)' },
  { value: 'openai', label: 'OpenAI (gpt-6-luna)' },
  { value: 'gemini', label: 'Google (gemini-decision-1)' },
  { value: 'cloudflare', label: 'Cloudflare (Clef)' },
  { value: 'cloudflare-flash', label: 'Cloudflare (Clef-flash)' },
  { value: 'kev', label: 'Kev (local)' },
  { value: 'rizzo', label: 'Rizzo Flow (local)' },
  { value: 'custom', label: 'Custom (/v1/systemone)' },
]

/**
 * AI media & search pane, one block per capability — web search, image
 * generation, image analysis, video analysis — each with the same
 * provider / model / key / base URL rows as the AI Model pane. A vendor's key
 * and base URL are stored once and shared by every block that picks it.
 * Saved into the same ai-settings.json as the chat provider.
 */
function AiMediaPane({
  t,
  onFileSearchChange,
  focusBlock,
}: {
  t: TFunc
  onFileSearchChange?: () => void
  focusBlock?: TestedBlock
}) {
  const [mediaCatalog] = useState<AiMediaProviderMeta[]>(
    () => window.aiOffice.getAiMediaProviders?.() ?? [],
  )
  const [searchCatalog] = useState<AiSearchProviderMeta[]>(
    () => window.aiOffice.getAiSearchProviders?.() ?? [],
  )
  const [settings, setSettings] = useState<AiSettings | null>(null)
  const [fileSearch, setFileSearchState] = useState<FileSearchSettings | null>(null)
  const [dirty, setDirty] = useState(false)
  const [saved, setSaved] = useState(false)
  const [testing, setTesting] = useState(false)
  const [testResults, setTestResults] = useState<Partial<Record<TestedBlock, TestResult>> | null>(
    null,
  )
  const focused = useRef(false)
  const scrollToFocused = (el: HTMLDivElement | null) => {
    if (!el || focused.current) return
    focused.current = true
    el.scrollIntoView({ block: 'start' })
  }

  const dirtyRef = useRef(dirty)
  dirtyRef.current = dirty
  const testSeqRef = useRef(0)
  useEffect(() => {
    let alive = true
    const load = () => {
      void window.aiOffice.getAiSettings?.().then((s) => {
        if (!alive || !s) return
        testSeqRef.current += 1
        setTesting(false)
        setTestResults(null)
        setSaved(false)
        setSettings(s)
      })
    }
    load()
    void window.aiOffice.getFileSearchSettings?.().then((v) => {
      if (alive && v) setFileSearchState(v)
    })
    // this pane saves the whole file too: follow chip switches while clean
    const off = window.aiOffice.onAiSettingsChanged?.(() => {
      if (!dirtyRef.current) load()
    })
    return () => {
      alive = false
      off?.()
    }
  }, [])

  if (!settings?.media || !settings.search) return null
  const media: AiMediaSettings = settings.media
  const search: AiSearchSettings = settings.search

  const touch = () => {
    setDirty(true)
    setSaved(false)
    setTestResults(null)
  }
  const setMedia = (next: AiMediaSettings) => {
    setSettings({ ...settings, media: next })
    touch()
  }
  const setSearch = (next: AiSearchSettings) => {
    setSettings({ ...settings, search: next })
    touch()
  }
  const setFileSearch = (next: FileSearchSettings) => {
    setFileSearchState(next)
    touch()
  }
  const mediaConfigOf = (id: AiMediaProviderId) => {
    const meta = mediaCatalog.find((m) => m.id === id)
    return (
      media.providers[id] ?? {
        apiKey: '',
        imageModel: meta?.defaultImageModel ?? '',
        analysisModel: meta?.defaultAnalysisModel ?? '',
      }
    )
  }
  const updateMediaConfig = (
    id: AiMediaProviderId,
    patch: Partial<AiMediaSettings['providers'][AiMediaProviderId]>,
  ) =>
    setMedia({
      ...media,
      providers: { ...media.providers, [id]: { ...mediaConfigOf(id), ...patch } },
    })

  const save = () => {
    Promise.all([
      window.aiOffice.setAiSettings?.(settings),
      fileSearch ? window.aiOffice.setFileSearchSettings?.(fileSearch) : undefined,
    ])
      .then(() => {
        setDirty(false)
        setSaved(true)
        onFileSearchChange?.()
      })
      .catch((error) => {
        window.alert(error instanceof Error ? error.message : String(error))
      })
  }
  // every block reports its own verdict; blocks sharing a vendor share that vendor's one check
  const test = async () => {
    const seq = ++testSeqRef.current
    setTesting(true)
    setTestResults(null)
    const results: Partial<Record<TestedBlock, TestResult>> = {}
    const fallback: TestResult = { ok: true }
    const vendorChecks = new Map<AiMediaProviderId, Promise<TestResult>>()
    const vendorCheck = (id: AiMediaProviderId) => {
      let pending = vendorChecks.get(id)
      if (!pending) {
        pending =
          window.aiOffice.testAiMediaSettings?.({ provider: id, config: mediaConfigOf(id) }) ??
          Promise.resolve(fallback)
        vendorChecks.set(id, pending)
      }
      return pending
    }
    const blocks: [TestedBlock, () => Promise<TestResult>][] = [
      [
        'search',
        () =>
          window.aiOffice.testAiSearchSettings?.({
            provider: search.provider,
            apiKey:
              search.provider === 'onedesk'
                ? ''
                : (search.providers[search.provider]?.apiKey ?? ''),
          }) ?? Promise.resolve(fallback),
      ],
      ['image', () => vendorCheck(media.imageProvider)],
      ['analysis', () => vendorCheck(media.analysisProvider)],
      ['video', () => vendorCheck(media.videoAnalysisProvider)],
    ]
    if (fileSearch?.rerank) {
      blocks.push([
        'rerank',
        () => window.aiOffice.testFileSearchRerank?.(fileSearch) ?? Promise.resolve(fallback),
      ])
    }
    await Promise.all(
      blocks.map(async ([block, run]) => {
        try {
          results[block] = await run()
        } catch (error) {
          results[block] = {
            ok: false,
            error: error instanceof Error ? error.message : String(error),
          }
        }
      }),
    )
    if (seq !== testSeqRef.current) return
    setTestResults(results)
    setTesting(false)
  }

  const blockLabel = (block: TestedBlock) =>
    block === 'search'
      ? t('setAiCapSearch')
      : block === 'image'
        ? t('setAiCapImage')
        : block === 'analysis'
          ? t('setAiCapAnalysis')
          : block === 'video'
            ? t('setAiCapVideo')
            : t('setAiCapFileSearch')
  const blockProvider = (block: TestedBlock) => {
    if (block === 'rerank')
      return DECISION_ENDPOINTS.find((e) => e.value === fileSearch?.endpoint)?.label ?? ''
    if (block === 'search')
      return searchCatalog.find((m) => m.id === search.provider)?.label ?? search.provider
    const id =
      block === 'image'
        ? media.imageProvider
        : block === 'video'
          ? media.videoAnalysisProvider
          : media.analysisProvider
    return mediaCatalog.find((m) => m.id === id)?.label ?? id
  }
  const blockStatus = (block: TestedBlock): AiStatus | null => {
    if (testing) return { kind: 'testing', text: t('setAiTesting') }
    const r = testResults?.[block]
    if (!r) return null
    return r.ok
      ? { kind: 'ok', text: t('setAiTestOk') }
      : { kind: 'err', text: r.error || t('setAiTestFail') }
  }
  const subhead = (block: TestedBlock, title: string) => (
    <div className="set-pane-subhead" ref={block === focusBlock ? scrollToFocused : undefined}>
      <h4 className="set-pane-subtitle">{title}</h4>
      <AiStatusPill status={blockStatus(block)} />
    </div>
  )
  const failed = testResults
    ? (Object.keys(testResults) as TestedBlock[]).filter((b) => !testResults[b]?.ok)
    : []
  const headStatus: AiStatus | null = testing
    ? { kind: 'testing', text: t('setAiTesting') }
    : testResults
      ? failed.length === 0
        ? { kind: 'ok', text: t('setAiTestOk') }
        : {
            kind: 'err',
            text: `${blockLabel(failed[0]!)} · ${blockProvider(failed[0]!)}: ${testResults[failed[0]!]?.error || t('setAiTestFail')}`,
          }
      : saved
        ? { kind: 'ok', text: t('setAiSaved') }
        : null

  const providerRow = (
    label: string,
    value: string,
    options: { id: string; label: string }[],
    onPick: (id: string) => void,
  ) => (
    <div className="set-field">
      <div className="set-field-text">
        <label className="set-field-label">{t('setAiProvider')}</label>
      </div>
      <Dropdown
        className="set-dd"
        value={value}
        ariaLabel={label}
        options={options.map((c) => ({
          value: c.id,
          label: c.label,
          render: (
            <>
              <ProviderLogo id={c.id} />
              {c.label}
            </>
          ),
        }))}
        onPick={onPick}
      />
    </div>
  )

  const modelRow = (
    id: string,
    models: string[],
    fallback: string,
    value: string,
    onChange: (v: string) => void,
  ) => (
    <div className="set-field">
      <div className="set-field-text">
        <label className="set-field-label" htmlFor={id}>
          {t('setAiModelId')}
        </label>
      </div>
      {models.length > 0 ? (
        <Dropdown
          className="set-dd"
          value={value || fallback}
          ariaLabel={t('setAiModelId')}
          options={models.map((m) => ({ value: m, label: m }))}
          onPick={onChange}
        />
      ) : (
        <input
          id={id}
          className="set-input"
          type="text"
          value={value}
          placeholder="model-id"
          spellCheck={false}
          onChange={(e) => onChange(e.target.value)}
        />
      )}
    </div>
  )

  const keyRow = (
    id: string,
    value: string,
    placeholder: string,
    onChange: (v: string) => void,
  ) => (
    <div className="set-field">
      <div className="set-field-text">
        <div className="set-field-stack">
          <label className="set-field-label" htmlFor={id}>
            {t('setAiApiKey')}
          </label>
          <div className="set-field-desc">{t('setAiKeyHint')}</div>
        </div>
      </div>
      <input
        id={id}
        className="set-input"
        type="password"
        value={value}
        placeholder={placeholder}
        spellCheck={false}
        autoComplete="off"
        onChange={(e) => onChange(e.target.value.trim())}
      />
    </div>
  )

  /** a plain text row with an i18n label; used for the decision-endpoint extra fields */
  const textRow = (
    id: string,
    labelKey: StringKey,
    value: string,
    placeholder: string,
    onChange: (v: string) => void,
  ) => (
    <div className="set-field">
      <div className="set-field-text">
        <div className="set-field-stack">
          <label className="set-field-label" htmlFor={id}>
            {t(labelKey)}
          </label>
        </div>
      </div>
      <input
        id={id}
        className="set-input"
        type="text"
        value={value}
        placeholder={placeholder}
        spellCheck={false}
        autoComplete="off"
        onChange={(e) => onChange(e.target.value.trim())}
      />
    </div>
  )

  const baseUrlRow = (
    id: string,
    meta: AiMediaProviderMeta,
    value: string,
    onChange: (v: string) => void,
  ) => (
    <div className="set-field">
      <div className="set-field-text">
        <div className="set-field-stack">
          <label className="set-field-label" htmlFor={id}>
            {t('setAiBaseUrl')}
          </label>
          {!meta.needsBaseUrl && <div className="set-field-desc">{t('setAiBaseUrlHint')}</div>}
        </div>
      </div>
      <input
        id={id}
        className="set-input"
        type="text"
        value={value}
        placeholder={meta.needsBaseUrl ? 'https://…/v1' : meta.defaultBaseUrl}
        spellCheck={false}
        onChange={(e) => onChange(e.target.value.trim())}
      />
    </div>
  )

  /** one media block: provider → model → key → base URL (key/base URL shared per vendor) */
  const mediaBlock = (cap: Exclude<Capability, 'search'>) => {
    const title =
      cap === 'image'
        ? t('setAiCapImage')
        : cap === 'analysis'
          ? t('setAiCapAnalysis')
          : t('setAiCapVideo')
    const options = mediaCatalog.filter((m) =>
      cap === 'image'
        ? !!m.imageProtocol
        : cap === 'video'
          ? !!m.analysisProtocol && m.videoAnalysis
          : !!m.analysisProtocol,
    )
    const current =
      cap === 'image'
        ? media.imageProvider
        : cap === 'video'
          ? media.videoAnalysisProvider
          : media.analysisProvider
    const meta = options.find((m) => m.id === current) ?? options[0]!
    const id = meta.id
    const config = mediaConfigOf(id)
    const pick = (next: string) => {
      const p = next as AiMediaProviderId
      setMedia(
        cap === 'image'
          ? { ...media, imageProvider: p }
          : cap === 'video'
            ? { ...media, videoAnalysisProvider: p }
            : { ...media, analysisProvider: p },
      )
    }
    const modelField = cap === 'image' ? 'imageModel' : 'analysisModel'
    return (
      <section key={cap}>
        {subhead(cap, title)}
        {providerRow(title, id, options, pick)}
        <div className="set-field-desc set-ai-note">
          {id === 'onedesk' ? t('setAiMediaOneDeskHint') : meta.description}
        </div>
        {id !== 'onedesk' && (
          <>
            {modelRow(
              `set-ai-${cap}-model`,
              cap === 'image' ? meta.imageModels : meta.analysisModels,
              cap === 'image' ? meta.defaultImageModel : meta.defaultAnalysisModel,
              config[modelField],
              (m) => updateMediaConfig(id, { [modelField]: m }),
            )}
            {keyRow(`set-ai-${cap}-key`, config.apiKey, meta.keyPlaceholder, (v) =>
              updateMediaConfig(id, { apiKey: v }),
            )}
            {baseUrlRow(`set-ai-${cap}-base-url`, meta, config.baseUrl ?? '', (v) =>
              updateMediaConfig(id, { baseUrl: v }),
            )}
          </>
        )}
      </section>
    )
  }

  const searchMeta = searchCatalog.find((m) => m.id === search.provider)
  const searchKey =
    search.provider === 'onedesk' ? '' : (search.providers[search.provider]?.apiKey ?? '')

  return (
    <>
      <div className="set-pane-head">
        <h3 className="set-pane-title">{t('setSecAiMedia')}</h3>
        <div className="set-pane-actions">
          <AiStatusPill status={headStatus} />
          <button className="set-btn" disabled={testing} onClick={() => void test()}>
            {t('setAiTest')}
          </button>
          <button className="set-btn primary" disabled={!dirty} onClick={save}>
            {t('setAiSave')}
          </button>
        </div>
      </div>
      <div className="set-field-desc set-ai-note">{t('setAiSharedKeyHint')}</div>
      <section>
        {subhead('search', t('setAiCapSearch'))}
        {providerRow(t('setAiCapSearch'), search.provider, searchCatalog, (v) =>
          setSearch({ ...search, provider: v as AiSearchSettings['provider'] }),
        )}
        <div className="set-field-desc set-ai-note">
          {search.provider === 'onedesk'
            ? t('setAiSearchOneDeskHint')
            : search.provider === 'parallel'
              ? t('setAiSearchParallelHint')
              : search.provider === 'keenable'
                ? t('setAiSearchKeenableHint')
                : search.provider === 'serply'
                  ? t('setAiSearchSerplyHint')
                  : search.provider === 'searchapi'
                    ? t('setAiSearchSearchApiHint')
                    : searchMeta?.imageSearch
                      ? t('setAiSearchSerperHint')
                      : t('setAiSearchTavilyHint')}
        </div>
        {search.provider !== 'onedesk' &&
          keyRow('set-ai-search-key', searchKey, searchMeta?.keyPlaceholder ?? 'API Key', (v) =>
            setSearch({
              ...search,
              providers: { ...search.providers, [search.provider]: { apiKey: v } },
            }),
          )}
      </section>
      {fileSearch && (
        <section>
          {subhead('rerank', t('setAiCapFileSearch'))}
          <div className="set-field">
            <div className="set-field-text">
              <div className="set-field-stack">
                <div className="set-field-label">{t('setSearchRerank')}</div>
                <div className="set-field-desc">{t('setSearchRerankDesc')}</div>
              </div>
            </div>
            <button
              className="set-switch"
              role="switch"
              aria-checked={fileSearch.rerank}
              aria-label={t('setSearchRerank')}
              onClick={() => setFileSearch({ ...fileSearch, rerank: !fileSearch.rerank })}
            />
          </div>
          {fileSearch.rerank && (
            <>
              <div className="set-field">
                <div className="set-field-text">
                  <label className="set-field-label">{t('setSearchRerankEndpoint')}</label>
                </div>
                <Dropdown
                  className="set-dd"
                  value={fileSearch.endpoint}
                  ariaLabel={t('setSearchRerankEndpoint')}
                  options={DECISION_ENDPOINTS}
                  onPick={(v) => setFileSearch({ ...fileSearch, endpoint: v as DecisionEndpoint })}
                />
              </div>
              {keyRow(
                'set-search-jev-key',
                fileSearch.keys[fileSearch.endpoint],
                fileSearch.endpoint === 'openrouter' ? 'sk-or-…' : 'API Key',
                (v) =>
                  setFileSearch({
                    ...fileSearch,
                    keys: { ...fileSearch.keys, [fileSearch.endpoint]: v },
                  }),
              )}
              {fileSearch.endpoint === 'custom' && (
                <>
                  {textRow(
                    'set-search-jev-url',
                    'setSearchRerankCustomUrl',
                    fileSearch.customBaseUrl,
                    'http://127.0.0.1:8009/v1/systemone',
                    (v) => setFileSearch({ ...fileSearch, customBaseUrl: v }),
                  )}
                  {textRow(
                    'set-search-jev-model',
                    'setSearchRerankCustomModel',
                    fileSearch.customModel,
                    'kev-latest',
                    (v) => setFileSearch({ ...fileSearch, customModel: v }),
                  )}
                </>
              )}
              {isCloudflareEndpoint(fileSearch.endpoint) &&
                textRow(
                  'set-search-jev-account',
                  'setSearchRerankAccount',
                  fileSearch.cloudflareAccountId,
                  '',
                  (v) => setFileSearch({ ...fileSearch, cloudflareAccountId: v }),
                )}
              {fileSearch.endpoint === 'cloudflare' && (
                <>
                  {textRow(
                    'set-search-jev-cf-model',
                    'setSearchRerankCustomModel',
                    fileSearch.cloudflareModel,
                    '@cf/cloudflare/clef',
                    (v) => setFileSearch({ ...fileSearch, cloudflareModel: v }),
                  )}
                </>
              )}
            </>
          )}
        </section>
      )}
      {mediaBlock('image')}
      {mediaBlock('analysis')}
      {mediaBlock('video')}
    </>
  )
}

interface AiStatus {
  kind: 'testing' | 'ok' | 'err'
  text: string
}

/** colored feedback pill in the AI pane header: spinner while testing, then success/error */
function AiStatusPill({ status }: { status: AiStatus | null }) {
  if (!status) return null
  return (
    <span
      className={`set-ai-status ${status.kind}`}
      role="status"
      // error text (HTTP body, network message) can be long — full text via native tooltip
      title={status.kind === 'err' ? status.text : undefined}
    >
      {status.kind === 'testing' ? (
        <span className="set-ai-spin" aria-hidden="true" />
      ) : status.kind === 'ok' ? (
        <svg
          className="set-ai-status-icon"
          width="14"
          height="14"
          viewBox="0 0 14 14"
          aria-hidden="true"
        >
          <circle cx="7" cy="7" r="6.3" fill="currentColor" opacity="0.16" />
          <path
            d="M4.2 7.3l1.9 1.9 3.7-4.3"
            stroke="currentColor"
            strokeWidth="1.5"
            strokeLinecap="round"
            strokeLinejoin="round"
            fill="none"
          />
        </svg>
      ) : (
        <svg
          className="set-ai-status-icon"
          width="14"
          height="14"
          viewBox="0 0 14 14"
          aria-hidden="true"
        >
          <circle cx="7" cy="7" r="6.3" fill="currentColor" opacity="0.16" />
          <path d="M7 3.8v3.9" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" />
          <circle cx="7" cy="10.1" r="1" fill="currentColor" />
        </svg>
      )}
      <span className="set-ai-status-text">{status.text}</span>
    </span>
  )
}

export interface SettingsModalProps {
  status: AccountStatus | null
  loggingOut: boolean
  /** browser sign-in in progress (spinner shows on the account entry) */
  loginWaiting: boolean
  /** device auth URL while waiting — rescue actions when the browser did not auto-open */
  loginUrl: string | null
  urlCopied: boolean
  /** why the last sign-in did not finish (timeout, network…), shown on the account page */
  loginErrorText?: string | null
  onOpenLoginUrl: () => void
  onCopyLoginUrl: () => void
  onClose: () => void
  /** the decision-model search settings were saved; the home search re-judges or drops its current order */
  onFileSearchChange?: () => void
  /** closes the modal and launches the OneDesk login flow (progress shows on the account entry) */
  onLogin: () => void
  onLogout: () => void
  /** an installed skill is older than the bundled one: dot on the Integrations entry */
  skillUpdateDue?: boolean
  onSkillUpdateDue?: (due: boolean) => void
  /** open on this section / block instead of the account page */
  target?: SettingsTarget | null
}

export function SettingsModal({
  status,
  loggingOut,
  loginWaiting,
  loginUrl,
  urlCopied,
  loginErrorText = null,
  onOpenLoginUrl,
  onCopyLoginUrl,
  onClose,
  onFileSearchChange,
  onLogin,
  onLogout,
  skillUpdateDue: updateDue = false,
  onSkillUpdateDue,
  target,
}: SettingsModalProps) {
  const { lang, setLang, t } = useI18n()
  const [section, setSection] = useState<SectionId>(
    target?.section ?? (SHOW_ACCOUNT_SECTION ? 'account' : 'general'),
  )
  const navRef = useRef<HTMLElement | null>(null)
  const navPill = useSlidingIndicator(navRef, '.set-nav-item.active', section)
  useEffect(() => {
    if (target) setSection(target.section)
  }, [target])
  const [theme, setTheme] = useState<UiTheme>('system')
  const [docTheme, setDocTheme] = useState<DocTheme>('follow')
  /** Explorer "Open with" listing (Windows); null until the shell answers, and the field stays hidden when unavailable */
  const [fileAssoc, setFileAssoc] = useState<FileAssociationsState | null>(null)
  /** app-wide measurement unit; null until the shell answers */
  const [unitState, setUnitState] = useState<MeasurementUnitState | null>(null)
  const [csvLimitMb, setCsvLimitMb] = useState(CSV_IMPORT_DEFAULT_LIMIT_MB)
  const [saveDir, setSaveDir] = useState('')
  const [autoSaveOn, setAutoSaveOn] = useState(false)
  const [tabSleepOn, setTabSleepOn] = useState(true)
  const [restoreSessionOn, setRestoreSessionOn] = useState(true)
  const [excludedFolders, setExcludedFoldersList] = useState<string[]>([])
  const [autoUpdateCheckOn, setAutoUpdateCheckOn] = useState(true)
  const [silentInstallOn, setSilentInstallOn] = useState(false)
  const [defaultApp, setDefaultApp] = useState<DefaultAppStatus | null>(null)
  const [defaultAppBusy, setDefaultAppBusy] = useState(false)
  const [defaultAppFailed, setDefaultAppFailed] = useState(false)
  const [aiPrefs, setAiPrefs] = useState<AiPanelPrefs>(DEFAULT_AI_PANEL_PREFS)
  const [authorName, setAuthorName] = useState<AuthorNameSetting>({ value: '', fallback: '' })
  const [legacyImportPrompt, setLegacyImportPrompt] = useState(true)
  const [pdfDefaultZoom, setPdfDefaultZoom] = useState<PdfDefaultZoom>('width')
  const [channel, setChannel] = useState<'stable' | 'beta'>('stable')
  const [appVersion, setAppVersion] = useState('')
  const [githubStars, setGithubStars] = useState<number | null>(null)
  const [updateState, setUpdateState] = useState<UpdateUiState | null>(null)

  useEffect(() => {
    let alive = true
    void window.aiOffice.getTheme?.().then((th) => {
      if (alive) setTheme(th)
    })
    void window.aiOffice.getDocumentTheme?.().then((th) => {
      if (alive) setDocTheme(th)
    })
    void window.aiOffice
      .getMeasurementUnit?.()
      .then((state) => {
        if (alive) setUnitState(state)
      })
      .catch(() => undefined)
    void window.aiOffice.getDefaultSaveDir?.().then((dir) => {
      if (alive && dir) setSaveDir(dir)
    })
    void window.aiOffice
      .getFileAssociations?.()
      .then((state) => {
        if (alive) setFileAssoc(state)
      })
      .catch(() => undefined)
    void window.aiOffice.getAutoSaveDefault?.().then((v) => {
      if (alive) setAutoSaveOn(v.on)
    })
    void window.aiOffice.getTabSleepEnabled?.().then((on) => {
      if (alive) setTabSleepOn(on)
    })
    void window.aiOffice.getCsvImportLimit?.().then((mb) => {
      if (alive && mb > 0) setCsvLimitMb(mb)
    })
    void window.aiOffice.getRestoreLastSession?.().then((on) => {
      if (alive) setRestoreSessionOn(on)
    })
    void window.aiOffice.getExcludedFolders?.().then((list) => {
      if (alive) setExcludedFoldersList(list ?? [])
    })
    void window.aiOffice.getDefaultAppStatus?.().then((st) => {
      if (alive) setDefaultApp(st)
    })
    void window.aiOffice.getAiPanelPrefs?.().then((prefs) => {
      if (alive) setAiPrefs(prefs)
    })
    void window.aiOffice.getLegacyImportPrompt?.().then((v) => {
      if (alive) setLegacyImportPrompt(v)
    })
    void window.aiOffice.getPdfDefaultZoom?.().then((v) => {
      if (alive) setPdfDefaultZoom(v)
    })
    void window.aiOffice.getAuthorName?.().then((v) => {
      if (alive) setAuthorName(v)
    })
    void window.aiOffice.getUpdateChannel?.().then((ch) => {
      if (alive) setChannel(ch)
    })
    void window.aiOffice.getAutoUpdateCheck?.().then((on) => {
      if (alive) setAutoUpdateCheckOn(on)
    })
    void window.aiOffice.getSilentInstallUpdate?.().then((on) => {
      if (alive) setSilentInstallOn(on)
    })
    void window.aiOffice.getAppVersion?.().then((v) => {
      if (alive && v) setAppVersion(v)
    })
    // a rejected invoke (main process not ready, a shell whose preload does
    // not expose the channel) must not surface as an unhandled rejection;
    // without a known state the About row simply stays hidden
    void window.aiOffice
      .getUpdateState?.()
      .then((s) => {
        if (alive) setUpdateState(s)
      })
      .catch(() => undefined)
    void window.aiOffice.githubStars?.().then((n) => {
      if (alive && n !== null) setGithubStars(n)
    })
    return () => {
      alive = false
    }
  }, [])

  // live update state: the About row offers the update as soon as one is known
  useEffect(() => {
    const off = window.aiOffice.onUpdateStateChanged?.((s) => setUpdateState(s))
    return () => off?.()
  }, [])

  useEffect(() => {
    const handler = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose()
    }
    window.addEventListener('keydown', handler)
    return () => window.removeEventListener('keydown', handler)
  }, [onClose])

  const applyTheme = (next: UiTheme) => {
    setTheme(next)
    void window.aiOffice.setTheme(next)
    if (next === 'system') document.documentElement.removeAttribute('data-theme')
    else document.documentElement.setAttribute('data-theme', next)
  }

  const applyMeasurementUnit = (next: MeasurementUnit | null) => {
    void window.aiOffice
      .setMeasurementUnit?.(next)
      .then(setUnitState)
      .catch(() => undefined)
  }

  const applyDocumentTheme = (next: DocTheme) => {
    setDocTheme(next)
    void window.aiOffice.setDocumentTheme(next)
  }

  const addExcludedFolder = async (): Promise<void> => {
    const picked = await window.aiOffice.pickExcludedFolder?.()
    if (!picked) return
    const next = await window.aiOffice.setExcludedFolders?.([...excludedFolders, picked])
    setExcludedFoldersList(next ?? [])
  }
  const removeExcludedFolder = async (folder: string): Promise<void> => {
    const next = await window.aiOffice.setExcludedFolders?.(
      excludedFolders.filter((p) => p !== folder),
    )
    setExcludedFoldersList(next ?? [])
  }
  const commitAuthorName = () => {
    void window.aiOffice.setAuthorName?.(authorName.value).then(setAuthorName)
  }

  const updateAiPrefs = (patch: Partial<AiPanelPrefs>) => {
    setAiPrefs((prev) => ({ ...prev, ...patch }))
    void window.aiOffice.setAiPanelPrefs(patch).then(setAiPrefs)
  }

  const changeSaveDir = () => {
    void window.aiOffice.pickDefaultSaveDir?.().then((dir) => {
      if (dir) setSaveDir(dir)
    })
  }

  // Windows only opens the system page; re-read ownership when the user comes back
  useEffect(() => {
    if (!defaultApp?.manualOnly) return
    const refresh = () => {
      void window.aiOffice.getDefaultAppStatus?.().then(setDefaultApp)
    }
    window.addEventListener('focus', refresh)
    return () => window.removeEventListener('focus', refresh)
  }, [defaultApp?.manualOnly])

  const claimDefaultApp = () => {
    setDefaultAppBusy(true)
    setDefaultAppFailed(false)
    void window.aiOffice
      .setDefaultApp()
      .then((st) => {
        setDefaultApp(st)
        if (!st.manualOnly && st.state !== 'default') setDefaultAppFailed(true)
      })
      .catch(() => setDefaultAppFailed(true))
      .finally(() => setDefaultAppBusy(false))
  }

  const defaultAppDesc = (() => {
    if (!defaultApp) return ''
    if (defaultAppFailed) return t('setDefaultAppFailed')
    if (defaultApp.state === 'default') return t('setDefaultAppIs')
    if (defaultApp.state === 'other' && defaultApp.others.length > 0)
      return t('setDefaultAppOther', { app: defaultApp.others.join(', ') })
    return t('setDefaultAppDesc')
  })()

  const loggedIn = status?.loggedIn ?? false
  const email = status?.email ?? ''

  return (
    <div
      className="set-overlay"
      onMouseDown={(e) => {
        if (e.target === e.currentTarget) onClose()
      }}
    >
      <div className="set-dialog" role="dialog" aria-modal="true" aria-label={t('settings')}>
        <div className="set-header">
          <h2 className="set-title">{t('settings')}</h2>
          <button className="set-close" onClick={onClose} aria-label={t('cancel')}>
            <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
              <path
                d="M2 2l10 10M12 2L2 12"
                stroke="currentColor"
                strokeWidth="1.5"
                strokeLinecap="round"
              />
            </svg>
          </button>
        </div>
        <div className="set-body">
          <nav ref={navRef} className="set-nav" aria-label={t('settings')}>
            <span ref={navPill} className="fx-indicator" aria-hidden="true" />
            <div className="set-nav-label" aria-hidden="true">
              {t('settings')}
            </div>
            {SECTIONS.filter((s) => SHOW_ACCOUNT_SECTION || s.id !== 'account').map((s) => (
              <button
                key={s.id}
                className={`set-nav-item${section === s.id ? ' active' : ''}`}
                aria-current={section === s.id}
                onClick={() => setSection(s.id)}
              >
                <SectionIcon id={s.id} />
                {t(s.labelKey)}
                {s.id === 'integrations' && updateDue && (
                  <span className="set-nav-dot" role="img" aria-label={t('intgUpdateDue')} />
                )}
              </button>
            ))}
            {SHOW_ACCOUNT_SECTION && (
              <button
                type="button"
                className="set-nav-account"
                onClick={() => setSection('account')}
              >
                <span className="set-nav-avatar" aria-hidden="true">
                  {loggedIn ? (
                    (authorName.value || authorName.fallback || email || '?')
                      .slice(0, 1)
                      .toUpperCase()
                  ) : (
                    <PersonIcon className="set-nav-avatar-person" />
                  )}
                </span>
                <span className="set-nav-account-text">
                  <span className="set-nav-account-name">
                    {loggedIn
                      ? authorName.value || authorName.fallback || t('setSecAccount')
                      : loginWaiting
                        ? t('waitingShort')
                        : t('login')}
                  </span>
                  {loggedIn && <span className="set-nav-account-email">{email}</span>}
                </span>
              </button>
            )}
          </nav>
          <div
            className={'set-pane' + (section === 'aiModel' ? ' set-pane-ai-model' : '')}
            data-section={section}
            key={section}
          >
            {section === 'account' && (
              <>
                <h3 className="set-pane-title">{t('setSecAccount')}</h3>
                {/* one row per sign-in state: a status line left, its actions right.
                    The email / credits fields only appear once there is an account. */}
                {loggedIn ? (
                  <Field
                    label={t('setEmail')}
                    value={email}
                    action={
                      <button className="set-btn danger" disabled={loggingOut} onClick={onLogout}>
                        {loggingOut ? t('loggingOut') : t('logout')}
                      </button>
                    }
                  />
                ) : (
                  <div className="set-field set-acct-state">
                    <div
                      className={`set-acct-lead${!loginWaiting && loginErrorText ? ' err' : ''}`}
                      role="status"
                    >
                      {loginWaiting ? (
                        <>
                          <span className="set-ai-spin" aria-hidden="true" />
                          {t('accountWaitingLead')}
                        </>
                      ) : (
                        (loginErrorText ?? t('accountSignInLead'))
                      )}
                    </div>
                    <div className="set-acct-actions">
                      {loginWaiting ? (
                        <>
                          {loginUrl && (
                            <button className="set-btn" onClick={onCopyLoginUrl}>
                              {urlCopied ? t('loginCopied') : t('loginCopyUrl')}
                            </button>
                          )}
                          {/* the page's URL is known: open it again; not yet: relaunch the
                              sign-in — and say so, since that closes Settings and restarts it */}
                          <button className="set-btn" onClick={loginUrl ? onOpenLoginUrl : onLogin}>
                            {loginUrl ? t('loginReopenPage') : t('loginRetry')}
                          </button>
                        </>
                      ) : (
                        <button className="set-btn primary" onClick={onLogin}>
                          {loginErrorText ? t('loginRetry') : t('login')}
                        </button>
                      )}
                    </div>
                  </div>
                )}
                {loggedIn && (
                  <Field
                    label={t('credits')}
                    value={
                      status?.creditBalance === undefined ? (
                        '—'
                      ) : (
                        <CountUp
                          value={status.creditBalance}
                          format={(n) => Math.floor(n).toLocaleString('en-US')}
                        />
                      )
                    }
                    action={
                      <button
                        className="set-btn"
                        data-tip={t('creditsTip')}
                        onClick={() => void window.aiOffice.openCreditUsage?.()}
                      >
                        {t('setViewUsage')}
                      </button>
                    }
                  />
                )}
              </>
            )}
            {section === 'aiModel' && <AiModelPane t={t} />}
            {section === 'aiMedia' && (
              <AiMediaPane
                t={t}
                onFileSearchChange={onFileSearchChange}
                focusBlock={target?.block}
              />
            )}
            {section === 'general' && (
              <>
                <h3 className="set-pane-title">{t('setSecGeneral')}</h3>
                <h4 className="set-pane-subtitle">{t('setGrpInterface')}</h4>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('language')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={lang}
                    ariaLabel={t('language')}
                    options={LANG_OPTIONS.map((opt) => ({ value: opt.value, label: opt.label }))}
                    onPick={(v) => setLang(v as typeof lang)}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('theme')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={theme}
                    ariaLabel={t('theme')}
                    options={THEME_OPTIONS.map((opt) => ({
                      value: opt.value,
                      label: t(opt.labelKey),
                    }))}
                    onPick={(v) => applyTheme(v as UiTheme)}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('documentTheme')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={docTheme}
                    ariaLabel={t('documentTheme')}
                    options={DOC_THEME_OPTIONS.map((opt) => ({
                      value: opt.value,
                      label: t(opt.labelKey),
                    }))}
                    onPick={(v) => applyDocumentTheme(v as DocTheme)}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('setMeasureUnits')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={unitState?.explicit ? unitState.unit : 'auto'}
                    ariaLabel={t('setMeasureUnits')}
                    options={[
                      { value: 'auto', label: t('setUnitAuto') },
                      ...MEASUREMENT_UNITS.map((unit) => ({
                        value: unit,
                        label: t(UNIT_LABEL_KEYS[unit]),
                      })),
                    ]}
                    onPick={(v) => applyMeasurementUnit(isMeasurementUnit(v) ? v : null)}
                  />
                </div>
                {fileAssoc?.available && (
                  <div className="set-field">
                    <div className="set-field-text">
                      <div className="set-field-stack">
                        <div className="set-field-label">{t('setFileAssocTitle')}</div>
                        <div className="set-field-desc">{t('setFileAssocDesc')}</div>
                      </div>
                    </div>
                    <button
                      className="set-switch"
                      role="switch"
                      aria-checked={fileAssoc.registered}
                      aria-label={t('setFileAssocTitle')}
                      onClick={() => {
                        void window.aiOffice
                          .setFileAssociations?.(!fileAssoc.registered)
                          .then(setFileAssoc)
                          .catch(() => undefined)
                      }}
                    />
                  </div>
                )}
                <h4 className="set-pane-subtitle">{t('setGrpAi')}</h4>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('setAiPanelSide')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={aiPrefs.side}
                    ariaLabel={t('setAiPanelSide')}
                    options={[
                      { value: 'left', label: t('aiPanelSideLeft') },
                      { value: 'right', label: t('aiPanelSideRight') },
                    ]}
                    onPick={(side) => updateAiPrefs({ side: side as AiPanelSide })}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('setAiFontSize')}</label>
                  </div>
                  {aiPrefs.fontSize === 'custom' && (
                    <CustomFontSizeInput
                      value={aiPrefs.customFontSize}
                      label={t('aiFontSizeCustom')}
                      onCommit={(px) => updateAiPrefs({ customFontSize: px })}
                    />
                  )}
                  <Dropdown
                    className="set-dd"
                    value={aiPrefs.fontSize}
                    ariaLabel={t('setAiFontSize')}
                    options={AI_FONT_SIZE_OPTIONS.map((opt) => ({
                      value: opt.value,
                      label: t(opt.labelKey),
                    }))}
                    onPick={(v) => {
                      const fontSize = v as AiFontSize
                      // start the custom size from the preset being left so nothing jumps
                      updateAiPrefs(
                        fontSize === 'custom' && aiPrefs.fontSize !== 'custom'
                          ? { fontSize, customFontSize: aiPanelFontPx(aiPrefs) }
                          : { fontSize },
                      )
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAiSpellcheck')}</div>
                      <div className="set-field-desc">{t('setAiSpellcheckDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={aiPrefs.spellcheck}
                    aria-label={t('setAiSpellcheck')}
                    onClick={() => updateAiPrefs({ spellcheck: !aiPrefs.spellcheck })}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAiShowSidebar')}</div>
                      <div className="set-field-desc">{t('setAiShowSidebarDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={aiPrefs.showAiSidebar}
                    aria-label={t('setAiShowSidebar')}
                    onClick={() => updateAiPrefs({ showAiSidebar: !aiPrefs.showAiSidebar })}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAiShowAskTrigger')}</div>
                      <div className="set-field-desc">{t('setAiShowAskTriggerDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={aiPrefs.showAiAskTrigger}
                    aria-label={t('setAiShowAskTrigger')}
                    onClick={() => updateAiPrefs({ showAiAskTrigger: !aiPrefs.showAiAskTrigger })}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAiOpenInNewDocs')}</div>
                      <div className="set-field-desc">{t('setAiOpenInNewDocsDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={aiPrefs.openInNewDocs}
                    aria-label={t('setAiOpenInNewDocs')}
                    onClick={() => updateAiPrefs({ openInNewDocs: !aiPrefs.openInNewDocs })}
                  />
                </div>
                <h4 className="set-pane-subtitle">{t('setGrpFiles')}</h4>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <label className="set-field-label" htmlFor="set-author-name">
                        {t('setAuthorName')}
                      </label>
                      <div className="set-field-desc">{t('setAuthorNameDesc')}</div>
                    </div>
                  </div>
                  <input
                    id="set-author-name"
                    className="set-input"
                    type="text"
                    value={authorName.value}
                    placeholder={authorName.fallback}
                    maxLength={AUTHOR_NAME_MAX}
                    spellCheck={false}
                    autoComplete="off"
                    onChange={(e) => setAuthorName((prev) => ({ ...prev, value: e.target.value }))}
                    onBlur={commitAuthorName}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') e.currentTarget.blur()
                    }}
                  />
                </div>
                <Field
                  label={t('saveLocation')}
                  value={saveDir || '—'}
                  valueTitle={saveDir}
                  action={
                    <button className="set-btn" onClick={changeSaveDir}>
                      {t('setChange')}
                    </button>
                  }
                />
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setExcludedFolders')}</div>
                      <div className="set-field-desc">{t('setExcludedFoldersDesc')}</div>
                    </div>
                  </div>
                  <button className="set-btn" onClick={() => void addExcludedFolder()}>
                    {t('setExcludedFoldersAdd')}
                  </button>
                </div>
                {excludedFolders.length === 0 ? (
                  <div className="set-field-desc">{t('setExcludedFoldersEmpty')}</div>
                ) : (
                  excludedFolders.map((folder) => (
                    <div key={folder} className="set-field">
                      <div className="set-field-text">
                        <div className="set-field-stack">
                          <div className="set-field-label" title={folder}>
                            {folder}
                          </div>
                        </div>
                      </div>
                      <button
                        className="set-btn"
                        aria-label={t('setAiEndpointRemove')}
                        onClick={() => void removeExcludedFolder(folder)}
                      >
                        ✕
                      </button>
                    </div>
                  ))
                )}
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAutoSave')}</div>
                      <div className="set-field-desc">{t('setAutoSaveDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={autoSaveOn}
                    aria-label={t('setAutoSave')}
                    onClick={() => {
                      const next = !autoSaveOn
                      setAutoSaveOn(next)
                      void window.aiOffice.setAutoSaveDefault?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <label className="set-field-label" htmlFor="set-pdf-default-zoom">
                        {t('setPdfDefaultZoom')}
                      </label>
                      <div className="set-field-desc">{t('setPdfDefaultZoomDesc')}</div>
                    </div>
                  </div>
                  <select
                    id="set-pdf-default-zoom"
                    className="set-input"
                    value={pdfDefaultZoom}
                    onChange={(e) => {
                      const next = e.target.value as PdfDefaultZoom
                      setPdfDefaultZoom(next)
                      void window.aiOffice.setPdfDefaultZoom?.(next).then(setPdfDefaultZoom)
                    }}
                  >
                    <option value="width">{t('setPdfDefaultZoomWidth')}</option>
                    <option value="page">{t('setPdfDefaultZoomPage')}</option>
                    <option value="last">{t('setPdfDefaultZoomLast')}</option>
                  </select>
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setLegacyImportPrompt')}</div>
                      <div className="set-field-desc">{t('setLegacyImportPromptDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={legacyImportPrompt}
                    aria-label={t('setLegacyImportPrompt')}
                    onClick={() => {
                      const next = !legacyImportPrompt
                      setLegacyImportPrompt(next)
                      void window.aiOffice.setLegacyImportPrompt?.(next).then(setLegacyImportPrompt)
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('csvImportLimit')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={String(csvLimitMb)}
                    ariaLabel={t('csvImportLimit')}
                    options={CSV_IMPORT_LIMIT_CHOICES_MB.map((mb) => ({
                      value: String(mb),
                      label: `${mb} MB`,
                    }))}
                    onPick={(v) => {
                      const mb = Number(v)
                      if (!Number.isInteger(mb)) return
                      setCsvLimitMb(mb)
                      void window.aiOffice.setCsvImportLimit?.(mb)
                    }}
                  />
                </div>
                {defaultApp && defaultApp.state !== 'unsupported' && (
                  <div className="set-field">
                    <div className="set-field-text">
                      <div className="set-field-stack">
                        <div className="set-field-label">{t('setDefaultApp')}</div>
                        <div className="set-field-desc">{defaultAppDesc}</div>
                      </div>
                    </div>
                    <button
                      className="set-btn"
                      disabled={defaultAppBusy || defaultApp.state === 'default'}
                      onClick={claimDefaultApp}
                    >
                      {defaultApp.manualOnly
                        ? t('setDefaultAppOpenSettings')
                        : t('setDefaultAppSet')}
                    </button>
                  </div>
                )}
                <h4 className="set-pane-subtitle">{t('setGrpStartup')}</h4>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setRestoreSession')}</div>
                      <div className="set-field-desc">{t('setRestoreSessionDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={restoreSessionOn}
                    aria-label={t('setRestoreSession')}
                    onClick={() => {
                      const next = !restoreSessionOn
                      setRestoreSessionOn(next)
                      void window.aiOffice.setRestoreLastSession?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setTabSleep')}</div>
                      <div className="set-field-desc">{t('setTabSleepDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={tabSleepOn}
                    aria-label={t('setTabSleep')}
                    onClick={() => {
                      const next = !tabSleepOn
                      setTabSleepOn(next)
                      void window.aiOffice.setTabSleepEnabled?.(next).catch(() => {})
                    }}
                  />
                </div>
              </>
            )}
            {section === 'integrations' && (
              <IntegrationsPane t={t} onStatus={(st) => onSkillUpdateDue?.(skillUpdateDue(st))} />
            )}
            {section === 'skills' && <FoundSkills t={t} />}
            {section === 'about' && (
              <>
                <h3 className="set-pane-title">{t('setSecAbout')}</h3>
                <Field label={t('versionLabel')} value={appVersion || '—'} />
                {updateState && (
                  <div className="set-field">
                    <div className="set-field-text">
                      <label className="set-field-label">{t('setUpdateAvailableLabel')}</label>
                    </div>
                    {updateState.phase === 'downloading' ? (
                      <span className="set-field-value">
                        {t('setUpdateDownloading', { percent: Math.round(updateState.percent) })}
                      </span>
                    ) : (
                      <button
                        type="button"
                        className="set-update-btn"
                        onClick={() => void window.aiOffice.openUpdateDialog?.()}
                      >
                        {updateState.phase === 'downloaded'
                          ? t('setUpdateRestart')
                          : t('setUpdateTo', { version: updateState.version })}
                      </button>
                    )}
                  </div>
                )}
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('updateChannel')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={channel}
                    ariaLabel={t('updateChannel')}
                    options={CHANNEL_OPTIONS.map((opt) => ({
                      value: opt.value,
                      label: t(opt.labelKey),
                    }))}
                    onPick={(v) => {
                      const next = v === 'beta' ? 'beta' : 'stable'
                      setChannel(next)
                      void window.aiOffice.setUpdateChannel(next)
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAutoUpdateCheck')}</div>
                      <div className="set-field-desc">{t('setAutoUpdateCheckDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={autoUpdateCheckOn}
                    aria-label={t('setAutoUpdateCheck')}
                    onClick={() => {
                      const next = !autoUpdateCheckOn
                      setAutoUpdateCheckOn(next)
                      void window.aiOffice.setAutoUpdateCheck?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setSilentInstall')}</div>
                      <div className="set-field-desc">{t('setSilentInstallDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={silentInstallOn}
                    aria-label={t('setSilentInstall')}
                    onClick={() => {
                      const next = !silentInstallOn
                      setSilentInstallOn(next)
                      void window.aiOffice.setSilentInstallUpdate?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setReleaseChannels')}</div>
                      <div className="set-field-desc">{t('setReleaseChannelsDesc')}</div>
                    </div>
                  </div>
                  <>
                    <button
                      className="set-btn"
                      onClick={() => void window.aiOffice.openReleaseChannel?.('github')}
                    >
                      GitHub
                    </button>
                    <button
                      className="set-btn"
                      onClick={() => void window.aiOffice.openReleaseChannel?.('atomgit')}
                    >
                      AtomGit
                    </button>
                  </>
                </div>
                <Field
                  label={t('setGithub')}
                  value={
                    githubStars === null
                      ? 'github.com/futuremeng/OneDesk'
                      : `github.com/futuremeng/OneDesk · ★ ${formatStars(githubStars)}`
                  }
                  action={
                    <button
                      className="set-btn"
                      onClick={() => void window.aiOffice.openGitHubRepo?.()}
                    >
                      {t('starOnGitHub')}
                    </button>
                  }
                />
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  )
}

/** Friendly label per declared protocol; the wire ids stay the stored value. */
const PROTOCOL_LABEL_KEYS: Record<AiCustomProtocol, StringKey> = {
  'openai-compatible': 'setAiApiOpenai',
  anthropic: 'setAiApiAnthropic',
  gemini: 'setAiApiGemini',
}

/** Placeholder for the model-declaration blob: one entry per declared capability. */
const MODEL_DECLARATION_PLACEHOLDER = ['{', '  "id": "m",', '  "vision": true', '}'].join('\n')

/** Apply one endpoint compat switch: undefined clears it so the heuristic answers again. */
function applySwitch<K extends keyof AiCustomCompat>(
  compat: AiCustomCompat,
  key: K,
  value: boolean | undefined,
): AiCustomCompat {
  if (value === undefined) {
    if (!(key in compat)) return compat
    const next = { ...compat }
    delete next[key]
    return next
  }
  return { ...compat, [key]: value }
}

/** Parse the header textarea: one "Name: Value" per line; false when a line is malformed. */
function parseHeaderLines(text: string): Record<string, string> | undefined {
  const out: Record<string, string> = {}
  for (const raw of text.split('\n')) {
    const line = raw.trim()
    if (!line) continue
    const at = line.indexOf(':')
    if (at <= 0) return undefined
    const name = line.slice(0, at).trim()
    const value = line.slice(at + 1).trim()
    if (!name || !value) return undefined
    out[name] = value
  }
  return out
}

/** A tri-state switch: off = never, on = always, unset (middle) = the shipped heuristic. */
function ProfileSwitch({
  label,
  value,
  onChange,
  texts,
}: {
  label: string
  value: boolean | undefined
  onChange: (value: boolean | undefined) => void
  texts: { on: string; off: string; auto: string }
}) {
  return (
    <div className="set-ai-profile-row">
      <span className="set-ai-profile-label">{label}</span>
      {/* one radio group per switch: three buttons without the group role is
          three unrelated toggles to a screen reader */}
      <div className="set-ai-profile-tri" role="radiogroup" aria-label={label}>
        {(
          [
            { option: false, text: texts.off },
            { option: undefined, text: texts.auto },
            { option: true, text: texts.on },
          ] as const
        ).map(({ option, text }) => (
          <button
            key={text}
            type="button"
            className={'set-ai-profile-tri-btn' + (value === option ? ' is-active' : '')}
            role="radio"
            aria-checked={value === option}
            onClick={() => onChange(option)}
          >
            {text}
          </button>
        ))}
      </div>
    </div>
  )
}

/**
 * A free-text blob (headers / model declarations) committed on blur: the draft
 * lives in component state so a partially typed JSON is never written, and a
 * rejected parse keeps the red border plus the reason until the next edit.
 */
function ProfileBlobField({
  fieldId,
  label,
  hint,
  bad,
  text,
  placeholder,
  multiline,
  onCommit,
}: {
  fieldId: string
  label: string
  hint: string
  bad: string
  text: string
  placeholder: string
  multiline?: boolean
  onCommit: (text: string) => boolean
}) {
  const [draft, setDraft] = useState(text)
  const [invalid, setInvalid] = useState(false)
  const lastCommitted = useRef(text)
  // A settings change from elsewhere (another window, a saved reload) replaces
  // the draft; our own commit updates lastCommitted so the effect stays quiet.
  useEffect(() => {
    if (text === lastCommitted.current) return
    lastCommitted.current = text
    setDraft(text)
    setInvalid(false)
  }, [text])
  return (
    <div className={'set-field' + (multiline ? ' set-ai-profile-blob' : '')}>
      <div className="set-field-text">
        <div className="set-field-stack">
          <label className="set-field-label" htmlFor={fieldId}>
            {label}
          </label>
          <div className="set-field-desc">{invalid ? bad : hint}</div>
        </div>
      </div>
      {multiline ? (
        <textarea
          id={fieldId}
          className={'set-input-multiline' + (invalid ? ' set-input-invalid' : '')}
          value={draft}
          rows={4}
          spellCheck={false}
          placeholder={placeholder}
          onChange={(e) => {
            setDraft(e.target.value)
            setInvalid(false)
          }}
          onBlur={() => {
            if (draft === lastCommitted.current) return
            if (onCommit(draft)) {
              lastCommitted.current = draft
              setInvalid(false)
            } else {
              setInvalid(true)
            }
          }}
        />
      ) : (
        <input
          id={fieldId}
          className={'set-input' + (invalid ? ' set-input-invalid' : '')}
          type="text"
          value={draft}
          spellCheck={false}
          placeholder={placeholder}
          onChange={(e) => {
            setDraft(e.target.value)
            setInvalid(false)
          }}
          onBlur={() => {
            if (draft === lastCommitted.current) return
            if (onCommit(draft)) {
              lastCommitted.current = draft
              setInvalid(false)
            } else {
              setInvalid(true)
            }
          }}
        />
      )}
    </div>
  )
}
