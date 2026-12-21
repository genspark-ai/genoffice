import { useEffect, useState, type ReactNode } from 'react'
import { Dropdown } from '@genoffice/ui'
import { chosenVoiceModels, voiceModelGaps } from '../../../shared/voice-models'
import type {
  VoiceEndpoint,
  VoiceModelBlock,
  VoiceModelSettings,
  VoiceModelsState,
  VoiceModelTestResult,
  VoiceShellApi,
} from '../../../shared/voice-shell-api'
import { useI18n } from '../locale'
import { voiceUiStrings } from './i18n/strings-voice-ui'

// Under the Voice control switch: which service recognizes speech, speaks
// replies and runs the command loop.

const BLOCKS: readonly VoiceModelBlock[] = ['asr', 'tts', 'fast']
const PLACEHOLDERS: Record<VoiceModelBlock, { model: string }> = {
  asr: { model: 'whisper-1' },
  tts: { model: 'tts-1' },
  fast: { model: 'model-id' },
}

type Status = { kind: 'ok' | 'err' | 'testing'; text: string }

function Pill({ status }: { status: Status | null }) {
  if (!status) return null
  return (
    <span
      className={`set-ai-status ${status.kind}`}
      role="status"
      title={status.kind === 'err' ? status.text : undefined}
    >
      {status.kind === 'testing' ? (
        <span className="set-ai-spin" aria-hidden="true" />
      ) : (
        <svg
          className="set-ai-status-icon"
          width="14"
          height="14"
          viewBox="0 0 14 14"
          aria-hidden="true"
        >
          <circle cx="7" cy="7" r="6.3" fill="currentColor" opacity="0.16" />
          <path
            d={status.kind === 'ok' ? 'M4.2 7.3l1.9 1.9 3.7-4.3' : 'M7 3.8v3.9M7 10v.2'}
            stroke="currentColor"
            strokeWidth="1.5"
            strokeLinecap="round"
            strokeLinejoin="round"
            fill="none"
          />
        </svg>
      )}
      <span className="set-ai-status-text">{status.text}</span>
    </span>
  )
}

export function Row({
  label,
  desc,
  children,
}: {
  label: string
  desc?: string
  children: ReactNode
}) {
  return (
    <div className="set-field">
      <div className="set-field-text">
        <div className="set-field-stack">
          <div className="set-field-label">{label}</div>
          {desc && <div className="set-field-desc">{desc}</div>}
        </div>
      </div>
      {children}
    </div>
  )
}

export function VoiceModelsSettings({ api }: { api: VoiceShellApi }) {
  const { lang, t } = useI18n()
  const s = voiceUiStrings(lang)
  const [state, setState] = useState<VoiceModelsState | null>(null)
  const [draft, setDraft] = useState<VoiceModelSettings | null>(null)
  const [testing, setTesting] = useState(false)
  const [results, setResults] = useState<VoiceModelTestResult | null>(null)
  const [saved, setSaved] = useState(false)

  useEffect(() => {
    let alive = true
    void api.getModels().then((loaded) => {
      if (!alive) return
      setState(loaded)
      setDraft(loaded.settings)
    })
    return () => {
      alive = false
    }
  }, [api])

  if (!state || !draft) return null
  const choice = chosenVoiceModels(draft, state.signedIn)
  const gaps = voiceModelGaps(draft, state)
  const dirty = JSON.stringify(draft) !== JSON.stringify(state.settings)

  const change = (next: VoiceModelSettings) => {
    setDraft(next)
    setResults(null)
    setSaved(false)
  }
  const setCustom = (block: VoiceModelBlock, field: keyof VoiceEndpoint | 'voice', value: string) =>
    change({
      ...draft,
      // filling in an endpoint is choosing it: it must not lapse to Genspark at the next sign-in
      [block]: {
        ...draft[block],
        provider: draft[block].provider ?? choice[block],
        custom: { ...draft[block].custom, [field]: value },
      },
    })
  const test = async () => {
    setTesting(true)
    setResults(null)
    try {
      setResults(await api.testModels(draft))
    } finally {
      setTesting(false)
    }
  }
  const save = async () => {
    const next = await api.setModels(draft)
    setState(next)
    setDraft(next.settings)
    setResults(null)
    setSaved(true)
  }

  const blockStatus = (block: VoiceModelBlock): Status | null => {
    if (testing) return null
    const result = results?.[block]
    if (result) {
      return result.ok
        ? { kind: 'ok', text: `${(result.ms / 1000).toFixed(1)} s` }
        : { kind: 'err', text: result.error || t('setAiTestFail') }
    }
    const gap = gaps[block]
    return gap ? { kind: 'err', text: gap === 'sign-in' ? s.needsSignIn : s.notSetUp } : null
  }
  const failed = results ? BLOCKS.find((block) => !results[block].ok) : undefined
  const missing = BLOCKS.filter((block) => gaps[block])
  const headStatus: Status | null = testing
    ? { kind: 'testing', text: t('setAiTesting') }
    : results
      ? failed
        ? { kind: 'err', text: `${s[failed]}: ${results[failed].error || t('setAiTestFail')}` }
        : { kind: 'ok', text: t('setAiTestOk') }
      : saved
        ? { kind: 'ok', text: t('setAiSaved') }
        : missing.length
          ? { kind: 'err', text: s.needs.replace('{blocks}', missing.map((b) => s[b]).join(', ')) }
          : null

  const input = (
    block: VoiceModelBlock,
    field: keyof VoiceEndpoint | 'voice',
    placeholder: string,
    secret = false,
  ) => (
    <input
      id={`set-voice-${block}-${field}`}
      className="set-input"
      type={secret ? 'password' : 'text'}
      value={(draft[block].custom as VoiceEndpoint & { voice?: string })[field] ?? ''}
      placeholder={placeholder}
      spellCheck={false}
      autoComplete="off"
      aria-label={`${s[block]} ${field}`}
      aria-invalid={
        gaps[block] === 'fields' &&
        (field === 'baseUrl' || field === 'model') &&
        !draft[block].custom[field]
      }
      onChange={(e) => setCustom(block, field, e.target.value.trim())}
    />
  )

  const section = (block: VoiceModelBlock) => {
    const provider = choice[block]
    const options = (
      block === 'fast'
        ? (['genspark', 'main', 'custom'] as const)
        : (['genspark', 'custom'] as const)
    ).map((value) => ({ value, label: s[value] }))
    return (
      <section key={block} data-voice-block={block}>
        <div className="set-pane-subhead">
          <h4 className="set-pane-subtitle">{s[block]}</h4>
          <Pill status={blockStatus(block)} />
        </div>
        <Row label={t('setAiProvider')}>
          <Dropdown
            className="set-dd"
            value={provider}
            ariaLabel={`${s[block]} ${t('setAiProvider')}`}
            options={options}
            onPick={(value) =>
              change({
                ...draft,
                [block]: { ...draft[block], provider: value },
              } as VoiceModelSettings)
            }
          />
        </Row>
        {provider === 'genspark' && (
          <div className="set-field-desc set-ai-note">{s[`${block}Genspark`]}</div>
        )}
        {provider === 'main' && (
          <div className="set-field-desc set-ai-note">
            {state.mainModel
              ? s.fastMain.replace('{model}', state.mainModel)
              : state.mainNeedsSignIn
                ? s.fastMainSignIn
                : s.fastMainNone}
          </div>
        )}
        {provider === 'custom' && (
          <>
            <Row label={t('setAiBaseUrl')} desc={s[`${block}UrlHint`]}>
              {input(block, 'baseUrl', 'https://api.openai.com/v1')}
            </Row>
            <Row label={t('setAiApiKey')} desc={t('setAiKeyHint')}>
              {input(block, 'apiKey', 'sk-…', true)}
            </Row>
            <Row label={t('setAiModelId')}>{input(block, 'model', PLACEHOLDERS[block].model)}</Row>
            {block === 'tts' && <Row label={s.voice}>{input(block, 'voice', 'alloy')}</Row>}
          </>
        )}
      </section>
    )
  }

  return (
    <div className="set-voice-models">
      <div className="set-pane-subhead set-voice-models-head">
        <h4 className="set-pane-subtitle">{s.title}</h4>
        <Pill status={headStatus} />
        <span className="set-voice-models-gap" />
        <button className="set-btn" disabled={testing} onClick={() => void test()}>
          {t('setAiTest')}
        </button>
        <button className="set-btn primary" disabled={!dirty} onClick={() => void save()}>
          {t('setAiSave')}
        </button>
      </div>
      {!state.signedIn && <div className="set-field-desc set-ai-note">{s.signedOut}</div>}
      {BLOCKS.map(section)}
    </div>
  )
}
