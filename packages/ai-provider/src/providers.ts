import { normalizeCustomProfile } from './custom-profile'
import { resolveCustomEndpoints } from './custom-endpoints'
import { defaultAiMediaSettings, resolveAiMediaSettings } from './media'
import { defaultAiSearchSettings, resolveAiSearchSettings } from './search-settings'
import type { AiProviderId, AiProviderMeta, AiSettings, LegacyAiSettings } from './types'

/**
 * Genspark server-side LLM proxy endpoints. All three protocols share the
 * api_key from the gsk login; model ids follow the proxy's own naming scheme,
 * which differs from the official vendor ids.
 */
export const GENSPARK_LLM_BASE_URLS = {
  anthropic: 'https://www.genspark.ai/api/anthropic',
  openai: 'https://www.genspark.ai/api/llm_proxy/v1',
} as const

/**
 * Splits GenOffice usage out of the proxy's default "Claw" billing bucket
 * (the backend attributes gsk-key traffic by X-Agent-Type). Only sent to the
 * Genspark proxy — never to direct vendor APIs.
 */
export const GENSPARK_AGENT_TYPE = 'genoffice'

export function gensparkAttributionHeaders(baseUrl?: string): Record<string, string> {
  return baseUrl?.startsWith('https://www.genspark.ai')
    ? { 'X-Agent-Type': GENSPARK_AGENT_TYPE }
    : {}
}

/**
 * OpenCode Zen / Go route and cache per conversation and answer 400
 * MissingSessionID without this header (genoffice#331). The renderer's
 * transport id is stable for a chat; a one-shot call is its own conversation.
 */
export function opencodeSessionHeaders(
  baseUrl: string | undefined,
  sessionId?: string,
): Record<string, string> {
  return baseUrl?.startsWith('https://opencode.ai/')
    ? { 'x-opencode-session': sessionId || crypto.randomUUID() }
    : {}
}

/**
 * DeepSeek V4.1 Flash under the Genspark pool spelling. Only the proxy serves
 * this id; api.deepseek.com knows the model as `deepseek-flash`, so the direct
 * provider lists the vendor spelling and keeps this one as an accepted alias.
 */
export const DEEPSEEK_V41_FLASH = 'deep-seek-v4.1-flash'

export const AI_PROVIDERS: AiProviderMeta[] = [
  {
    id: 'genspark',
    label: 'Genspark',
    // must stay within the proxy's served set (GET /api/llm_proxy/v1/models);
    // bare gpt-5.6 and the gemini family dropped off it (verified 2026-08-31).
    // DeepSeek goes by the proxy's hyphenated pool id; V4.1 Flash takes images
    // (live-verified 2026-09-15). gpt-6-astra: chat, tool call and image
    // input all live-verified through the proxy 2026-09-17; claude-opus-5-5,
    // gpt-6-sol and gpt-6-luna the same way 2026-09-24. Opus 4.7/4.8 dropped
    // 2026-10-09: 5.5 is cheaper and supersedes both. claude-opus-5-6,
    // claude-sonnet-5-6 and gpt-6.3-astra live-verified the same way 2026-12-22.
    models: [
      'claude-opus-5-6',
      'claude-sonnet-5-6',
      'claude-opus-5-5',
      'claude-sonnet-4-6',
      'gpt-6.3-astra',
      'gpt-6-astra',
      'gpt-6-sol',
      'gpt-6-luna',
      'gpt-5.6-terra',
      'gpt-5.6-luna',
      DEEPSEEK_V41_FLASH,
    ],
    defaultModel: DEEPSEEK_V41_FLASH,
    keyPlaceholder: 'Not required - sign in to Genspark',
  },
  {
    id: 'codex',
    label: 'Codex CLI',
    // Populated at runtime from codex app-server model/list. Empty also lets
    // the CLI select the account's current default without a stale hardcode.
    models: [],
    defaultModel: '',
    keyPlaceholder: '',
    needsCliPath: true,
  },
  {
    id: 'anthropic',
    label: 'Claude',
    // current lineup per platform.claude.com models overview (2026-12-22):
    // Opus 5.6 and Sonnet 5.6 (2026-12-21) succeed the 5.5 pair at the same
    // prices. Sonnet 5.6 is the speed/intelligence default; like 5.5 it takes
    // only tool_choice auto/none and no sampling field, which is all this
    // adapter sends. Fable 5.2 (2026-11) supersedes 5.1 at a lower price.
    // Opus 5.6 and Fable need data retention enabled on the org, otherwise
    // the API refuses the request; every other id is served to any key.
    models: [
      'claude-opus-5-6',
      'claude-sonnet-5-6',
      'claude-fable-5-2',
      'claude-haiku-5-5',
      'claude-opus-5-5',
      'claude-sonnet-5-5',
      'claude-fable-5-1',
      'claude-sonnet-5',
      'claude-opus-5',
      'claude-fable-5',
      'claude-sonnet-4-6',
    ],
    defaultModel: 'claude-sonnet-5-6',
    keyPlaceholder: 'sk-ant-api03-...',
  },
  {
    id: 'gemini',
    label: 'Gemini',
    // Lineup per ai.google.dev/gemini-api/docs/models (2026-10-27). 4 Argon is
    // the stable flagship (1M context, image/video/audio/PDF input); 3.8 Flash
    // stays default as the model Google recommends for new projects; 3.1 Pro
    // is still preview-only.
    models: [
      'gemini-4-argon',
      'gemini-3.8-flash',
      'gemini-3.7-flash',
      'gemini-3.1-pro-preview',
      'gemini-3.6-flash',
      'gemini-3.5-flash-lite',
      'gemini-3.1-flash-lite',
    ],
    defaultModel: 'gemini-3.8-flash',
    keyPlaceholder: 'AIza...',
  },
  {
    id: 'deepseek',
    label: 'DeepSeek',
    // GET api.deepseek.com/v1/models and the vendor's quick-start table both
    // name `deepseek-flash` (served by DeepSeek-V4.1-Flash-1017, native vision)
    // and `deepseek-v4-pro` (list verified 2026-09-21, docs re-read 2026-10-18).
    // List the vendor's own ids: this picker is what a user carries into curl
    // or another client, and `deep-seek-v4.1-flash` is the Genspark pool
    // spelling, which the direct API does not know. Saved picks of that alias
    // are still rewritten on load (see RETIRED_MODELS).
    models: ['deepseek-v4-pro', 'deepseek-flash'],
    defaultModel: 'deepseek-v4-pro',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'openai',
    label: 'OpenAI',
    // Settings also lists the other chat models the key can reach (GET /v1/models,
    // filtered by liveModelList); these stay first as the tuned set (genoffice#3038).
    liveModels: true,
    // Tier names: astra/sol = flagship, terra = balanced cost/intelligence,
    // luna = high-volume. GPT-5.4+ and GPT-6 run on the Responses API (see
    // modelUsesResponsesApi), which is the only route where they call tools
    // with reasoning on (live-verified 2026-10-27). 6.1 Terra (2026-10-26,
    // $1/$5) is the default: cheaper than 5.6 Terra, and the 5.6 tiers have
    // left OpenAI's models page. 6.3 Astra (2026-12-11) is the flagship at
    // 6.2 Astra's price.
    models: [
      'gpt-6.1-terra',
      'gpt-6.3-astra',
      'gpt-6.2-sol',
      'gpt-6.2-astra',
      'gpt-6.1-sol',
      'gpt-6-astra',
      'gpt-6-sol',
      'gpt-6-luna',
      'gpt-5.6-sol',
      'gpt-5.6-terra',
      'gpt-5.6-luna',
      'gpt-5.5',
      'gpt-5.4',
      'gpt-5.4-mini',
    ],
    defaultModel: 'gpt-6.1-terra',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'kimi',
    label: 'Kimi',
    // K3.1 Pro opens the K3.1 series: 3T-class parameters, native vision, 1M
    // context (2026-10). K3 stays listed while the vendor still sells it.
    // K3.2 Flash (2026-12-21, 1M context, native image and video) is the
    // speed/cost tier: the Kimi Code endpoint serves it as `k3.2-flash` and
    // the open platform spells it `kimi-k3.2-flash`, but the platform itself
    // is not open to self-serve yet (it answers "contact sales for access"),
    // so it stays off the direct-API list until it is.
    models: ['kimi-k3.1-pro', 'kimi-k3'],
    defaultModel: 'kimi-k3.1-pro',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'glm',
    label: 'GLM',
    // bigmodel.cn text-model lineup (2026-08); 5.3 and 5.2 share a base model.
    // 5.3-Flash is the first multimodal GLM-5 and the documented successor to
    // 5-Turbo, which Z.ai delisted from its price card in late August and
    // Tencent CloudBase retires on 2026-10-30 with migration advice pointing
    // here. 5.2 is marked deprecated on third-party catalogues but is still
    // sold pay-as-you-go, so it stays listed.
    models: ['glm-5.3', 'glm-5.3-flash', 'glm-5.2'],
    defaultModel: 'glm-5.3',
    keyPlaceholder: 'xxxxxxxx.xxxxxxxx',
  },
  {
    id: 'qwen',
    label: 'Qwen',
    // Versioned DashScope ids: the bare qwen-max alias still points at a
    // Qwen2.5-era snapshot, so name the 3.x tiers explicitly (2026-08).
    // 3.8 ships as Max and Flash only — there is no 3.8-Plus tier, and
    // 3.7-Flash is still the listed high-volume option.
    models: ['qwen3.8-max', 'qwen3.8-flash', 'qwen3.7-plus', 'qwen3.7-flash'],
    defaultModel: 'qwen3.8-max',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'doubao',
    label: 'Doubao',
    // Ark ids are dashed and date-pinned; it also accepts ep-... inference
    // endpoint ids in the model field
    models: ['doubao-seed-2-1-pro-260628', 'doubao-seed-2-1-turbo-260628'],
    defaultModel: 'doubao-seed-2-1-pro-260628',
    keyPlaceholder: 'xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx',
  },
  {
    id: 'mimo',
    label: 'MiMo',
    // Xiaomi's open-weight omni-modal pair (released 2026-09-22): Pro is the
    // trillion-parameter flagship, Flash the efficiency/cost tier. Both take
    // text, image, video and audio input; a -pro-ultraspeed tier also exists but
    // is the same weights behind a faster serving path, so it is not a
    // separate model to pick here.
    models: ['mimo-v2.6-pro', 'mimo-v2.6-flash'],
    defaultModel: 'mimo-v2.6-pro',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'hunyuan',
    label: 'Hunyuan',
    // Tencent's TokenHub chat models (docs 1823/132252, read 2026-12-25).
    // Hy4 is the 1M-context flagship with deep thinking on by default and
    // image input; hy4-flash is the cheap tier (Hy4.1 flash since
    // 2026-12-24 — TokenHub upgraded it silently, the id did not change).
    // hy4-preview was the August preview of the same weights and hy3 is the
    // 256k balanced tier. Every other provider here defaults to its
    // flagship, so this does too.
    models: ['hy4', 'hy4-flash', 'hy4-preview', 'hy3'],
    defaultModel: 'hy4',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'ling',
    label: 'Ling',
    // Ids as listed by developer.ant-ling.com (Ring = reasoning line); the
    // 3.2 and 3.3 flash tiers, Ling-3.2-air and the retired Ling-3.0-flash-VL
    // are the ids that take images, see modelLacksVision().
    // The 2.6 generation (Ling-2.6-1T, Ring-2.6-1T, Ling-2.6-flash) retired
    // on 2026-11-15, and Ling-3.0-flash and Ling-3.0-flash-VL both stop
    // serving on 2026-12-31 00:00 Beijing time — the deprecation page names
    // Ling-3.2-flash as their successor — so they all come off the list and
    // get remapped in RETIRED_MODELS. Ling-3.3-flash (2026-12-25, MIT) is the
    // newest release and native multimodal, and the pricing page lists it on
    // the API (the OpenAI-compatible reference's allowed-value list has not
    // caught up with it yet). Ling-3.2-flash is the vendor's own flagship
    // pick and stays the default.
    models: ['Ling-3.3-flash', 'Ling-3.2-flash', 'Ling-3.2-air', 'Ling-3.1-flash', 'Ling-3.0-tiny'],
    defaultModel: 'Ling-3.2-flash',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'spark',
    label: 'Spark',
    // iFlytek MaaS: lower-case model id and ak- key prefix are the vendor's own spelling
    models: ['spark-x2.5'],
    defaultModel: 'spark-x2.5',
    keyPlaceholder: 'ak-...',
  },
  {
    id: 'longcat',
    label: 'LongCat',
    // 2.5-Preview is the multimodal tier; 2.0 stays default so a fresh config avoids a preview
    models: ['LongCat-2.5-Preview', 'LongCat-2.0'],
    defaultModel: 'LongCat-2.0',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'minimax',
    label: 'MiniMax',
    // Current text choices; saved legacy ids remain valid in provider settings.
    models: ['MiniMax-M3.1-Flash', 'MiniMax-M4', 'MiniMax-M3'],
    defaultModel: 'MiniMax-M3.1-Flash',
    keyPlaceholder: 'eyJ...',
  },
  {
    id: 'xai',
    label: 'Grok',
    // 4.7 (2026-09-21) is 2.1T / 500K context at 4.6's price. 4.6 stays the
    // default so a fresh config does not silently move to a model released
    // this month; say the word and the default follows the flagship like every
    // other provider here.
    models: ['grok-4.7', 'grok-4.6', 'grok-4.5'],
    defaultModel: 'grok-4.6',
    keyPlaceholder: 'xai-...',
  },
  {
    id: 'mistral',
    label: 'Mistral',
    // `-latest` aliases track the newest GA snapshot. Medium 3.5 is Mistral's
    // agentic tier; codestral is a code-completion/FIM model, not an agent driver.
    models: ['mistral-medium-latest', 'mistral-large-latest', 'mistral-small-latest'],
    defaultModel: 'mistral-medium-latest',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'openrouter',
    label: 'OpenRouter',
    // vendor-prefixed slugs exactly as openrouter.ai/api/v1/models lists them —
    // there is no `openai/gpt-5.6` alias there, only the per-tier ids. Shown
    // until the live catalog (several hundred ids) replaces them.
    liveModels: true,
    models: [
      'openrouter/auto',
      'anthropic/claude-opus-5.6',
      'anthropic/claude-sonnet-5.6',
      'anthropic/claude-opus-5.5',
      'anthropic/claude-fable-5.2',
      'anthropic/claude-sonnet-5',
      'openai/gpt-6.3-astra',
      'openai/gpt-6-astra',
      'openai/gpt-6-sol',
      'openai/gpt-6-luna',
      'openai/gpt-5.6-sol',
      'moonshotai/kimi-k3.1-pro',
      'moonshotai/kimi-k3',
      'minimax/minimax-m3.1-flash:free',
      'minimax/minimax-m3',
    ],
    defaultModel: 'openrouter/auto',
    keyPlaceholder: 'sk-or-...',
  },
  {
    id: 'requesty',
    label: 'Requesty',
    // Managed policy ids exactly as GET router.requesty.ai/v1/models/managed
    // lists them (2026-09-24): short stable names Requesty routes across
    // providers, used as-is in the model field. The full vendor-prefixed
    // catalog (GET /v1/models, e.g. openai/gpt-4o-mini) works too when typed
    // in. Ids ending "@eu" route through EU providers only.
    models: [
      'claude-sonnet-5',
      'claude-opus-5-6',
      'claude-sonnet-5-6',
      'claude-opus-5-5',
      'claude-opus-4-8',
      'gpt-6-sol',
      'gpt-6-luna',
      'gpt-5.6-sol',
      'gpt-5.6-terra',
      'gemini-3.7-flash',
      'deepseek-v4-pro',
      'kimi-k3',
    ],
    defaultModel: 'claude-sonnet-5',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'opper',
    label: 'Opper',
    // Pool ids exactly as GET api.opper.ai/v3/models lists them (2026-09-14):
    // a bare name is an Opper pool, and Opper picks the serving provider and
    // region per request. The vendor-prefixed catalog (anthropic/claude-sonnet-4-6,
    // azure/gpt-5, …) pins one provider and works as-is when typed in.
    // Full list at opper.ai/models.
    models: [
      'claude-sonnet-4-6',
      'claude-opus-5',
      'gpt-5.5',
      'gpt-5.4-mini',
      'gemini-3.8-flash',
      'deepseek-v4-pro',
      'kimi-k3',
      'mistral-large-2512',
    ],
    defaultModel: 'claude-sonnet-4-6',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'cheaperinference',
    label: 'Cheaper Inference',
    // Bare model ids as GET api.cheaperinference.com/v1/models lists them (the
    // chat rows, type "text"): no vendor prefix, one key for every lab. Other
    // ids from that list work as-is when typed in. Full list at
    // cheaperinference.com/#models.
    models: ['gpt-5.4-mini', 'gpt-5.4', 'claude-sonnet-5', 'gemini-3.1-pro'],
    defaultModel: 'gpt-5.4-mini',
    keyPlaceholder: 'ci_live_...',
  },
  {
    id: 'atlascloud',
    label: 'Atlas Cloud',
    // Lab-namespaced ids exactly as GET api.atlascloud.ai/v1/models lists them
    // (2026-10-08, public endpoint, no key needed); the rest of the 117-model
    // catalog works as-is when typed in. Chat, temperature and — for the
    // multimodal ids — data-URI image input are live-verified. The text-only
    // ids (deepseek-v4-*, glm-5.3, MiniMax M3) are listed in
    // modelLacksVision(); Atlas Cloud serves MiniMax M3 text-only even though
    // MiniMax's own API takes images.
    models: [
      'deepseek-ai/deepseek-v4-pro',
      'deepseek-ai/deepseek-v4-flash',
      'moonshotai/kimi-k3',
      'moonshotai/kimi-k2.6',
      'zai-org/glm-5.3',
      'zai-org/glm-5.3-flash',
      'qwen/qwen3.8-max',
      'qwen/qwen3.5-flash',
      'minimaxai/minimax-m3',
    ],
    defaultModel: 'deepseek-ai/deepseek-v4-pro',
    keyPlaceholder: 'apikey-...',
  },
  {
    id: 'runcrate',
    label: 'Runcrate',
    // Lab-namespaced ids exactly as GET api.runcrate.ai/v1/models lists them
    // (2026-10-25, public endpoint, no key needed); the rest of the catalog
    // works as-is when typed in. Chat, streaming and tool calls are
    // live-verified; image support follows each id's catalog input_modalities,
    // and the text-only ids (GLM-5.3, Qwen3.8 Flash, gpt-oss 120B) are covered
    // by modelLacksVision().
    models: [
      'deepseek-ai/DeepSeek-V4.1-Flash',
      'deepseek-ai/DeepSeek-V4.1-Flash-1017',
      'zai-org/GLM-5.3',
      'zai-org/GLM-5.3-Flash',
      'moonshotai/Kimi-K2.6',
      'Qwen/Qwen3.8-Flash',
      'openai/gpt-oss-120b',
    ],
    defaultModel: 'deepseek-ai/DeepSeek-V4.1-Flash',
    keyPlaceholder: 'rc_live_...',
  },
  {
    id: 'cloudgpu',
    label: 'CloudGPU',
    // Bare model ids exactly as GET https://cloudgpu.app/v1/models lists them
    // (2026-10-29, public endpoint, no key needed); the rest of the catalog
    // works as-is when typed in. Docs: https://cloudgpu.app/api/docs.
    // The catalog does not report input modalities, so vision follows the
    // existing modelLacksVision() rules.
    models: ['deepseek-v4.1-flash', 'deepseek-v4-pro', 'glm-5.3-flash', 'kimi-k2.6', 'minimax-m3'],
    defaultModel: 'deepseek-v4.1-flash',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'siliconflow',
    label: 'SiliconFlow',
    // Lab-namespaced ids exactly as the pricing page and GET
    // api.siliconflow.cn/v1/models (type=text&sub_type=chat) list them
    // (2026-11-02); the rest of the catalog works as-is when typed in, and a
    // Pro/<id> prefix selects the accelerated serving. OpenAI-compatible
    // /chat/completions; docs: https://api-docs.siliconflow.cn. The CN and
    // global platforms (api.siliconflow.com) do not share keys or base URLs.
    models: [
      'deepseek-ai/DeepSeek-V4.1-Flash',
      'deepseek-ai/DeepSeek-V4-Pro',
      'deepseek-ai/DeepSeek-V3.2',
      'zai-org/GLM-5.3',
      'zai-org/GLM-5.3-Flash',
      'moonshotai/Kimi-K2.7-Code',
      'Qwen/Qwen3.8-27B',
    ],
    defaultModel: 'deepseek-ai/DeepSeek-V4-Pro',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'ppio',
    label: 'PPIO',
    // Lowercase lab-namespaced ids exactly as GET <base>/models lists them for
    // the OpenAI-compatible endpoint (2026-11-02); the rest of the catalog
    // works as-is when typed in. Docs: https://ppio.com/docs/model/llm — the
    // official SDK base_url is https://api.ppio.com/openai, so the chat
    // endpoint rides /openai/v1.
    models: [
      'deepseek/deepseek-v4.1-flash',
      'deepseek/deepseek-v4-pro',
      'moonshotai/kimi-k3',
      'zai-org/glm-5.3',
      'qwen/qwen3.8-max',
      'minimax/minimax-m3.1-flash',
    ],
    defaultModel: 'deepseek/deepseek-v4.1-flash',
    keyPlaceholder: 'sk-...',
  },
  {
    id: 'opencode-zen',
    label: 'OpenCode Zen',
    // Pay-as-you-go gateway (opencode.ai/docs/zen); ids exactly as GET
    // /zen/v1/models lists them (2026-10-09). GPT-5.x/6, Grok and Muse Spark
    // are served only through the Responses API, which has no protocol here,
    // so they stay out until one exists.
    models: [
      'claude-sonnet-5',
      'claude-opus-5-6',
      'claude-sonnet-5-6',
      'claude-opus-5-5',
      'claude-opus-5',
      'claude-fable-5-2',
      'claude-fable-5-1',
      'claude-haiku-5-5',
      'gemini-3.7-flash',
      'gemini-3.1-pro',
      'kimi-k3',
      'kimi-k2.7-code',
      'deepseek-v4-pro',
      'deepseek-v4-flash',
      'glm-5.2',
      'minimax-m3.1-flash-free',
      'minimax-m3',
      'qwen3.6-plus',
    ],
    defaultModel: 'claude-sonnet-5',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'opencode-go',
    label: 'OpenCode Go',
    // $10/month subscription to open-weight coding models (opencode.ai/docs/go),
    // same key as Zen; ids exactly as GET /zen/go/v1/models lists them
    // (re-read 2026-09-30). GPT-5.6 Luna, Grok and Muse Spark are
    // Responses-only and left out for the same reason as above.
    models: [
      'kimi-k2.7-code',
      'kimi-k3',
      'kimi-k2.6',
      'glm-5.3',
      'glm-5.3-flash',
      'glm-5.2',
      'deepseek-v4-pro',
      'deepseek-v4-flash',
      'deepseek-v4.1-flash',
      'qwen3.8-max',
      'qwen3.8-flash',
      'minimax-m3',
      'mimo-v2.5-pro',
      'mimo-v2.6-pro',
      'mimo-v2.6-flash',
      'longcat-2.0',
      'longcat-2.5-preview-free',
      'hy4-preview',
      'hy3',
    ],
    defaultModel: 'kimi-k2.7-code',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'commandcode',
    label: 'Command Code',
    // Coding-plan gateway (commandcode.ai/docs/provider): one key serves
    // OpenAI Chat Completions and Anthropic Messages at
    // api.commandcode.ai/provider/v1; every plan except the $1 Go tier has
    // API access (GOAT = $10/month). Vendor-prefixed ids exactly as the CLI
    // model reference lists them (2026-11-03); the rest of the catalog works
    // as-is when typed in. Claude ids answer only on /v1/messages, so they
    // ride the Anthropic route. GPT-5.4+/6 call tools only over the Responses
    // API, which this route does not take, so GPT and Grok stay out as on the
    // OpenCode tiers.
    models: [
      'zai-org/GLM-5.3',
      'zai-org/GLM-5.2',
      'deepseek/deepseek-v4-pro',
      'deepseek/deepseek-v4.1-flash',
      'deepseek/deepseek-v4-flash',
      'moonshotai/Kimi-K2.7-Code',
      'moonshotai/Kimi-K3',
      'Qwen/Qwen3.8-Max',
      'Qwen/Qwen3.8-27B',
      'MiniMaxAI/MiniMax-M3',
      'minimax/minimax-m3.1-flash',
      'tencent/hy3-paid',
      'google/gemini-3.8-flash',
      'google/gemini-3.7-flash',
    ],
    defaultModel: 'zai-org/GLM-5.3',
    keyPlaceholder: 'CMD API key',
  },
  {
    id: 'opendesign',
    label: 'OpenDesign',
    // OpenDesign Router (router.open-design.ai): one key serves every lab it
    // carries, over the OpenAI Chat Completions route at
    // https://amr-link.open-design.ai/v1 and the Anthropic Messages route at
    // the bare root. Bare model ids exactly as the router's own catalogue
    // lists them (read 2026-12-25); the 24 text models below are the
    // `data-model-id` values of the router's model grid. The rest of the
    // catalog is image/video/audio/3D and lives on the async media route
    // (/api/v1/media), which this chat-only adapter does not speak.
    models: [
      'kimi-k3.1-pro',
      'kimi-k3',
      'kimi-k2.7-code',
      'deepseek-v4-pro',
      'deepseek-v4-flash',
      'deepseek-v4.1-flash',
      'deepseek-v4.1-flash-eco',
      'glm-5.4',
      'glm-5.3',
      'glm-5.3-flash',
      'glm-5.3-flashx',
      'glm-5.2',
      'hy4',
      'hy4-flash',
      'hy4-preview',
      'qwen4-max',
      'qwen3.8-max',
      'qwen3.8-27b',
      'qwen3.7-max',
      'mimo-v2.6-pro',
      'mimo-v2.6-flash',
      'minimax-m4',
      'minimax-m3.1-flash',
      'minimax-m3',
    ],
    defaultModel: 'kimi-k3.1-pro',
    keyPlaceholder: 'API Key',
  },
  {
    id: 'custom',
    label: 'Custom',
    models: [],
    defaultModel: '',
    keyPlaceholder: 'API Key',
    needsBaseUrl: true,
  },
]

/**
 * Fresh settings with every provider's default model and an empty key,
 * except providers listed in `defaultApiKeys` (e.g. an app-specific
 * preconfigured Anthropic key). Callers own that policy; this package
 * has no hardcoded keys.
 */
export function defaultAiSettings(
  defaultApiKeys?: Partial<Record<AiProviderId, string>>,
): AiSettings {
  const providers = {} as AiSettings['providers']
  for (const meta of AI_PROVIDERS) {
    providers[meta.id] = {
      apiKey: defaultApiKeys?.[meta.id] ?? '',
      model: meta.defaultModel,
      baseUrl: meta.needsBaseUrl ? '' : undefined,
      cliPath: meta.needsCliPath ? '' : undefined,
    }
  }
  return {
    provider: 'genspark',
    providers,
    gskToolsEnabled: true,
    media: defaultAiMediaSettings(),
    search: defaultAiSearchSettings(),
  }
}

/** false only on an explicit opt-out; absent (pre-toggle settings files) means on */
export function cloudToolsEnabled(settings: Pick<AiSettings, 'gskToolsEnabled'>): boolean {
  return settings.gskToolsEnabled !== false
}

/**
 * The stored provider selection is honored only when its config is usable
 * (api-key providers need a key and a model id; custom also needs a base URL).
 * Codex can auto-discover its executable. Anything else — including unknown
 * ids from a hand-edited
 * settings file — falls back to genspark, so a half-filled setup degrades
 * to the signed-in default instead of silently disabling AI.
 */
export function activeProvider(settings: AiSettings): AiProviderId {
  const provider = settings.provider
  if (provider === 'genspark') return 'genspark'
  const meta = AI_PROVIDERS.find((m) => m.id === provider)
  const config = settings.providers?.[provider]
  if (!meta || !config) return 'genspark'
  if (meta.needsCliPath) return provider
  // Trim-aware: in-memory settings bypass the trimConfigs applied to
  // persisted files, and a whitespace-only key/URL/model is a 401, not a config.
  if (!config.model?.trim()) return 'genspark'
  if (meta.needsBaseUrl) {
    // Custom OpenAI-compatible endpoints (Ollama, LM Studio, vLLM) accept
    // anonymous requests: base URL + model suffice, the key stays optional.
    if (!config.baseUrl?.trim()) return 'genspark'
    return provider
  }
  if (!config.apiKey?.trim()) return 'genspark'
  return provider
}

/**
 * Model ids a vendor has stopped serving, mapped to their replacement. A
 * stored selection outlives the provider list, so without this remap an old
 * settings file keeps sending an id the API now rejects.
 */
const RETIRED_MODELS: Partial<Record<AiProviderId, Record<string, string>>> = {
  // chat/reasoner retired 2026-07-24 (thinking became a request parameter);
  // V4 Flash and V4 Flash Vision Exp retired 2026-09-10 in favour of V4.1
  // Flash; every one of them, and the Genspark pool spelling that was the
  // listed id until 0.11, now resolves to the vendor's own `deepseek-flash`.
  deepseek: {
    'deepseek-chat': 'deepseek-flash',
    'deepseek-reasoner': 'deepseek-flash',
    'deepseek-v4-flash': 'deepseek-flash',
    'deepseek-v4-flash-vision-exp': 'deepseek-flash',
    [DEEPSEEK_V41_FLASH]: 'deepseek-flash',
  },
  // proxy stopped serving bare gpt-5.6 (400) and removed the gemini route
  // entirely (405), verified 2026-08-31; gemini selections fall back to
  // Opus, the provider default of that day, since no gemini id is served at all
  // 5-Turbo left the Z.ai price card late 2026-08; 5.3 Flash is the cheap tier now
  glm: { 'glm-5-turbo': 'glm-5.3-flash' },
  genspark: {
    'gpt-5.6': 'gpt-5.6-terra',
    'gemini-3.1-pro-preview': 'claude-opus-5-5',
    'gemini-3-flash-preview': 'claude-opus-5-5',
    'gemini-3.7-flash': 'claude-opus-5-5',
    'claude-opus-4-7': 'claude-opus-5-5',
    'claude-opus-4-8': 'claude-opus-5-5',
  },
  // Ant retired the 2.6 generation on 2026-11-15 (the deprecation page names
  // Ling-3.1-flash as the successor for it and for Ring-2.6-1T) and both
  // Ling-3.0-flash and Ling-3.0-flash-VL stop serving on 2026-12-31 00:00
  // Beijing time (Ling-3.2-flash is the successor the page names for them),
  // so a stored selection moves there instead of erroring.
  ling: {
    'Ling-2.6-1T': 'Ling-3.1-flash',
    'Ring-2.6-1T': 'Ling-3.1-flash',
    'Ling-2.6-flash': 'Ling-3.1-flash',
    'Ling-3.0-flash': 'Ling-3.2-flash',
    'Ling-3.0-flash-VL': 'Ling-3.2-flash',
  },
}

/**
 * Per-turn output cap applied when the settings carry none. The historic 8192
 * was the budget a reasoning model burns on thinking before it writes any prose,
 * and too small for a large sheet DSL or long-form generation in one turn. Models
 * whose own ceiling is lower reject this and are retried at that ceiling
 * (see output-cap.ts).
 */
export const DEFAULT_MAX_OUTPUT_TOKENS = 32768
/** bounds accepted for AiSettings.maxOutputTokens: below the first a short answer cannot even finish, above the second one turn risks the whole context window */
export const MIN_MAX_OUTPUT_TOKENS = 1024
export const MAX_MAX_OUTPUT_TOKENS = 131072

/** Out-of-range or non-finite input falls back to a bound / the default (a mistyped settings field must not kill AI features) */
export function clampMaxOutputTokens(value: unknown): number {
  const n = typeof value === 'number' ? Math.floor(value) : Number.NaN
  if (!Number.isFinite(n)) return DEFAULT_MAX_OUTPUT_TOKENS
  return Math.min(MAX_MAX_OUTPUT_TOKENS, Math.max(MIN_MAX_OUTPUT_TOKENS, n))
}

/** The effective per-turn output cap of a settings object (clamped; absent → default) */
export function maxOutputTokensOf(
  settings: Pick<AiSettings, 'maxOutputTokens'> | null | undefined,
): number {
  return settings?.maxOutputTokens === undefined
    ? DEFAULT_MAX_OUTPUT_TOKENS
    : clampMaxOutputTokens(settings.maxOutputTokens)
}

const str = (v: unknown): string => (typeof v === 'string' ? v.trim() : '')

function isRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
}

function mergeProviderConfigs(
  defaults: AiSettings['providers'],
  stored: Record<string, unknown>,
): Record<string, unknown> {
  const merged: Record<string, unknown> = { ...defaults }
  for (const [id, config] of Object.entries(stored)) {
    if (isRecord(config)) merged[id] = config
  }
  return merged
}

/** pasted keys/URLs/model ids often carry stray whitespace, which turns into a 401 with a valid key */
function trimConfigs(providers: Record<string, unknown>): AiSettings['providers'] {
  const trimmed: Record<string, unknown> = {}
  for (const [id, config] of Object.entries(providers)) {
    if (!isRecord(config)) continue
    // A stored profile is user data like the rest: normalizeCustomProfile
    // bounds and drops what it cannot honor (an absent/empty one stays absent).
    const profile = normalizeCustomProfile(config.profile)
    trimmed[id] = {
      ...config,
      apiKey: str(config.apiKey),
      model: str(config.model),
      ...(config.baseUrl !== undefined ? { baseUrl: str(config.baseUrl) } : {}),
      ...(config.cliPath !== undefined ? { cliPath: str(config.cliPath) } : {}),
      ...(profile ? { profile } : {}),
    }
  }
  return trimmed as AiSettings['providers']
}

function migrateRetiredModels(providers: AiSettings['providers']): AiSettings['providers'] {
  const migrated = { ...providers }
  for (const [id, replacements] of Object.entries(RETIRED_MODELS)) {
    const config = migrated[id as AiProviderId]
    const replacement = config?.model ? replacements[config.model] : undefined
    if (replacement) migrated[id as AiProviderId] = { ...config, model: replacement }
  }
  return migrated
}

/**
 * Merge on-disk settings over freshly computed defaults, migrating the
 * pre-provider shape (a single OpenAI-compatible endpoint) into the
 * "custom" provider slot. `stored` is whatever the caller read from its
 * settings file (already JSON-parsed); this function does no file I/O.
 */
export function resolveAiSettings(stored: unknown, defaults: AiSettings): AiSettings {
  const settings = (isRecord(stored) ? stored : {}) as Partial<AiSettings> & LegacyAiSettings
  const storedProviders = isRecord(settings.providers) ? settings.providers : undefined
  if (!storedProviders) {
    if (settings.apiKey) {
      defaults.providers.custom = {
        apiKey: str(settings.apiKey),
        model: str(settings.model),
        baseUrl: str(settings.baseUrl) || 'https://api.openai.com/v1',
      }
    }
    return resolveCustomEndpoints(defaults)
  }
  return resolveCustomEndpoints({
    provider: settings.provider ?? defaults.provider,
    customEndpoints: settings.customEndpoints,
    customEndpoint: settings.customEndpoint,
    // Trim before migrating: a pasted " deepseek-reasoner " must still hit
    // the retired-id remap instead of being sent to the API verbatim.
    providers: migrateRetiredModels(
      trimConfigs(mergeProviderConfigs(defaults.providers, storedProviders)),
    ),
    gskToolsEnabled: settings.gskToolsEnabled ?? defaults.gskToolsEnabled ?? true,
    media: resolveAiMediaSettings(settings.media ?? defaults.media),
    search: resolveAiSearchSettings(settings.search ?? defaults.search),
    // clamped on read: a hand-edited settings file with an absurd cap must not be
    // forwarded to the endpoint verbatim
    ...(settings.maxOutputTokens !== undefined || defaults.maxOutputTokens !== undefined
      ? {
          maxOutputTokens: clampMaxOutputTokens(
            settings.maxOutputTokens ?? defaults.maxOutputTokens,
          ),
        }
      : {}),
  })
}
