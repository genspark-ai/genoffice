/**
 * In Electron main processes AI requests run on Node's fetch (undici), which
 * connects directly instead of going through Chromium's network stack. Under
 * VPN/tun setups those direct connections can get reset (ECONNRESET) while
 * Chromium traffic — login, renderer fetches — works fine. Main processes
 * inject Electron's net.fetch here as a rescue path: when the primary fetch
 * fails at the network layer, the request is retried once over the Chromium
 * stack. Renderers never inject one (their fetch already is Chromium's).
 */

import { isGskProxyRequest, nativeAdmission } from './native-admission'
import { watchdogBudgetMs } from './watchdog'

type FetchLike = (url: string, init?: RequestInit) => Promise<Response>

let rescueFetch: FetchLike | null = null

export function setRescueFetch(fn: FetchLike | null): void {
  rescueFetch = fn
}

/**
 * Node's fetch announces itself as a bare `node`, which gateways that watch
 * for anonymous automation treat as abusive traffic (OpenCode Go requires
 * clients to identify themselves and flags "broad" user agents). Main
 * processes refine the default with the app version.
 */
export const AI_DEFAULT_USER_AGENT = 'GenOffice'

let userAgent = AI_DEFAULT_USER_AGENT

export function setAiUserAgent(ua: string): void {
  userAgent = ua || AI_DEFAULT_USER_AGENT
}

/** protocols pass plain header records; keep that shape so callers can read the request back */
export function withUserAgent(init: RequestInit): RequestInit {
  const given = init.headers
  const headers: Record<string, string> = {}
  if (given instanceof Headers) given.forEach((value, name) => (headers[name] = value))
  else if (Array.isArray(given)) for (const [name, value] of given) headers[name] = value
  else Object.assign(headers, given)
  if (!Object.keys(headers).some((name) => name.toLowerCase() === 'user-agent')) {
    headers['User-Agent'] = userAgent
  }
  return { ...init, headers }
}

const GSK_APP_HEADER = 'X-Genspark-App'
let gskAppId = ''

/** The id is supplied by the official build; builds without one send no app header. */
export function setGskAppId(id: string | null): void {
  gskAppId = id ?? ''
}

function withGskApp(url: string, init: RequestInit): RequestInit {
  if (!gskAppId) return init
  const headers = init.headers as Record<string, string>
  if (!isGskProxyRequest(url, new Headers(headers))) return init
  return { ...init, headers: { ...headers, [GSK_APP_HEADER]: gskAppId } }
}

/**
 * A 403 with an HTML body is an edge block page (bot management, WAF), not an API
 * answer. Those edges score the Node network stack's TLS fingerprint differently
 * from Chromium's, so the rescue fetch (Electron net.fetch) often gets through.
 */
function isBlockPage(response: Response): boolean {
  return (
    response.status === 403 && (response.headers.get('content-type') || '').includes('text/html')
  )
}

/** Node's fetch (undici) gives up on its own after this long without headers or without body bytes */
const HTTP_STACK_TIMEOUT_MS = 300_000
/** keeps the HTTP layer's limit behind the watchdog's, so the watchdog is the one that reports */
const HTTP_TIMEOUT_MARGIN_MS = 30_000

type Dispatch = (options: object, handler: unknown) => boolean
interface ComposableDispatcher {
  compose(interceptor: (dispatch: Dispatch) => Dispatch): unknown
}

/**
 * The dispatcher Node's fetch is using, with its header and body timeouts
 * replaced. It wraps the process-wide one (where the apps install their proxy
 * dispatcher) instead of building a new one, so proxy, NO_PROXY and connection
 * handling stay whatever they are. Undefined where there is none to wrap
 * (renderers, a runtime whose dispatcher cannot be composed).
 */
export function dispatcherWithTimeouts(timeoutMs: number): unknown {
  // Node creates its dispatcher on first use of the fetch API
  new Headers()
  const current = (globalThis as Record<symbol, unknown>)[
    Symbol.for('undici.globalDispatcher.1')
  ] as Partial<ComposableDispatcher> | undefined
  if (typeof current?.compose !== 'function') return undefined
  return current.compose(
    (dispatch) => (options, handler) =>
      dispatch({ ...options, headersTimeout: timeoutMs, bodyTimeout: timeoutMs }, handler),
  )
}

function isHttpStackTimeout(error: unknown): boolean {
  const e = error as { code?: unknown; cause?: { code?: unknown } } | null
  const code = e?.cause?.code ?? e?.code
  return code === 'UND_ERR_HEADERS_TIMEOUT' || code === 'UND_ERR_BODY_TIMEOUT'
}

export async function aiFetch(url: string, rawInit: RequestInit): Promise<Response> {
  const init = await nativeAdmission.prepare(url, withGskApp(url, withUserAgent(rawInit)), (u, i) =>
    fetch(u, i),
  )
  const signal = init.signal as AbortSignal | null | undefined
  const budgetMs = watchdogBudgetMs(signal)
  const outlastsHttpStack =
    budgetMs !== undefined && budgetMs + HTTP_TIMEOUT_MARGIN_MS > HTTP_STACK_TIMEOUT_MS
  const dispatcher = outlastsHttpStack
    ? dispatcherWithTimeouts(budgetMs + HTTP_TIMEOUT_MARGIN_MS)
    : undefined
  let response: Response
  try {
    response = await fetch(url, dispatcher ? ({ ...init, dispatcher } as RequestInit) : init)
  } catch (primaryError) {
    if (!rescueFetch || signal?.aborted) throw primaryError
    // a request allowed to wait this long was not cut by the network: sending the prompt again would start it over
    if (outlastsHttpStack && isHttpStackTimeout(primaryError)) throw primaryError
    console.warn('[ai-provider] fetch failed, retrying via rescue fetch:', String(primaryError))
    try {
      return await rescueFetch(url, init)
    } catch {
      throw primaryError
    }
  }
  const resendable = init.body == null || typeof init.body === 'string'
  if (rescueFetch && resendable && !signal?.aborted && isBlockPage(response)) {
    console.warn(
      '[ai-provider] 403 block page from',
      new URL(url).host,
      '- retrying via rescue fetch',
    )
    try {
      const rescued = await rescueFetch(url, init)
      if (!isBlockPage(rescued)) return rescued
    } catch {
      // fall through to the primary response
    }
  }
  return response
}
