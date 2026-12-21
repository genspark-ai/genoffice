import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { aiFetch, dispatcherWithTimeouts, setRescueFetch } from '../src/fetch'
import { createEndpointWatchdog, watchdogBudgetMs } from '../src/watchdog'

const GLOBAL_DISPATCHER = Symbol.for('undici.globalDispatcher.1')
const globals = globalThis as Record<symbol, unknown>

type Dispatch = (options: Record<string, unknown>, handler: unknown) => boolean

function timeoutError(code: string): Error {
  return Object.assign(new TypeError('fetch failed'), { cause: { code } })
}

describe('aiFetch under a watchdog budget longer than the HTTP stack allows', () => {
  let installed: unknown
  const dispatched: Record<string, unknown>[] = []
  const proxyDispatcher = {
    dispatch: ((options) => {
      dispatched.push(options)
      return true
    }) as Dispatch,
    compose(interceptor: (dispatch: Dispatch) => Dispatch) {
      return { dispatch: interceptor(this.dispatch) }
    },
  }

  beforeEach(() => {
    new Headers()
    installed = globals[GLOBAL_DISPATCHER]
    globals[GLOBAL_DISPATCHER] = proxyDispatcher
    dispatched.length = 0
  })

  afterEach(() => {
    globals[GLOBAL_DISPATCHER] = installed
    setRescueFetch(null)
    vi.unstubAllGlobals()
  })

  const stubFetch = (impl: () => Promise<Response> = () => Promise.resolve(new Response('ok'))) => {
    const fetchMock = vi.fn(impl)
    vi.stubGlobal('fetch', fetchMock)
    return fetchMock as unknown as { mock: { calls: [string, Record<string, unknown>][] } }
  }

  it('knows the budget of a watchdog signal and of no other', () => {
    expect(watchdogBudgetMs(createEndpointWatchdog(undefined, undefined).signal)).toBe(180_000)
    expect(watchdogBudgetMs(createEndpointWatchdog(undefined, 900_000).signal)).toBe(900_000)
    expect(watchdogBudgetMs(new AbortController().signal)).toBeUndefined()
    expect(watchdogBudgetMs(undefined)).toBeUndefined()
  })

  it('passes default-budget and unwatched requests through untouched', async () => {
    const fetchMock = stubFetch()
    await aiFetch('http://127.0.0.1:1/v1', {
      signal: createEndpointWatchdog(undefined, undefined).signal,
    })
    await aiFetch('http://127.0.0.1:1/v1', {
      signal: createEndpointWatchdog(undefined, 240_000).signal,
    })
    await aiFetch('http://127.0.0.1:1/v1', {})
    for (const [, init] of fetchMock.mock.calls) expect(init).not.toHaveProperty('dispatcher')
  })

  it('sends a long-budget request through the installed dispatcher with timeouts past its budget', async () => {
    const fetchMock = stubFetch()
    const wd = createEndpointWatchdog(undefined, 900_000)
    await aiFetch('http://127.0.0.1:1/v1', { method: 'POST', body: '{}', signal: wd.signal })
    const init = fetchMock.mock.calls[0]![1]
    expect(init.signal).toBe(wd.signal)
    expect(init.body).toBe('{}')
    const composed = init.dispatcher as { dispatch: Dispatch }
    composed.dispatch({ origin: 'http://127.0.0.1:1', path: '/v1' }, {})
    expect(dispatched).toHaveLength(1)
    expect(dispatched[0]).toMatchObject({ origin: 'http://127.0.0.1:1', path: '/v1' })
    expect(dispatched[0]!.headersTimeout).toBeGreaterThan(900_000)
    expect(dispatched[0]!.bodyTimeout).toBeGreaterThan(900_000)
  })

  it('never resends a long-budget request because the HTTP stack timed out', async () => {
    globals[GLOBAL_DISPATCHER] = { dispatch: () => true }
    const fetchMock = stubFetch(() => Promise.reject(timeoutError('UND_ERR_HEADERS_TIMEOUT')))
    const rescue = vi.fn(() => Promise.resolve(new Response('rescued')))
    setRescueFetch(rescue)
    const wd = createEndpointWatchdog(undefined, 900_000)
    await expect(aiFetch('http://127.0.0.1:1/v1', { signal: wd.signal })).rejects.toThrow(
      'fetch failed',
    )
    expect(fetchMock.mock.calls[0]![1]).not.toHaveProperty('dispatcher')
    expect(rescue).not.toHaveBeenCalled()
  })

  it('still rescues a long-budget request from a network failure, without the dispatcher', async () => {
    stubFetch(() => Promise.reject(timeoutError('ECONNRESET')))
    const rescue = vi.fn((_url: string, _init?: RequestInit) =>
      Promise.resolve(new Response('rescued')),
    )
    setRescueFetch(rescue)
    const wd = createEndpointWatchdog(undefined, 900_000)
    const response = await aiFetch('http://127.0.0.1:1/v1', { signal: wd.signal })
    expect(await response.text()).toBe('rescued')
    expect(rescue.mock.calls[0]![1]).not.toHaveProperty('dispatcher')
  })

  it('keeps rescuing a default-budget request whatever the failure', async () => {
    stubFetch(() => Promise.reject(timeoutError('UND_ERR_HEADERS_TIMEOUT')))
    const rescue = vi.fn(() => Promise.resolve(new Response('rescued')))
    setRescueFetch(rescue)
    const wd = createEndpointWatchdog(undefined, undefined)
    const response = await aiFetch('http://127.0.0.1:1/v1', { signal: wd.signal })
    expect(await response.text()).toBe('rescued')
  })
})

describe('HTTP timeouts on a real socket', () => {
  const HEADER_DELAY_MS = 1_200
  let server: Server
  let url: string
  let installed: unknown

  beforeEach(async () => {
    server = createServer((req, res) => {
      if (req.url === '/body') {
        res.writeHead(200)
        res.write('a')
        setTimeout(() => res.end('b'), HEADER_DELAY_MS)
      } else {
        setTimeout(() => {
          res.writeHead(200)
          res.end('ok')
        }, HEADER_DELAY_MS)
      }
    })
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
    url = `http://127.0.0.1:${(server.address() as AddressInfo).port}`
    new Headers()
    installed = globals[GLOBAL_DISPATCHER]
  })

  afterEach(async () => {
    globals[GLOBAL_DISPATCHER] = installed
    server.closeAllConnections()
    await new Promise((resolve) => server.close(resolve))
  })

  const causeCode = (run: Promise<unknown>) =>
    run.then(
      () => 'ok',
      (e: { cause?: { code?: string } }) => e.cause?.code,
    )

  it('the composed dispatcher decides when silent headers and a silent body are given up on', async () => {
    const short = { dispatcher: dispatcherWithTimeouts(200) } as RequestInit
    expect(await causeCode(fetch(url, short))).toBe('UND_ERR_HEADERS_TIMEOUT')
    expect(await causeCode(fetch(`${url}/body`, short).then((r) => r.text()))).toBe(
      'UND_ERR_BODY_TIMEOUT',
    )
    const long = { dispatcher: dispatcherWithTimeouts(10_000) } as RequestInit
    expect(await (await fetch(url, long)).text()).toBe('ok')
  })

  it('a long-budget request outlives a stack limit that cuts a default one', async () => {
    // stands in for the stack's 300s default
    globals[GLOBAL_DISPATCHER] = (
      installed as { compose(i: (dispatch: Dispatch) => Dispatch): unknown }
    ).compose(
      (dispatch) => (options, handler) =>
        dispatch({ headersTimeout: 200, bodyTimeout: 200, ...options }, handler),
    )
    const quick = createEndpointWatchdog(undefined, undefined)
    expect(await causeCode(aiFetch(url, { signal: quick.signal }))).toBe('UND_ERR_HEADERS_TIMEOUT')
    const patient = createEndpointWatchdog(undefined, 900_000)
    const headers = await aiFetch(url, { signal: patient.signal })
    expect(await headers.text()).toBe('ok')
    const body = await aiFetch(`${url}/body`, { signal: patient.signal })
    expect(await body.text()).toBe('ab')
  })
})
