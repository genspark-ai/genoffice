/**
 * A host for an editor running in a frame of another editor's page (Word
 * shows a PDF in the PDF editor, framed in its own window). The frame does not
 * choose a host of its own: every operation that reaches the user's files is
 * relayed to the embedding page, which runs it on the host it already has
 * (local browser, Foundry or desktop). So a PDF saved from inside Word lands
 * where Word's documents land, and there is one place that decides.
 *
 * Preferences and recovery drafts are browser storage of the shared origin,
 * which the frame reads directly. Both sides check the other is the expected
 * window of the same origin; a message from anywhere else is ignored.
 */
import { createIndexedDbDraftStore, createLocalPrefStore } from './stores'
import type {
  ExportRequest,
  HostDocument,
  OfficeApp,
  OfficeHost,
  PickOptions,
  SaveRequest,
} from './types'

const REQUEST = 'genoffice:frame-host'
const REPLY = 'genoffice:frame-host-reply'

type Method = 'initialDocument' | 'pickDocument' | 'saveDocument' | 'exportFile' | 'userName'
const METHODS: ReadonlySet<string> = new Set<Method>([
  'initialDocument',
  'pickDocument',
  'saveDocument',
  'exportFile',
  'userName',
])

interface RequestMessage {
  type: typeof REQUEST
  id: number
  method: Method
  args: unknown[]
}

interface ReplyMessage {
  type: typeof REPLY
  id: number
  ok: boolean
  value?: unknown
  error?: string
}

/**
 * The frame side: an OfficeHost whose file operations run in `parent`.
 * `kind` is the parent host's kind, which editors read to word their prompts.
 */
export function createFrameHost(
  parent: Window,
  kind: OfficeHost['kind'],
  origin: string = location.origin,
): OfficeHost {
  let seq = 0
  const pending = new Map<number, { resolve(value: unknown): void; reject(error: Error): void }>()
  window.addEventListener('message', (event: MessageEvent) => {
    if (event.source !== parent || event.origin !== origin) return
    const data = event.data as ReplyMessage
    if (data?.type !== REPLY) return
    const call = pending.get(data.id)
    if (!call) return
    pending.delete(data.id)
    if (data.ok) call.resolve(data.value)
    else call.reject(new Error(data.error ?? 'The host operation failed'))
  })
  const call = <T>(method: Method, ...args: unknown[]): Promise<T> =>
    new Promise<T>((resolve, reject) => {
      const id = ++seq
      pending.set(id, { resolve: resolve as (value: unknown) => void, reject })
      parent.postMessage({ type: REQUEST, id, method, args } satisfies RequestMessage, origin)
    })
  return {
    kind,
    // the document the embedding page opened this frame for
    initialDocument: (app: OfficeApp) => call<HostDocument | null>('initialDocument', app),
    pickDocument: (options: PickOptions) => call<HostDocument | null>('pickDocument', options),
    saveDocument: (request: SaveRequest) => call('saveDocument', request),
    exportFile: (request: ExportRequest) => call('exportFile', request),
    userName: () => call<string>('userName'),
    prefs: createLocalPrefStore(),
    drafts: createIndexedDbDraftStore(),
  }
}

/**
 * The embedding side: answers `frame`'s host requests with `host` (whose
 * initialDocument is the document the frame shows). Returns a function that
 * stops answering.
 */
export function serveFrameHost(
  frame: () => Window | null,
  host: () => OfficeHost,
  origin: string = location.origin,
): () => void {
  const onMessage = (event: MessageEvent) => {
    const source = frame()
    if (!source || event.source !== source || event.origin !== origin) return
    const data = event.data as RequestMessage
    if (data?.type !== REQUEST || !METHODS.has(data.method) || !Array.isArray(data.args)) return
    const reply = (message: Omit<ReplyMessage, 'type' | 'id'>) =>
      source.postMessage({ type: REPLY, id: data.id, ...message } satisfies ReplyMessage, origin)
    const target = host()
    const run = target[data.method] as (...args: unknown[]) => Promise<unknown>
    Promise.resolve()
      .then(() => run.apply(target, data.args))
      .then(
        (value) => reply({ ok: true, value }),
        (error: unknown) =>
          reply({ ok: false, error: error instanceof Error ? error.message : String(error) }),
      )
  }
  window.addEventListener('message', onMessage)
  return () => window.removeEventListener('message', onMessage)
}
