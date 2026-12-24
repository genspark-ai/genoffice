import type { OpenDocumentTab } from '../../shared/tabs-api'
import type { VoiceTool } from './voice-agent'

export interface CloseHost {
  documents(): Promise<OpenDocumentTab[]>
  /** closes one tab through the save prompt its close button would raise; resolves once that is answered */
  closeTab(id: string): Promise<void>
  /** opens the file closed last again; false when there is none */
  reopenClosed(): boolean
  /** what of GenOffice is on top: its main window, another window of it, or a system dialog */
  front(): Promise<'main' | 'window' | 'dialog'>
  /** false where a system dialog cannot be told from the window behind it */
  seesDialogs: boolean
  /** a close is waiting for the user; the returned call ends that */
  asking(): () => void
  /** a close asked for earlier has not ended yet */
  waiting(): boolean
}

const ASKING = 'is not closed yet'
export const CLOSE_WAITS = { pollMs: 150, promptMs: 1500, capMs: 10_000 }

const quoted = (tabs: OpenDocumentTab[]): string => tabs.map((tab) => `"${tab.title}"`).join(', ')

function chosen(tabs: OpenDocumentTab[], args: Record<string, unknown>): OpenDocumentTab[] {
  const which = String(args.which ?? '').trim()
  if (which === 'all') return tabs
  if (which === 'others') return tabs.filter((tab) => !tab.active)
  const wanted = String(args.title ?? '')
    .trim()
    .toLowerCase()
  if (!wanted) return tabs.filter((tab) => tab.active)
  const exact = tabs.filter((tab) => tab.title.toLowerCase() === wanted)
  // two tabs of one title: the one in front is the one meant
  if (exact.length) return [exact.find((tab) => tab.active) ?? exact[0]!]
  const partial = tabs.filter((tab) => tab.title.toLowerCase().includes(wanted))
  if (partial.length > 1)
    throw new Error(`"${String(args.title)}" fits ${quoted(partial)}: give one full title`)
  return partial
}

type Outcome = 'closed' | 'kept' | 'prompt' | 'slow'

/** One close, followed until the tab is gone, the user kept it, or something stands in the way. */
async function closeOne(
  host: CloseHost,
  tab: OpenDocumentTab,
  waits: typeof CLOSE_WAITS,
): Promise<Outcome> {
  let settled = false
  const releases: Array<() => void> = []
  const closing = host.closeTab(tab.id).finally(() => {
    settled = true
    for (const release of releases) release()
  })
  closing.catch(() => {})
  const began = Date.now()
  const blocked = async (): Promise<Outcome | null> => {
    if ((await host.front()) === 'dialog') return 'prompt'
    const waited = Date.now() - began
    // where the dialog cannot be seen, unsaved changes are what tells that one is up
    if (!host.seesDialogs && tab.dirty && waited >= waits.promptMs) return 'prompt'
    return waited >= waits.capMs ? 'slow' : null
  }
  let outcome: Outcome | null = null
  while (!settled && !(outcome = await blocked()))
    await new Promise((resolve) => setTimeout(resolve, waits.pollMs))
  if (settled)
    return (await host.documents()).some((open) => open.id === tab.id) ? 'kept' : 'closed'
  releases.push(host.asking())
  return outcome!
}

export function closeTools(host: CloseHost, waits = CLOSE_WAITS): VoiceTool[] {
  return [
    {
      name: 'close_document',
      description:
        'Closes a tab of GenOffice: the one in front, or the open document with that title. which closes several: "others" all but the one in front, "all" every one. A document with unsaved changes is not closed: GenOffice asks about them in a dialog, and the answer is the user\'s.',
      parameters: {
        type: 'object',
        properties: {
          title: { type: 'string', description: 'its title, as listed' },
          which: { type: 'string', enum: ['others', 'all'] },
        },
      },
      mutates: true,
      news: (result) => result.includes(ASKING),
      run: async (args) => {
        const front = await host.front()
        if (front === 'dialog')
          throw new Error('A dialog of GenOffice is open: nothing is closed before it is answered.')
        // a prompt that cannot be seen is still open for as long as its close has not ended
        if (host.waiting())
          throw new Error(
            'A document asked to close earlier is not closed yet, and may be asking about unsaved changes in a dialog: nothing is closed before that ends.',
          )
        const named = Boolean(args.which || String(args.title ?? '').trim())
        if (front === 'window' && !named)
          throw new Error(
            'Another window of GenOffice is in front, not a tab: closing a window is left to the user.',
          )
        const targets = chosen(await host.documents(), args)
        if (!targets.length) {
          if (args.which) throw new Error('no other document is open')
          throw new Error(
            named
              ? `no tab is called "${String(args.title)}"; a document in a window of its own is closed by the user`
              : 'no document is in front: the home page stays open',
          )
        }
        // the ones that close without a question go first: the first question ends the round
        const order = [...targets].sort((a, b) => Number(a.dirty) - Number(b.dirty))
        const closed: OpenDocumentTab[] = []
        let stopped: { tab: OpenDocumentTab; outcome: Outcome } | undefined
        for (const tab of order) {
          const outcome = await closeOne(host, tab, waits)
          if (outcome === 'closed') closed.push(tab)
          else {
            stopped = { tab, outcome }
            break
          }
        }
        const done = closed.length ? `Closed ${quoted(closed)}. ` : ''
        if (!stopped) return JSON.stringify({ summary: done.trim() })
        const rest = order.slice(closed.length + 1)
        const left = rest.length ? ` Still open and not tried: ${quoted(rest)}.` : ''
        const title = `"${stopped.tab.title}"`
        if (stopped.outcome === 'kept')
          throw new Error(`${done}${title} stayed open: its close was cancelled.${left}`)
        const why =
          stopped.outcome === 'prompt'
            ? "it has unsaved changes and GenOffice is asking in a dialog whether to save them. That answer is the user's: ask in one sentence whether to save them"
            : 'GenOffice is still closing it, or is asking about it in a dialog. Say that it has not closed yet'
        return JSON.stringify({
          summary: `${done}${title} ${ASKING}: ${why}, and press nothing in a dialog in this command.${left}`,
        })
      },
    },
    {
      name: 'reopen_document',
      description: 'Opens the document that was closed last again, when it was a saved file.',
      parameters: { type: 'object', properties: {} },
      mutates: true,
      run: async () => {
        if (!host.reopenClosed()) throw new Error('no closed document can be opened again')
        return JSON.stringify({ summary: 'Opened the document closed last again' })
      },
    },
  ]
}
