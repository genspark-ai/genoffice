import type { ControlReply, ControlTarget, ControlView } from '@genoffice/cli/control-protocol'
import type { VoiceTool } from './voice-agent'

/** Tab kinds whose page answers a view request. */
export const VIEW_KINDS = new Set(['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html'])

export type ViewAsk = { cmd: 'view'; view: ControlView } | { cmd: 'goto'; target: ControlTarget }

/** The tab in front, as far as moving its view goes. */
export interface ViewFront {
  kind: string
  ask(request: ViewAsk): Promise<ControlReply>
}

const STEPS = ['down', 'up', 'left', 'right', 'next', 'previous', 'start', 'end'] as const
type Step = (typeof STEPS)[number]

const EDGE: Record<Step, string> = {
  down: 'end',
  right: 'end',
  next: 'end',
  end: 'end',
  up: 'start',
  left: 'start',
  previous: 'start',
  start: 'start',
}

async function landed(front: ViewFront, request: ViewAsk): Promise<{ moved: boolean; at: string }> {
  const reply = await front.ask(request)
  if (!reply.ok) throw new Error(reply.error.message)
  const { moved, at, sheet, range } = reply.result as Record<string, unknown>
  return request.cmd === 'goto'
    ? { moved: true, at: `sheet ${String(sheet)}, ${String(range)}` }
    : { moved: moved !== false, at: String(at ?? '') }
}

/**
 * Moving what the document in front shows. Nothing is pressed and no screenshot is needed
 * afterwards: the page moves itself and says where it is, so the command can end on the call.
 */
export function viewTools(current: () => ViewFront | null): VoiceTool[] {
  const front = (): ViewFront => {
    const tab = current()
    if (!tab || !VIEW_KINDS.has(tab.kind)) throw new Error('No document is in front to move.')
    return tab
  }
  return [
    {
      name: 'move_view',
      description:
        'Move what the document in front shows, without changing it and without moving the cursor: one of to, page, sheet or cell. ' +
        'In a running slide show it steps the show. The result says where it is now; in say, name a page, slide or cell only when the command named it, since a step lands wherever the view was.',
      parameters: {
        type: 'object',
        properties: {
          to: {
            type: 'string',
            enum: [...STEPS],
            description:
              'down, up, left, right: one screen. next, previous: one page or slide (one screen where there are no pages). start, end: the top or the bottom',
          },
          times: {
            type: 'number',
            description: 'how many screens, pages or slides: 1 when left out',
          },
          page: {
            type: 'number',
            description: 'go to this page of a document or PDF, or this slide, counted from 1',
          },
          sheet: { type: 'string', description: 'show this worksheet of a workbook, by its name' },
          cell: {
            type: 'string',
            description: 'show and select this cell or range of a workbook: "B2", "A1:C9"',
          },
        },
      },
      mutates: true,
      run: async (args) => {
        const tab = front()
        const cell = typeof args.cell === 'string' ? args.cell.trim() : ''
        const sheet = typeof args.sheet === 'string' ? args.sheet.trim() : ''
        const page = Number(args.page)
        const step = STEPS.find((entry) => entry === args.to)
        if (cell) {
          if (tab.kind !== 'sheets') throw new Error('Only a workbook has cells.')
          const target: ControlTarget = { kind: 'range', range: cell, ...(sheet ? { sheet } : {}) }
          return `Showing ${(await landed(tab, { cmd: 'goto', target })).at}`
        }
        if (args.page !== undefined && Number.isFinite(page)) {
          const { at } = await landed(tab, { cmd: 'view', view: { page: Math.round(page) } })
          return `Showing ${at}`
        }
        if (sheet) return `Showing ${(await landed(tab, { cmd: 'view', view: { sheet } })).at}`
        if (!step) throw new Error('Give one of to, page, sheet or cell.')
        const times = Math.max(1, Math.min(20, Math.round(Number(args.times)) || 1))
        const { moved, at } = await landed(tab, { cmd: 'view', view: { step, times } })
        if (!moved) throw new Error(`It did not move: this is already the ${EDGE[step]} (${at}).`)
        return `Showing ${at}`
      },
    },
    {
      name: 'zoom_view',
      description:
        'Make the document in front larger or smaller on the screen. The document itself does not change.',
      parameters: {
        type: 'object',
        properties: {
          to: {
            type: 'string',
            description:
              '"in" or "out" for one step, "fit" for the width of the window (100% where a document has no such fit), or a percent such as "150"',
          },
        },
        required: ['to'],
      },
      mutates: true,
      run: async (args) => {
        const tab = front()
        const said = String(args.to ?? '')
          .trim()
          .toLowerCase()
        const percent = Number.parseFloat(said)
        const zoom =
          said === 'in' || said === 'out' || said === 'fit'
            ? said
            : Number.isFinite(percent) && percent > 0
              ? percent
              : null
        if (zoom === null) throw new Error('to is "in", "out", "fit" or a percent.')
        const { moved, at } = await landed(tab, { cmd: 'view', view: { zoom } })
        if (!moved && (zoom === 'in' || zoom === 'out')) {
          throw new Error(`It did not change: this is as far ${zoom} as it goes (${at}).`)
        }
        return `Now at ${at}`
      },
    },
  ]
}
