import { z } from 'zod'
import {
  MAX_OPS,
  clipObjectText,
  describeBoard,
  opCatalogText,
} from '../../../../../whiteboard/src/ops'
import type { Board } from '../../../../../whiteboard/src/shared/board'
import type { ExternalOpsResult } from '../../../../../whiteboard/src/shared/external-ops'
import type { McpToolDefinition } from '../mcp-server'

/**
 * Whiteboard tools for the MCP server: read the board in an open whiteboard tab and
 * change it with the operations the editor's own Genspark panel uses. A whiteboard
 * has no blank session of its own here; the tools address a tab the user has open.
 */

/** Implemented in the shell main process over the whiteboard sessions (`whiteboard-bridge.ts`). */
export interface WhiteboardControl {
  /** the board as the tab shows it, unsaved changes included */
  read: (wcId: number) => Promise<Board>
  /** hand operations to the tab's editor; they land as one undo step */
  applyOps: (wcId: number, ops: unknown[], atomic: boolean) => Promise<ExternalOpsResult>
}

/** `target` absent: the only open whiteboard. Resolves to the tab's webContents id. */
export type WhiteboardTargetResolver = (
  target: string | undefined,
  options?: { focus?: boolean },
) => Promise<number>

export interface WhiteboardToolDeps {
  whiteboard?: WhiteboardControl
  resolveTarget?: WhiteboardTargetResolver
}

const WHY: Record<ExternalOpsResult['rejected'][number]['reason'], string> = {
  invalid: 'the fields do not match the operation (or the operation is unknown)',
  missing: 'no object has that id',
  locked: 'the object is locked; unlock it first',
  unsupported: 'this kind of object does not take the operation',
  limit: 'over the operation or object limit',
}

export const READ_CHARS = 2000

/** The board as an agent reads it: title and object list, pictures without their data. */
export function boardReadout(board: Board, maxChars = READ_CHARS): Record<string, unknown> {
  return {
    title: board.title,
    count: board.shapes.length,
    objects: clipObjectText(
      describeBoard(board, {
        maxObjects: board.shapes.length,
        maxText: Infinity,
        maxEach: Infinity,
      }),
      maxChars,
    ),
  }
}

export function createWhiteboardTools(deps: WhiteboardToolDeps): McpToolDefinition[] {
  const { whiteboard, resolveTarget } = deps
  if (!whiteboard || !resolveTarget) return []

  const documentField = z
    .string()
    .optional()
    .describe(
      'tab id or path of an open whiteboard (from open_documents {action:"list"}); ' +
        'may be left out when exactly one whiteboard is open',
    )
  const target = (value: unknown, options?: { focus?: boolean }) =>
    resolveTarget(typeof value === 'string' && value.trim() ? value.trim() : undefined, options)

  return [
    {
      name: 'read_whiteboard',
      description:
        'Read an open whiteboard: its title and every object with id, kind, x, y, width, height ' +
        '(board pixels, top-left corner), color, text, lock state, and for a connector the ids ' +
        'it joins (from/to). Unsaved changes are included; pictures are listed without their data. ' +
        `A text over ${READ_CHARS} characters is cut: it ends in …(+n chars) and its object has ` +
        'textTruncated and textLength; pass full or maxChars for the rest before writing it back. ' +
        'The ids are what apply_whiteboard_ops addresses.',
      inputSchema: {
        document: documentField,
        full: z.boolean().optional().describe('whole text of every object'),
        maxChars: z
          .number()
          .int()
          .min(1)
          .optional()
          .describe(`characters of text kept per object (default ${READ_CHARS})`),
      },
      handler: async (args) =>
        boardReadout(
          await whiteboard.read(await target(args.document)),
          args.full === true
            ? Infinity
            : typeof args.maxChars === 'number'
              ? args.maxChars
              : READ_CHARS,
        ),
    },
    {
      name: 'apply_whiteboard_ops',
      description:
        'Change an open whiteboard with a list of operations. They land in the visible board ' +
        'as one undo step, and the UI switches to that tab first. Atomic by default: one ' +
        'rejected operation leaves the board unchanged; per_op applies the ones that can ' +
        'apply and reports the rest; an operation refused on some of its objects is listed ' +
        'under partly_applied, not applied. The result lists the ids each operation touched ' +
        `or created. Use read_whiteboard for ids and positions first. Operations: ${opCatalogText()}`,
      inputSchema: {
        ops: z
          .array(z.any())
          .max(MAX_OPS)
          .describe(`array of operation objects (at most ${MAX_OPS})`),
        isolation: z
          .enum(['atomic', 'per_op'])
          .optional()
          .describe('atomic (default) applies all-or-nothing; per_op applies independently'),
        document: documentField,
      },
      handler: async (args) => {
        const ops = Array.isArray(args.ops) ? (args.ops as unknown[]) : []
        if (!ops.length) throw new Error('ops is empty: pass at least one operation')
        const wc = await target(args.document, { focus: true })
        const result = await whiteboard.applyOps(wc, ops, args.isolation !== 'per_op')
        const failures = result.rejected.map((r) => ({
          index: r.index,
          ...(r.op ? { op: r.op } : {}),
          reason: r.reason,
          error: WHY[r.reason],
        }))
        // nothing landed: a tool-level error, so the caller fixes the batch and resends it
        if (!result.applied.length) {
          const lines = failures.map((f) => `[${f.index}] ${f.op ?? '(no op)'}: ${f.error}`)
          throw new Error(
            `${lines.join('\n') || 'the operations changed nothing'}\nNothing was applied.`,
          )
        }
        const refused = new Set(result.rejected.map((r) => r.index))
        const partly = result.applied.filter((a) => refused.has(a.index))
        return {
          applied: result.applied.filter((a) => !refused.has(a.index)),
          ...(partly.length ? { partly_applied: partly } : {}),
          ...(failures.length ? { failures } : {}),
        }
      },
    },
  ]
}
