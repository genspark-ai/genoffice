import { z } from 'zod'
import type { Board } from './board'

export interface ExternalOpsRequest {
  id: string
  ops: unknown[]
  // the page the list starts on; absent, the page on screen
  page?: string
  // a rejected operation leaves the board as it was
  atomic: boolean
  // epoch ms after which the sender has given up and the editor must not apply
  expires: number
}

export const externalOpsResult = z.object({
  applied: z
    .array(
      z.object({
        index: z.number().int().min(0),
        op: z.string().max(40),
        ids: z.array(z.string().max(100)).max(5000),
      }),
    )
    .max(200),
  rejected: z
    .array(
      z.object({
        index: z.number().int().min(0),
        op: z.string().max(40).optional(),
        reason: z.enum(['invalid', 'missing', 'locked', 'unsupported', 'limit']),
      }),
    )
    .max(400),
})

export type ExternalOpsResult = z.infer<typeof externalOpsResult>

export interface ExternalOpsOutcome extends ExternalOpsResult {
  // undefined when nothing changes
  board?: Board
  // the page the list ended on
  page: string
  touched: string[]
}
