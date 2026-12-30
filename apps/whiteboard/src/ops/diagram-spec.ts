import { z } from 'zod'
import { NODE_SHAPES } from '../renderer/ai/diagram-layout'

const key = z.string().trim().min(1).max(40)
// keeps the entries that parse and drops the rest, instead of failing the reply
const lenient = <T extends z.ZodTypeAny>(item: T, most: number) =>
  z
    .array(z.unknown())
    .catch([])
    .transform((items) =>
      items
        .flatMap((entry): z.infer<T>[] => {
          const parsed = item.safeParse(entry)
          return parsed.success ? [parsed.data] : []
        })
        .slice(0, most),
    )

/** A diagram as its nodes and the lines between them; the board lays it out. */
export const diagramSchema = z
  .object({
    direction: z.enum(['down', 'right']).optional().catch(undefined),
    layout: z.enum(['layered', 'tree', 'mindmap']).optional().catch(undefined),
    title: z.string().trim().max(90).optional().catch(undefined),
    lanes: lenient(z.object({ id: key, label: z.string().trim().min(1).max(60) }), 8).optional(),
    tiers: lenient(z.object({ id: key, label: z.string().trim().min(1).max(60) }), 8).optional(),
    nodes: z
      .array(
        z.object({
          id: key,
          text: z.string().trim().min(1).max(160),
          shape: z
            .string()
            .catch('rectangle')
            .transform((shape) => (NODE_SHAPES.includes(shape) ? shape : 'rectangle')),
          lane: key.optional().catch(undefined),
          tier: key.optional().catch(undefined),
        }),
      )
      .min(1)
      .max(40),
    edges: lenient(
      z.object({
        from: key,
        to: key,
        label: z.string().trim().max(60).optional().catch(undefined),
      }),
      80,
    ).default([]),
  })
  .refine((d) => new Set(d.nodes.map((n) => n.id)).size === d.nodes.length, 'Duplicate node IDs')

/** A sequence diagram: who takes part, and the messages in the order they happen. */
export const sequenceSchema = z.object({
  title: z.string().trim().max(90).optional().catch(undefined),
  participants: z
    .array(
      z.object({
        id: key,
        label: z.string().trim().min(1).max(60),
        shape: z.string().optional().catch(undefined),
      }),
    )
    .min(1)
    .max(8),
  messages: lenient(
    z.object({
      from: key,
      to: key,
      text: z.string().trim().max(80).optional().catch(undefined),
      kind: z.enum(['reply', 'async']).optional().catch(undefined),
    }),
    40,
  ).default([]),
})
