import { useEffect, useState, type CSSProperties } from 'react'
import type { AiStage } from '../ai/AiPanel'
import { useI18n } from '../i18n/locale'

const LABELS = {
  thinking: 'aiThinking',
  answer: 'canvasAwaitAnswer',
  confirm: 'canvasAwaitConfirm',
  writing: 'canvasWriting',
} as const

/** x, y, width, height in the 96 × 72 drawing */
type Box = readonly [number, number, number, number]
type Boxes = readonly [Box, Box, Box]

const DOTS: Boxes = [
  [30.5, 56, 7, 7],
  [44.5, 56, 7, 7],
  [58.5, 56, 7, 7],
]
/** The lead block and two others; each layout is a quarter turn of the one before. */
const LAYOUTS: readonly Boxes[] = [
  [
    [10, 10, 76, 23],
    [10, 39, 35, 23],
    [51, 39, 35, 23],
  ],
  [
    [10, 10, 35, 52],
    [51, 39, 35, 23],
    [51, 10, 35, 23],
  ],
  [
    [10, 39, 76, 23],
    [51, 10, 35, 23],
    [10, 10, 35, 23],
  ],
  [
    [51, 10, 35, 52],
    [10, 10, 35, 23],
    [10, 39, 35, 23],
  ],
]
const PLAN = LAYOUTS[0]!

/** The corner two neighbouring layouts' lead blocks share. */
const corner = (a: Box, b: Box): Box => [Math.max(a[0], b[0]), Math.max(a[1], b[1]), 35, 23]

// geometry as CSS, so that it takes part in transitions
const place = ([x, y, width, height]: Box, rx: number) =>
  ({
    x: `${x}px`,
    y: `${y}px`,
    width: `${width}px`,
    height: `${height}px`,
    rx: `${rx}px`,
  }) as CSSProperties

/** The empty canvas while the AI is on it. Only the AI's own work moves: a wait for the user stands still. */
export function CanvasStage({ stage }: { stage: AiStage }) {
  const { t } = useI18n()
  const [blocks, setBlocks] = useState<Boxes>(PLAN)
  const [filled, setFilled] = useState(false)

  // Once the plan is filled in, the blocks trade places like a sliding puzzle, never one over another:
  // the lead block draws back, the others move up in turn, it stretches out again.
  useEffect(() => {
    if (stage !== 'writing' || matchMedia('(prefers-reduced-motion: reduce)').matches) return
    const timers = new Set<number>()
    const after = (ms: number, run: () => void) => {
      const id = window.setTimeout(() => {
        timers.delete(id)
        run()
      }, ms)
      timers.add(id)
    }
    const slide = (at: number) => {
      const from = LAYOUTS[at]!
      const next = (at + 1) % LAYOUTS.length
      const to = LAYOUTS[next]!
      const lead = corner(from[0], to[0])
      setBlocks([lead, from[1], from[2]])
      after(200, () => setBlocks([lead, from[1], to[2]]))
      after(400, () => setBlocks([lead, to[1], to[2]]))
      after(600, () => setBlocks(to))
      after(1500, () => slide(next))
    }
    after(850, () => setFilled(true))
    after(1200, () => slide(0))
    return () => {
      for (const id of timers) window.clearTimeout(id)
      setBlocks(PLAN)
      setFilled(false)
    }
  }, [stage])

  const working = stage === 'thinking' || stage === 'writing'
  const dots = stage === 'thinking' || stage === 'answer'
  return (
    <div className="hx-stage" data-stage={stage}>
      <svg className="hx-stage-art" viewBox="0 0 96 72" aria-hidden="true">
        <rect className="hx-stage-frame" x="0.5" y="0.5" width="95" height="71" rx="10" />
        <g>
          {PLAN.map((box, i) => (
            <rect
              key={i}
              className={`hx-stage-slot${filled ? ' filled' : ''}`}
              style={place(box, 4)}
            />
          ))}
        </g>
        <g>
          {(dots ? DOTS : blocks).map((box, i) => (
            <rect key={i} className="hx-stage-block" style={place(box, dots ? 3.5 : 4)} />
          ))}
        </g>
        <path
          className="hx-stage-ask"
          d="M41 45.5a7 7 0 1 1 10.4 6.1c-2.2 1.2-3.4 2.3-3.4 4.6M48 63.2v.1"
        />
      </svg>
      <span className={working ? 'ai-typing-label' : 'hx-stage-wait'} role="status">
        {t(LABELS[stage])}
        {working && '…'}
      </span>
    </div>
  )
}
