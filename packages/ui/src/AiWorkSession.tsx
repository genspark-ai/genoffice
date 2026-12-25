import React, { useEffect, useState } from 'react'
import './ai-stream.css'

/** One tool step of an agent run, as a chat panel records it. */
export interface AiWorkStep {
  /** tool id, shown under the full label in the row's ScreenTip */
  readonly name?: string | undefined
  readonly summary: string
  readonly running?: boolean | undefined
  readonly isError?: boolean | undefined
  /** tool output; when set, the row expands to show it */
  readonly output?: string | undefined
  /** a running step whose label is a live progress readout (e.g. a write streaming in):
   * drawn as the pulsing row under the timeline instead of a timeline node */
  readonly live?: boolean | undefined
}

/** 8000 → "8s", 219000 → "3m 39s", 3_720_000 → "1h 2m". */
export function formatWorkDuration(ms: number): string {
  const total = Math.max(0, Math.floor(ms / 1000))
  const h = Math.floor(total / 3600)
  const m = Math.floor((total % 3600) / 60)
  const s = total % 60
  if (h > 0) return `${h}h ${m}m`
  if (m > 0) return `${m}m ${s}s`
  return `${s}s`
}

export interface AiWorkSessionPlan {
  /** entry that draws a session → every entry whose steps it shows, itself first */
  readonly owners: ReadonlyMap<number, readonly number[]>
  /** entries whose steps are drawn by an earlier entry's session */
  readonly absorbed: ReadonlySet<number>
}

/**
 * One request runs several model rounds, each recorded as its own assistant entry.
 * Rounds that follow each other with no prose in between belong to one working phase,
 * so they share a single session row instead of one group per round. Prose (or a user
 * message) ends the phase; steps after it start a new session.
 */
export function planWorkSessions(
  entries: readonly {
    readonly role: string
    readonly text: string
    readonly tools?: readonly unknown[] | undefined
  }[],
): AiWorkSessionPlan {
  const owners = new Map<number, number[]>()
  const absorbed = new Set<number>()
  let owner = -1
  entries.forEach((entry, i) => {
    if (entry.role !== 'assistant') {
      owner = -1
      return
    }
    const span = owner >= 0 ? owners.get(owner) : undefined
    if (span && !entry.text) {
      span.push(i)
      absorbed.add(i)
      return
    }
    if (entry.tools?.length) {
      owner = i
      owners.set(i, [i])
    } else {
      owner = -1
    }
  })
  return { owners, absorbed }
}

function TimelineIcon({ status }: { readonly status: 'running' | 'done' | 'error' }) {
  const common = {
    width: 14,
    height: 14,
    viewBox: '0 0 24 24',
    fill: 'none',
    stroke: 'currentColor',
    strokeWidth: 1.6,
    strokeLinecap: 'round' as const,
    strokeLinejoin: 'round' as const,
  }
  if (status === 'running') {
    return (
      <svg {...common} className="ai-timeline-hourglass">
        <path d="M5 22h14" />
        <path d="M5 2h14" />
        <path d="M17 22v-4.172a2 2 0 0 0-.586-1.414L12 12l-4.414 4.414A2 2 0 0 0 7 17.828V22" />
        <path d="M7 2v4.172a2 2 0 0 0 .586 1.414L12 12l4.414-4.414A2 2 0 0 0 17 6.172V2" />
      </svg>
    )
  }
  if (status === 'error') {
    return (
      <svg {...common}>
        <circle cx="12" cy="12" r="10" />
        <line x1="9" y1="9" x2="15" y2="15" />
        <line x1="15" y1="9" x2="9" y2="15" />
      </svg>
    )
  }
  return (
    <svg {...common}>
      <circle cx="12" cy="12" r="10" />
      <polyline points="9 12 11 14 15 10" />
    </svg>
  )
}

/**
 * The working phase of an agent turn as one collapsible row: "Working… 52s" with the
 * steps on a status timeline while it runs, folding to "Worked · N steps" when it ends.
 * It opens itself while running and closes when done; a manual toggle always wins.
 */
export function AiWorkSession<T extends AiWorkStep>({
  steps,
  running,
  since,
  workingLabel,
  doneLabel,
  hasDetail,
  renderDetail,
}: {
  readonly steps: readonly T[]
  /** the turn is still working (a step is running, or the model is deciding the next one) */
  readonly running: boolean
  /** epoch ms the request started; the running row counts up from it (plain label when null) */
  readonly since: number | null
  /** "Working…" */
  readonly workingLabel: string
  /** "Worked · N steps", already formatted for the finished step count */
  readonly doneLabel: string
  /** whether a finished step can be opened (default: it has text output) */
  readonly hasDetail?: ((step: T) => boolean) | undefined
  /** what an opened step shows (default: its text output in the plain output card) */
  readonly renderDetail?: ((step: T) => React.ReactNode) | undefined
}): React.JSX.Element {
  const [userOpen, setUserOpen] = useState<boolean | null>(null)
  const [expanded, setExpanded] = useState<ReadonlySet<number>>(new Set())
  const [now, setNow] = useState(() => Date.now())

  const timed = running && since !== null
  useEffect(() => {
    if (!timed) return
    const tick = (): void => setNow(Date.now())
    const first = setTimeout(tick, 0)
    const timer = setInterval(tick, 1000)
    return () => {
      clearTimeout(first)
      clearInterval(timer)
    }
  }, [timed])

  const open = userOpen ?? running
  const elapsed = since === null ? -1 : now - since
  const label = running
    ? elapsed >= 0
      ? `${workingLabel} ${formatWorkDuration(elapsed)}`
      : workingLabel
    : doneLabel

  const nodes = steps.map((step, index) => ({ step, index })).filter(({ step }) => !isLive(step))
  const liveRows = steps.filter(isLive)

  const toggle = (index: number): void => {
    setExpanded((prev) => {
      const next = new Set(prev)
      if (next.has(index)) next.delete(index)
      else next.add(index)
      return next
    })
  }

  return (
    <div className={`ai-work-session${open ? ' open' : ''}${running ? ' running' : ''}`}>
      <button
        type="button"
        className="ai-work-session-summary"
        aria-expanded={open}
        onClick={() => setUserOpen(!open)}
      >
        <span className={`ai-work-session-text${running ? ' shimmer' : ''}`}>{label}</span>
        <span className="ai-work-caret" aria-hidden>
          ›
        </span>
      </button>
      <div className="ai-work-session-body">
        <div className="ai-work-session-body-inner">
          {nodes.map(({ step, index }, n) => {
            const status = step.running ? 'running' : step.isError ? 'error' : 'done'
            const hasOutput = !step.running && (hasDetail ? hasDetail(step) : !!step.output)
            const isOpen = hasOutput && expanded.has(index)
            return (
              <div
                key={index}
                className={`ai-timeline-item is-${status}${n > 0 ? ' has-prev' : ''}${n < nodes.length - 1 ? ' has-next' : ''}${isOpen ? ' open' : ''}`}
              >
                <div className="ai-timeline-rail" aria-hidden>
                  <span className="ai-timeline-dot">
                    <TimelineIcon status={status} />
                  </span>
                </div>
                <div className="ai-timeline-content">
                  {hasOutput ? (
                    <button
                      type="button"
                      className="ai-timeline-summary"
                      data-tip={step.summary}
                      data-tip-detail={step.name}
                      aria-expanded={isOpen}
                      onClick={() => toggle(index)}
                    >
                      <span className="ai-timeline-label" dir="auto">
                        {step.summary}
                      </span>
                      <span className="ai-work-caret" aria-hidden>
                        ›
                      </span>
                    </button>
                  ) : (
                    <span
                      className="ai-timeline-summary"
                      data-tip={step.summary}
                      data-tip-detail={step.name}
                    >
                      <span className="ai-timeline-label" dir="auto">
                        {step.summary}
                      </span>
                    </span>
                  )}
                  {isOpen && (
                    <div className="ai-timeline-detail">
                      {renderDetail ? (
                        renderDetail(step)
                      ) : (
                        <div className="ai-tool-output">
                          <div className="ai-tool-output-pre" dir="ltr">
                            {step.output}
                          </div>
                        </div>
                      )}
                    </div>
                  )}
                </div>
              </div>
            )
          })}
        </div>
      </div>
      {liveRows.map((step, n) => (
        <div
          key={n}
          className="ai-live-row"
          role="status"
          data-tip={step.summary}
          data-tip-detail={step.name}
        >
          <span className="ai-live-dot" aria-hidden />
          <span className="ai-live-label" dir="auto">
            {step.summary}
          </span>
        </div>
      ))}
    </div>
  )
}

function isLive(step: AiWorkStep): boolean {
  return !!step.running && !!step.live
}
