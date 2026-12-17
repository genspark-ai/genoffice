import React from 'react'
import type { Lang } from '@genoffice/i18n'
import { addTokenUsage, type AgentTokenUsage } from '@genoffice/agent-core'
import { AI_USAGE_LABELS, type AiUsageLabels } from './strings-ai-usage'
import './ai-usage.css'

/** usage figures a chip can render (structural: agent-core's AgentTokenUsage satisfies it) */
export type AiTokenUsageView = AgentTokenUsage

/** 1234 → "1.2k", 1234567 → "1.2M"; smaller counts stay verbatim. */
export function formatTokenCount(n: number): string {
  if (n >= 1_000_000) return `${(n / 1_000_000).toFixed(1).replace(/\.0$/, '')}M`
  if (n >= 1_000) return `${(n / 1_000).toFixed(1).replace(/\.0$/, '')}k`
  return String(n)
}

export { addTokenUsage }

/** whole percent of the input served from the prompt cache; null when the provider reports no cache figures */
export function cacheHitPercent(usage: AgentTokenUsage): number | null {
  if (usage.cacheReadTokens === undefined || !usage.inputTokens) return null
  return Math.round((usage.cacheReadTokens / usage.inputTokens) * 100)
}

/**
 * Up / down mark drawn to the height of the figures beside it. The font's own arrow
 * characters sit at a different height from the digits (and change with the fallback
 * font), which left the row visibly uneven.
 */
function UsageArrow({ down }: { readonly down?: boolean }): React.JSX.Element {
  return (
    <svg
      className="ai-usage-arrow"
      viewBox="0 0 7 9"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.1"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      {down ? (
        <path d="M3.5 0.8v7.4M0.9 5.6l2.6 2.6 2.6-2.6" />
      ) : (
        <path d="M3.5 8.2V0.8M0.9 3.4l2.6-2.6 2.6 2.6" />
      )}
    </svg>
  )
}

/** the sides the provider reported, in reading order: sent (up), then received (down) */
function UsageFigures({ usage }: { readonly usage: AgentTokenUsage }): React.JSX.Element {
  return (
    <>
      {usage.inputTokens !== undefined && (
        <span className="ai-usage-part">
          <UsageArrow />
          {formatTokenCount(usage.inputTokens)}
        </span>
      )}
      {usage.outputTokens !== undefined && (
        <span className="ai-usage-part">
          <UsageArrow down />
          {formatTokenCount(usage.outputTokens)}
        </span>
      )}
    </>
  )
}

/** one explanatory line: the label's {in} / {out} filled with compact counts ("—" when a side was not reported) */
function tipLine(template: string, usage: AgentTokenUsage): string {
  const count = (n: number | undefined): string => (n === undefined ? '—' : formatTokenCount(n))
  return template
    .replace('{in}', count(usage.inputTokens))
    .replace('{out}', count(usage.outputTokens))
}

/**
 * What a reply's usage chip says on hover: the request's own figures, then quieter
 * lines under it — the cache share when reported, and the conversation's running total
 * once that differs from the request (i.e. from the second request on).
 */
export function usageTipLines(
  usage: AgentTokenUsage,
  conversation: AgentTokenUsage | undefined,
  labels: AiUsageLabels,
): { readonly request: string; readonly detail: string | undefined } {
  const hit = cacheHitPercent(usage)
  const differs =
    conversation !== undefined &&
    (conversation.inputTokens !== usage.inputTokens ||
      conversation.outputTokens !== usage.outputTokens)
  const detail = [
    ...(hit === null ? [] : [labels.cacheHit.replace('{pct}', String(hit))]),
    ...(differs ? [tipLine(labels.conversationTip, conversation)] : []),
  ]
  return {
    request: tipLine(labels.requestTip, usage),
    // each on its own line: the ScreenTip keeps embedded newlines
    detail: detail.length > 0 ? detail.join('\n') : undefined,
  }
}

/**
 * Small numeric chip showing tokens billed for a reply (or a session total).
 * Renders nothing when the provider reported nothing — usage is optional data,
 * never a fake zero.
 */
export function AiUsageChip({
  usage,
  session,
  conversation,
  lang,
}: {
  readonly usage: AgentTokenUsage
  /** session-total styling (sum icon instead of the per-reply arrows) */
  readonly session?: boolean | undefined
  /** the conversation's running total: when given, the chip explains itself in a
   * ScreenTip (this request, then the conversation so far) instead of a bare title */
  readonly conversation?: AgentTokenUsage | undefined
  readonly lang: Lang
}): React.JSX.Element | null {
  if (usage.inputTokens === undefined && usage.outputTokens === undefined) return null
  const labels = AI_USAGE_LABELS[lang]
  if (conversation !== undefined) {
    const tip = usageTipLines(usage, conversation, labels)
    return (
      <span
        className="ai-usage-chip"
        aria-label={tip.request}
        data-tip={tip.request}
        data-tip-detail={tip.detail}
      >
        <UsageFigures usage={usage} />
      </span>
    )
  }
  const hit = cacheHitPercent(usage)
  const title =
    (session ? labels.sessionTitle : labels.runTitle) +
    (hit === null ? '' : ` · ${labels.cacheHit.replace('{pct}', String(hit))}`)
  return (
    <span className="ai-usage-chip" title={title}>
      {session ? 'Σ' : ''}
      <UsageFigures usage={usage} />
    </span>
  )
}
