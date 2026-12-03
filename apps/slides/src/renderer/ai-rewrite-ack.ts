const AI_REWRITE_ACK_KEY = 'slides-ai-rewrite-ack'

/**
 * One-time acknowledgement before whole-document AI rewrites: Spelling and
 * Translate send the full deck to the agent, consume credits and may rewrite
 * every slide — say so once before the first run.
 */
export function confirmAiRewrite(message: string): boolean {
  if (localStorage.getItem(AI_REWRITE_ACK_KEY) === '1') return true
  if (!window.confirm(message)) return false
  localStorage.setItem(AI_REWRITE_ACK_KEY, '1')
  return true
}
