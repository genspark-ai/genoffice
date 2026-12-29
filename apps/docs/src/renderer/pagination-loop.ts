/**
 * Loop control for the self-scheduled pagination passes.
 *
 * A pass that applies decorations (row fills, wrap widths, shrink spacing)
 * asks for one more pass to measure the DOM with them in place. A decision
 * that flips on every pass would ask forever; the writers that own their
 * layout (LibreOffice's layouter, OnlyOffice's recalc info) stop such a chain
 * by recognising the repeating cause, not by counting passes. This chain
 * refuses a request whose cause already repeated itself enough times and
 * reports the refusal, so the pass count stays a coarse backstop rather than
 * the normal exit. Two decisions undoing each other are caught by the same
 * budget: each side repeats.
 *
 * A request that reports progress is no repeat: columns of different widths
 * settle from the top of the document down, a column or two per pass (a block
 * gets its landing column's width, is measured at it, and moves the blocks
 * after it), so a long document re-fires the same cause once per seam while
 * each pass leaves more of the document settled. Such a request costs
 * nothing from either budget; the caller vouches that its progress is
 * bounded (a frontier that only moves down the block list), and a pass count
 * of its own stays behind it as the backstop.
 */

export const MAX_FOLLOW_UP_PASSES = 6
/** backstop for the passes granted on progress alone */
export const MAX_PROGRESS_PASSES = 96
/** the same cause may legitimately re-fire a few times as layout settles */
const MAX_SAME_REASON = 3

export type FollowUpVerdict = 'run' | 'repeat' | 'cap'

export class FollowUpChain {
  /** reasons across the whole chain, in request order */
  readonly log: string[] = []
  /** follow-up passes this chain has run */
  passes = 0
  /** of those, the passes every request for which reported progress */
  progressPasses = 0
  /** a request without progress waits for the next pass */
  private pendingCounted = false
  /** requests refused as a loop */
  stops = 0
  private counts = new Map<string, number>()
  /** causes already waiting for the next pass: re-asking is not a repeat */
  private pending = new Set<string>()
  /** causes refused for the rest of the chain */
  private refused = new Map<string, FollowUpVerdict>()

  /** a pass that was not self-scheduled starts a new chain */
  reset(): void {
    this.log.length = 0
    this.passes = 0
    this.progressPasses = 0
    this.pendingCounted = false
    this.stops = 0
    this.counts.clear()
    this.pending.clear()
    this.refused.clear()
  }

  /** a follow-up pass started: the causes it answers are no longer pending */
  beginPass(): void {
    this.passes++
    if (this.pending.size > 0 && !this.pendingCounted) this.progressPasses++
    this.pendingCounted = false
    this.pending.clear()
  }

  /** `progress`: this request settles more of the document than the pass
   *  before it did (see the file comment); it is granted outside the budgets */
  request(reason: string, dirtyIndex: number | null, progress = false): FollowUpVerdict {
    const key = dirtyIndex === null ? reason : `${reason}@${dirtyIndex}`
    const earlier = this.refused.get(key)
    if (earlier) {
      this.log.push(`${reason}!${earlier}`)
      return earlier
    }
    this.log.push(reason)
    if (this.pending.has(key)) return 'run'
    if (progress && this.progressPasses < MAX_PROGRESS_PASSES) {
      this.pending.add(key)
      return 'run'
    }
    // The repeat budget follows the cause, not the paragraph it names: a
    // justify-shrink/tab-wrap re-decision on another paragraph in the next
    // pass is the same loop (three passes after one keystroke on a big
    // report), not a fresh cause. Refusal stays per key: each paragraph's
    // request is refused on its own once the cause's budget is spent.
    const n = (this.counts.get(reason) ?? 0) + 1
    this.counts.set(reason, n)
    let verdict: FollowUpVerdict = 'run'
    if (this.passes - this.progressPasses >= MAX_FOLLOW_UP_PASSES) verdict = 'cap'
    else if (n > MAX_SAME_REASON) verdict = 'repeat'
    if (verdict === 'run') {
      this.pending.add(key)
      this.pendingCounted = true
    } else {
      this.stops++
      this.refused.set(key, verdict)
      this.log[this.log.length - 1] = `${reason}!${verdict}`
    }
    return verdict
  }
}
