/// Segment-aware text ordering shared by the sheet sort engine and the Univer
/// sort adapter.
///
/// Each string is split into maximal Han and non-Han runs. Runs are compared
/// lexicographically: at the same position a non-Han run sorts before a Han
/// run, within a run the matching collator decides (pinyin for Han runs, the
/// default collator otherwise). Comparing run keys in sequence is a strict
/// total order, so mixed Latin/Han columns cannot form the A < B < C < A cycle
/// that a pairwise "both Han?" gate produces.

const CJK_IDEOGRAPH = /\p{Ideographic}/u

const PINYIN_LOCALES = 'zh-Hans-CN'

interface CompareProfile {
  numeric: boolean
  stripIgnoredPunctuation: boolean
}

/// Engine profile: natural numeric order (2 before 10), punctuation kept,
/// matching the pre-existing sort engine comparator.
const ENGINE_PROFILE: CompareProfile = { numeric: true, stripIgnoredPunctuation: false }

/// Toolbar profile: lexical digits and hyphen/apostrophe stripping to mirror
/// Excel and Univer's built-in text comparator.
const TOOLBAR_PROFILE: CompareProfile = { numeric: false, stripIgnoredPunctuation: true }

interface Collators {
  han: Intl.Collator
  nonHan: Intl.Collator
}

function createCollators(profile: CompareProfile): Collators {
  return {
    han: new Intl.Collator(PINYIN_LOCALES, { numeric: profile.numeric, sensitivity: 'base' }),
    nonHan: new Intl.Collator(undefined, { numeric: profile.numeric, sensitivity: 'base' }),
  }
}

const ENGINE_COLLATORS = createCollators(ENGINE_PROFILE)
const TOOLBAR_COLLATORS = createCollators(TOOLBAR_PROFILE)

interface TextRun {
  han: boolean
  text: string
}

function splitRuns(value: string): TextRun[] {
  const runs: TextRun[] = []
  let text = ''
  let han: boolean | null = null
  for (const char of value) {
    const charIsHan = CJK_IDEOGRAPH.test(char)
    if (han === null) {
      han = charIsHan
    } else if (charIsHan !== han) {
      runs.push({ han, text })
      text = ''
      han = charIsHan
    }
    text += char
  }
  if (han !== null) runs.push({ han, text })
  return runs
}

/// Whether `shorter` compares equal to the leading code points of `longer`
/// that have the same code-point length as `shorter`.
function isCollatorPrefix(
  shorter: string,
  longer: string,
  collator: Intl.Collator,
  numeric: boolean,
): boolean {
  const shorterPoints = Array.from(shorter)
  const longerPoints = Array.from(longer)
  if (shorterPoints.length === 0 || shorterPoints.length >= longerPoints.length) return false
  // With numeric collation, extending a trailing digit run by another digit
  // would split one number in two (1 vs 12). Defer to the numeric collator
  // instead of treating the shorter run as a script-boundary prefix.
  if (numeric && /\d$/.test(shorter) && /^\d/.test(longerPoints[shorterPoints.length] ?? '')) {
    return false
  }
  const prefix = longerPoints.slice(0, shorterPoints.length).join('')
  return collator.compare(shorter, prefix) === 0
}

/// Compare two non-Han runs, refining the collator's prefix order at a run
/// boundary that hides the real script divergence.
function compareNonHanRuns(
  runA: TextRun,
  runB: TextRun,
  runsA: TextRun[],
  runsB: TextRun[],
  index: number,
  collator: Intl.Collator,
  numeric: boolean,
): number {
  const order = collator.compare(runA.text, runB.text)
  if (order === 0) return 0

  // The collator ranks a prefix run first, but if that shorter run is itself
  // followed by a Han run while the longer run still continues in non-Han
  // characters, the two strings actually diverge at a non-Han/Han boundary.
  // Non-Han sorts first there, so the longer-run string wins. When the shorter
  // run ends its own string the ordinary shorter-prefix order is correct.
  if (isCollatorPrefix(runA.text, runB.text, collator, numeric) && runsA[index + 1]?.han === true) {
    return 1
  }
  if (isCollatorPrefix(runB.text, runA.text, collator, numeric) && runsB[index + 1]?.han === true) {
    return -1
  }
  return order
}

function compareRuns(a: string, b: string, collators: Collators, profile: CompareProfile): number {
  // Strip ignored punctuation before segmentation so a hyphen/apostrophe never
  // leaves its own run slot between Han runs (mirrors Univer's removeStringSymbol).
  const normalizedA = profile.stripIgnoredPunctuation ? a.replace(/[-']/g, '') : a
  const normalizedB = profile.stripIgnoredPunctuation ? b.replace(/[-']/g, '') : b
  const runsA = splitRuns(normalizedA)
  const runsB = splitRuns(normalizedB)
  const shared = Math.min(runsA.length, runsB.length)
  for (let i = 0; i < shared; i += 1) {
    const runA = runsA[i]
    const runB = runsB[i]
    if (!runA || !runB) continue
    if (runA.han !== runB.han) return runA.han ? 1 : -1
    const order = runA.han
      ? collators.han.compare(runA.text, runB.text)
      : compareNonHanRuns(runA, runB, runsA, runsB, i, collators.nonHan, profile.numeric)
    if (order !== 0) return order
  }
  return runsA.length - runsB.length
}

export function hasCjkIdeograph(value: string): boolean {
  return CJK_IDEOGRAPH.test(value)
}

/// Ascending comparison for the sort engine: natural numeric order inside runs.
/// Negative when `a` sorts before `b`; the caller owns ascending/descending.
export function compareSortTextAsc(a: string, b: string): number {
  return compareRuns(a, b, ENGINE_COLLATORS, ENGINE_PROFILE)
}

/// Ascending comparison for the Univer toolbar path: lexical digits and
/// hyphen/apostrophe stripping, matching Excel text sorting.
export function compareToolbarTextAsc(a: string, b: string): number {
  return compareRuns(a, b, TOOLBAR_COLLATORS, TOOLBAR_PROFILE)
}
