/// Text ordering shared by the sheet sort engine and the Univer sort adapter.
///
/// The runtime-default collator orders Han characters by Unicode code point on
/// locales without Chinese collation data, so Chinese sorts come out in code
/// point order instead of pinyin. Each string is assigned one unary group
/// (CJK-bearing vs not); strings in the CJK group compare with an explicit
/// Simplified-Chinese pinyin collator and the rest with the default collator.
/// The group is a property of the element rather than the pair, so the
/// comparator stays transitive on mixed columns (pure-Latin rows, Latin-prefixed
/// Chinese bridge rows and pure-Chinese rows can never form an A < B < C < A
/// cycle). The Chinese collator gives embedded digits natural numeric order
/// (e.g. 2 before 10), matching the engine comparator's numeric option.

const CJK_IDEOGRAPH = /\p{Ideographic}/u

const PINYIN_COLLATOR = new Intl.Collator('zh-Hans-CN', {
  numeric: true,
  sensitivity: 'base',
})

const DEFAULT_TEXT_COLLATOR = new Intl.Collator(undefined, {
  numeric: true,
  sensitivity: 'base',
})

export function hasCjkIdeograph(value: string): boolean {
  return CJK_IDEOGRAPH.test(value)
}

/// Ascending text comparison: negative when `a` sorts before `b`. The caller
/// owns ascending/descending orientation. This is a strict total order.
export function compareSortTextAsc(a: string, b: string): number {
  const cjkA = hasCjkIdeograph(a)
  const cjkB = hasCjkIdeograph(b)
  if (cjkA && cjkB) return PINYIN_COLLATOR.compare(a, b)
  if (!cjkA && !cjkB) return DEFAULT_TEXT_COLLATOR.compare(a, b)
  // Cross-group pair: a fixed unary group order (non-CJK first) breaks the
  // pairwise-collator cycle on mixed-language columns.
  return cjkA ? 1 : -1
}
