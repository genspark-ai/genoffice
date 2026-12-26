/** the element this editor writes into a run's rPr to carry the label */
export const REDACT_RPR_RE = /<go:redact\b/
const REDACT_LABEL_RE = /<go:redact\b[^>]*\bw:label="([^"]*)"/

export function redactLabelIn(rawRPr: string): string {
  const found = REDACT_LABEL_RE.exec(rawRPr)
  const label = found?.[1] ?? 'private'
  return label
    .replace(/&quot;/g, '"')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&')
}
