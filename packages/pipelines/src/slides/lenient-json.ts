/**
 * JSON.parse for model-written specs, with one repair pass when the strict parse fails: an
 * unescaped " inside a string value is escaped when the next non-whitespace character is not
 * structural. A low-9 opening quote („, U+201E: Hungarian, German, Czech, Polish…) is often closed
 * with a plain " (`a „hónap terméke": …`); while one is open, the next " is its closer and is escaped
 * even when , or : follows it. The strict parse error is the one reported.
 */
export function parseLenientJson(
  text: string,
): { ok: true; value: unknown } | { ok: false; error: string } {
  try {
    return { ok: true, value: JSON.parse(text) }
  } catch (e) {
    for (const lowQuotes of [true, false]) {
      try {
        const value: unknown = JSON.parse(escapeStrayQuotes(text, lowQuotes))
        if (!looksMisrepaired(value)) return { ok: true, value }
      } catch {
        /* try the next repair; the strict error is reported below */
      }
    }
    return { ok: false, error: e instanceof Error ? e.message : String(e) }
  }
}

/** `, "key":` right after a quote: the string ended and the next member starts. */
const KEY_BOUNDARY = /^\s*,\s*"[^"\\\n]{1,64}"\s*:/
/** A swallowed member boundary inside a string: `…", "key": …`. */
const SWALLOWED_MEMBER = /",\s*"[\w.-]{1,64}"\s*:/

/**
 * A repair that parsed but merged two members into one, or turned value text into a key, is
 * wrong data; failing lets the caller ask the model again instead.
 */
export function looksMisrepaired(value: unknown): boolean {
  if (typeof value === 'string') return SWALLOWED_MEMBER.test(value)
  if (Array.isArray(value)) return value.some(looksMisrepaired)
  if (value && typeof value === 'object') {
    return Object.entries(value).some(([k, v]) => /[",]/.test(k) || looksMisrepaired(v))
  }
  return false
}

export function escapeStrayQuotes(json: string, lowQuotes = true): string {
  let out = ''
  let inStr = false
  let lowQuoteOpen = false
  for (let i = 0; i < json.length; i++) {
    const c = json[i]!
    if (!inStr) {
      if (c === '"') {
        inStr = true
        lowQuoteOpen = false
      }
      out += c
      continue
    }
    if (c === '\\') {
      out += c + (json[++i] ?? '')
      continue
    }
    if (c === '„') lowQuoteOpen = lowQuotes
    else if (c === '”' || c === '“') lowQuoteOpen = false
    if (c === '"') {
      // A " that starts the next key (`", "key":`) is never a low-9 closer.
      if (lowQuoteOpen && !KEY_BOUNDARY.test(json.slice(i + 1, i + 80))) {
        lowQuoteOpen = false
        out += '\\"'
        continue
      }
      lowQuoteOpen = false
      let j = i + 1
      while (j < json.length && ' \n\r\t'.includes(json[j]!)) j++
      const next = json[j]
      if (next === undefined || ',}]:'.includes(next)) {
        inStr = false
        out += c
      } else {
        out += '\\"'
      }
      continue
    }
    out += c
  }
  return out
}

/**
 * Index of the `}` that closes the object opening at `start`, tracking string
 * literals and escapes so a brace inside one does not count. -1 when the walk
 * runs out of text or the braces never balance.
 */
function matchingBrace(text: string, start: number): number {
  let depth = 0
  let inString = false
  let escaped = false
  for (let i = start; i < text.length; i++) {
    const c = text[i]
    if (inString) {
      if (escaped) escaped = false
      else if (c === '\\') escaped = true
      else if (c === '"') inString = false
      continue
    }
    if (c === '"') inString = true
    else if (c === '{') depth++
    else if (c === '}' && --depth === 0) return i
  }
  return -1
}

/** The JSON object in raw model output, fences and prose around it ignored; not yet validated. */
export function extractJsonObject(
  raw: string,
): { ok: true; value: unknown } | { ok: false; error: string } {
  const text = String(raw ?? '')
  const start = text.indexOf('{')
  if (start < 0) return { ok: false, error: 'no JSON object found in the output' }
  // Prose around the spec can carry braces of its own, so the object's own
  // closing brace is the one that matches it; the last brace in the text is
  // only a fallback for output the walk cannot balance.
  const matched = matchingBrace(text, start)
  const end = matched >= 0 ? matched : text.lastIndexOf('}')
  if (end <= start) return { ok: false, error: 'no JSON object found in the output' }
  let result = parseLenientJson(text.slice(start, end + 1))
  // A stray quote also misleads the brace walk; retry on the widest object before giving up.
  const last = text.lastIndexOf('}')
  if (!result.ok && last > end) {
    const wide = parseLenientJson(text.slice(start, last + 1))
    if (wide.ok) result = wide
  }
  if (!result.ok) return { ok: false, error: `invalid JSON: ${result.error}` }
  return { ok: true, value: result.value }
}
