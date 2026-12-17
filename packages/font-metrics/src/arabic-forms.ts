/**
 * Arabic letters join: a letter inside a word is drawn in its initial, medial
 * or final form, far narrower than the isolated form its code point maps to.
 * Fonts carry those forms at the Unicode presentation-form code points too, so
 * replacing each letter by the form its neighbours give it lets a cmap + hmtx
 * reader measure a word as a shaping engine lays it out.
 */

type Forms = { isolated: number; dual: boolean }

// in the presentation-form blocks a letter's forms stand together: isolated, final, then initial and medial for a letter that joins on both sides
const FORMS = new Map<number, Forms>()
// the Arabic block of forms first: a letter's forms there are the ones Arabic text takes
for (const [from, to] of [
  [0xfe80, 0xfef4],
  [0xfb50, 0xfbff],
]) {
  for (let cp = from!; cp <= to!;) {
    const base = [...String.fromCodePoint(cp).normalize('NFKC')]
    let count = 1
    while (cp + count <= to! && String.fromCodePoint(cp + count).normalize('NFKC') === base[0])
      count++
    if (base.length === 1 && (count === 2 || count === 4) && !FORMS.has(base[0]!.codePointAt(0)!))
      FORMS.set(base[0]!.codePointAt(0)!, { isolated: cp, dual: count === 4 })
    cp += count
  }
}

const LAM = 0x644
/** Tatweel and the zero-width joiner: no letters, but a letter beside one joins to it */
const JOINER = new Set([0x640, 0x200d])
/** lam + alef is one glyph: by the alef, its isolated form (the final form follows) */
const LAM_ALEF = new Map([
  [0x622, 0xfef5],
  [0x623, 0xfef7],
  [0x625, 0xfef9],
  [0x627, 0xfefb],
])
/** Marks and direction controls: the letters on either side join across them */
const TRANSPARENT = /[\p{Mn}\p{Me}\u061c\u200e\u200f\u202a-\u202e\u2066-\u2069]/u

/**
 * `text` with each joining Arabic letter replaced by the presentation form it
 * takes in its word; everything else is returned as it is. `String.normalize('NFKC')`
 * of a returned character gives the letter (or lam + alef) back.
 */
export function arabicContextualForms(text: string): string {
  if (!/[\u0600-\u06ff]/.test(text)) return text
  const cps = [...text].map((ch) => ch.codePointAt(0)!)
  const letterAfter = (i: number) => {
    let j = i + 1
    while (j < cps.length && TRANSPARENT.test(String.fromCodePoint(cps[j]!))) j++
    return j
  }
  const out: number[] = []
  // whether the letter before reaches forward to this one
  let joined = false
  for (let i = 0; i < cps.length; i++) {
    const cp = cps[i]!
    const forms = FORMS.get(cp)
    if (!forms) {
      out.push(cp)
      if (JOINER.has(cp)) joined = true
      else if (!TRANSPARENT.test(String.fromCodePoint(cp))) joined = false
      continue
    }
    const next = letterAfter(i)
    const ligature = cp === LAM ? LAM_ALEF.get(cps[next] ?? 0) : undefined
    if (ligature !== undefined) {
      out.push(ligature + (joined ? 1 : 0), ...cps.slice(i + 1, next))
      i = next
      joined = false
      continue
    }
    const forward = forms.dual && (FORMS.has(cps[next] ?? 0) || JOINER.has(cps[next] ?? 0))
    out.push(forms.isolated + (forward ? (joined ? 3 : 2) : joined ? 1 : 0))
    joined = forward
  }
  return String.fromCodePoint(...out)
}
