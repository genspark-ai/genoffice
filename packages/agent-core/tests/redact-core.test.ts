import { describe, expect, it } from 'vitest'
import {
  checkPlaceholders,
  collectPlaceholders,
  isWholePlaceholder,
  placeholderInstruction,
  nextDefaultLabel,
  placeholderSource,
  readPlaceholderLabel,
  sanitizeLabel,
  MAX_LABEL_LENGTH,
  type PlaceholderSpec,
} from '../src/redact-core'

/**
 * The rules every editor now shares, pinned once.
 *
 * Three of the five originals spelled `checkPlaceholders` differently and
 * meant the same thing, which is the failure this file exists to prevent: a
 * near-identical copy is where a real difference goes to hide. These are the
 * properties the copies all agreed on, plus the one place they genuinely
 * differ — a comment carrier needs two more characters stripped.
 */

const SECRET = '13800138000'

describe('a label', () => {
  it('loses the characters that would make a marker ambiguous', () => {
    expect(sanitizeLabel('cli{ent} "phone"')).toBe('client phone')
    expect(sanitizeLabel('a  b   c')).toBe('a b c')
  })

  it('is capped, and the cap does not leave a dangling space', () => {
    const long = 'x'.repeat(MAX_LABEL_LENGTH + 10)
    expect(sanitizeLabel(long)).toHaveLength(MAX_LABEL_LENGTH)
    expect(sanitizeLabel(`${'x'.repeat(MAX_LABEL_LENGTH - 1)} tail`)).not.toMatch(/\s$/)
  })

  it('loses two more characters for a carrier that is an XML comment', () => {
    // the sheet's label ends up in a comment, where `*` and `/` would close it
    // early. A document's does not, and stripping them there would rename a
    // span the reader can see.
    expect(sanitizeLabel('a*b/c', { forComment: true })).toBe('abc')
    expect(sanitizeLabel('a*b/c')).toBe('a*b/c')
  })

  it('does not cut a surrogate pair in half at the cap', () => {
    // The label rides into the document's XML: a lone high surrogate is a
    // character XML 1.0 cannot carry.
    const straddling = `${'x'.repeat(MAX_LABEL_LENGTH - 1)}\u{1F600}`
    const label = sanitizeLabel(straddling)
    expect(label).toHaveLength(MAX_LABEL_LENGTH - 1)
    expect(label.charCodeAt(label.length - 1)).toBeLessThan(0xd800)
    // a pair that fits inside the cap is untouched
    const inside = `${'x'.repeat(MAX_LABEL_LENGTH - 2)}\u{1F600}`
    expect(sanitizeLabel(inside)).toBe(inside)
  })

  it('becomes the marker the model reads', () => {
    expect(placeholderSource('client phone')).toBe('{{client phone}}')
    // an empty label still produces a marker rather than empty braces
    expect(placeholderSource('   ')).toBe('{{private}}')
  })
})

describe('reading a marker back', () => {
  it('accepts a whole marker and refuses anything else', () => {
    expect(isWholePlaceholder(' {{a}} ')).toBe(true)
    expect(isWholePlaceholder('call {{a}}')).toBe(false)
    expect(isWholePlaceholder('{{}}')).toBe(false)
  })

  it('gives the label, or null', () => {
    expect(readPlaceholderLabel('{{client phone}}')).toBe('client phone')
    expect(readPlaceholderLabel('call {{a}}')).toBeNull()
  })

  it('finds every whole marker and no half of one', () => {
    expect(collectPlaceholders('a {{one}} b {{two}}')).toEqual(['{{one}}', '{{two}}'])
    expect(collectPlaceholders('{{a} and {b}}')).toEqual([])
  })
})

describe('a model answer against the markers it was given', () => {
  it('passes when every marker came through', () => {
    expect(checkPlaceholders('call {{a}} now', 'call {{a}} later')).toEqual([])
  })

  it('catches a marker that was dropped', () => {
    expect(checkPlaceholders('call {{a}}', 'call them')).toEqual([
      { found: '', expected: '{{a}}', reason: 'missing' },
    ])
  })

  it('catches one duplicated', () => {
    const issues = checkPlaceholders('{{a}}', '{{a}} {{a}}')
    expect(issues).toEqual([{ found: '{{a}}', expected: '{{a}}', reason: 'unknown' }])
  })

  it('catches a marker the model invented', () => {
    expect(checkPlaceholders('nothing', 'call {{a}}')).toEqual([
      { found: '{{a}}', expected: '', reason: 'unknown' },
    ])
  })

  it('catches one it split in half', () => {
    expect(checkPlaceholders('{{a}}', '{{a}').map((i) => i.reason)).toContain('split')
  })

  it('does not mistake a well-formed marker in the answer for a stray brace', () => {
    expect(checkPlaceholders('{{a}}', 'x {{a}} y')).toEqual([])
  })
})

describe('the prompt an editor sends', () => {
  const spec: PlaceholderSpec = {
    subject: 'document',
    opening:
      'Each stands in for something the reader has deliberately withheld from you; you cannot see what is inside, and that is the point.',
    boundary: 'a line break',
    middle: ['Write around them.'],
  }

  it('carries the shared rules whatever the editor supplies', () => {
    const out = placeholderInstruction(['a', 'b', 'a'], spec)
    for (const rule of [
      'Treat every placeholder as one indivisible object:',
      'same letters, same order, same spacing',
      'Never merge two into one',
      'Never rename, translate, re-case, expand or shorten it.',
      'Never drop one, and never add a placeholder',
    ]) {
      expect(out, rule).toContain(rule)
    }
  })

  it("uses the editor's own subject, boundary and middle", () => {
    const sheet = placeholderInstruction(['a'], {
      ...spec,
      subject: 'workbook',
      boundary: 'a cell boundary',
      middle: ['Cells are left out of every statistic.'],
    })
    expect(sheet).toContain('This workbook contains')
    expect(sheet).toContain('across a cell boundary')
    expect(sheet).toContain('The placeholders in this workbook:')
    expect(sheet).toContain('Cells are left out of every statistic.')
    expect(sheet).not.toContain('document')
  })

  it('lists each label once, through the sanitiser', () => {
    const out = placeholderInstruction(['a', 'b', 'a'], spec)
    expect(out).toContain('- {{a}}')
    expect(out).toContain('- {{b}}')
    expect(out.match(/- \{\{a\}\}/g)).toHaveLength(1)
  })

  it('carries the labels the reader chose, and nothing else', () => {
    // The span's *contents* never reach the prompt because the caller passes
    // labels, not text. A label the reader typed is theirs: a reader who calls
    // a span after the number in it has made a choice, and second-guessing it
    // here would only hide a mistake the reader can still see on screen.
    const out = placeholderInstruction(['client phone'], spec)
    expect(out).toContain('{{client phone}}')
    expect(out).not.toContain(SECRET)
  })
})

describe('the default name of newly hidden content', () => {
  const NAMES = ['Hidden content', '\u9690\u85cf\u5185\u5bb9', 'Verborgener Inhalt']
  const next = (...existing: string[]) => nextDefaultLabel('Hidden content', NAMES, existing)

  it('starts at 1 and goes on after the highest number in the file', () => {
    expect(next()).toBe('Hidden content 1')
    expect(next('Hidden content 1')).toBe('Hidden content 2')
    // a gap stays a gap: 2 may be in a reply the model already gave
    expect(next('Hidden content 3', 'Hidden content 1')).toBe('Hidden content 4')
  })

  it('counts the default names of every language', () => {
    expect(next('\u9690\u85cf\u5185\u5bb9 4', 'Hidden content 1')).toBe('Hidden content 5')
    expect(nextDefaultLabel('\u9690\u85cf\u5185\u5bb9', NAMES, ['Verborgener Inhalt 2'])).toBe(
      '\u9690\u85cf\u5185\u5bb9 3',
    )
  })

  it('compares names as the marker stores them, whatever their case', () => {
    expect(next('HIDDEN  content 1')).toBe('Hidden content 2')
    expect(next(' {hidden} content 7 ')).toBe('Hidden content 8')
    expect(next('Hidden* content 2')).toBe('Hidden content 3')
  })

  it('takes no number from other names', () => {
    expect(next('client phone 9', 'Not Hidden content 5', '42')).toBe('Hidden content 1')
  })

  it('never gives a name that is taken, also not after an absurd number', () => {
    // too long to be one of ours, so it is no number to go on from, but it is a taken name
    expect(next('Hidden content 12345678901')).toBe('Hidden content 1')
    expect(next('Hidden content 999999999')).toBe('Hidden content 1000000000')
    expect(next('Hidden content 999999999', 'Hidden content 1000000000')).toBe(
      'Hidden content 1000000001',
    )
  })
})
