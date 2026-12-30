import { describe, expect, it } from 'vitest'
import { DESIGN_PARTS, fillTemplate } from '../src/slides/design-parts'
import { SLIDES_GUIDES } from '../src/slides/guides'
import { LAYOUT_VARIANTS, PAGE_TYPES } from '../src/slides/outline'
import {
  NARRATION_PARTS,
  NARRATION_PROMPT,
  NARRATION_REWRITE,
  NARRATION_REWRITE_PROMPT,
  NARRATION_REWRITES,
  narrationLength,
  NARRATION_PLAN_PROMPT,
} from '../src/slides/narration-prompts'
import { OUTLINE_PROMPT, pageSpecPrompt, STYLE_SKILL_PROMPT } from '../src/slides/prompts'

describe('shared design parts', () => {
  it('lists exactly the layout variants the outline check accepts', () => {
    const lines = DESIGN_PARTS.layout_library!.split('\n')
    expect(lines).toHaveLength(PAGE_TYPES.length)
    for (const type of PAGE_TYPES) {
      const line = lines.find((l) => l.startsWith(`- ${type}: `))
      expect([...(line ?? '').matchAll(/`([a-z0-9_]+)`/g)].map((m) => m[1])).toEqual([
        ...LAYOUT_VARIANTS[type],
      ])
    }
  })

  it('fills the design guide with the text the app prompts are made of', () => {
    const guide = SLIDES_GUIDES.design.content
    expect(guide).not.toContain('{{')
    for (const part of [
      'style_guide',
      'outline_guide',
      'layout_library',
      'page_layout',
      'anti_patterns',
      'qc_defects',
    ]) {
      expect(guide).toContain(DESIGN_PARTS[part])
    }
    expect(STYLE_SKILL_PROMPT).toContain(DESIGN_PARTS.style_guide)
    expect(OUTLINE_PROMPT).toContain(DESIGN_PARTS.outline_guide)
    expect(pageSpecPrompt(1280, 720)).toContain(DESIGN_PARTS.page_layout)
    // The deck style is the object the pages name, indented into the guide's code block
    expect(guide).toContain('```json\n{\n  "colors": {"background":"#RRGGBB"')
    expect(guide).toContain('`deck/style.json`')
  })

  it('carries no design rule of its own', () => {
    const guide = SLIDES_GUIDES.design.content
    expect(guide).not.toMatch(
      /tension, a number|Never more than the two accents|light neutral|three parallel points|restrained polish|at most four or five|Solid colors only|big titles 32 to 48|visual anchor/,
    )
  })

  it('fills the narration guide with the text the app prompt is made of', () => {
    const guide = SLIDES_GUIDES.narration.content
    expect(guide).not.toContain('{{')
    expect(NARRATION_PROMPT).not.toContain('{{')
    for (const part of [
      'narration_writing',
      'narration_speaking',
      'narration_linking',
      'narration_pacing',
    ]) {
      expect(guide).toContain(NARRATION_PARTS[part])
      expect(NARRATION_PROMPT).toContain(NARRATION_PARTS[part])
    }
    expect(guide).toContain(NARRATION_PARTS.narration_occasions!)
    expect(guide).toContain(NARRATION_PARTS.narration_thread!)
    expect(NARRATION_PLAN_PROMPT).toContain(NARRATION_PARTS.narration_thread!)
    for (const key of NARRATION_REWRITES) expect(NARRATION_REWRITE[key]).not.toBe('')
    expect(NARRATION_REWRITE_PROMPT).toContain(NARRATION_PARTS.narration_speaking)
  })

  it('asks for a length in seconds under a minute, in minutes above with the words that fill it, or for a brisk talk', () => {
    expect(narrationLength(0.5)).toContain('about 30 seconds to say')
    expect(narrationLength(2.54)).toContain('about 2.5 minutes to say')
    expect(narrationLength(2)).toContain('280 English words or 500 CJK characters in all')
    expect(narrationLength(0.02)).toContain('10 English words or 10 CJK characters')
    expect(narrationLength(0)).toMatch(/^Keep it brisk/)
  })

  it('leaves an unknown placeholder as written', () => {
    expect(fillTemplate('a {{W}} b {{other}}', { W: '1280' })).toBe('a 1280 b {{other}}')
  })
})
