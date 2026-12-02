import { describe, expect, it } from 'vitest'
import {
  OUTLINE_PROMPT,
  pageSpecPrompt,
  STYLE_SKILL_PROMPT,
} from '@genoffice/pipelines/slides/prompts'
import systemPrompt from '../src/renderer/ai/prompts/system.md?raw'

describe('generation prompts', () => {
  it('fills every placeholder', () => {
    const page = pageSpecPrompt(960, 720)
    for (const prompt of [page, STYLE_SKILL_PROMPT, OUTLINE_PROMPT]) {
      expect(prompt).not.toContain('{{')
      expect(prompt).toBe(prompt.trimEnd())
    }
    expect(page).toContain('## Canvas\n960x720 px, origin top-left.')
  })

  it('quotes the shared layout library and anti-patterns', () => {
    expect(OUTLINE_PROMPT).toContain('\n- cover: `cover_typography_hero`')
    expect(OUTLINE_PROMPT).toContain('\n- data: `kpi_cards_row`')
    expect(pageSpecPrompt(1280, 720)).toContain('\n- Rainbow cards:')
  })

  it('teaches the page prompt the layout containers', () => {
    const page = pageSpecPrompt(1280, 720)
    expect(page).toContain('{"type":"row","x":80,"y":220,"w":1120,"gap":24,"children":[')
    expect(page).toContain('"fit":"shrink"')
  })

  it('describes what containers are good for without ordering them, and sets no counts', () => {
    const page = pageSpecPrompt(1280, 720)
    expect(page).toContain('- Containers are the reliable way to stack and repeat things')
    expect(page).not.toMatch(
      /ONE column|every group of stacked|at most 4-5|self-check|never for every card/,
    )
    expect(OUTLINE_PROMPT).not.toMatch(/get images by default|at least three different/)
    expect(systemPrompt).not.toMatch(/Step E|2–4 elements per page|get images by default/)
  })

  it('leaves the design to the model: no layout menu, no hook formula, no size or palette recipe', () => {
    expect(STYLE_SKILL_PROMPT).toContain('"language": "A short paragraph in your own words."')
    expect(STYLE_SKILL_PROMPT).toContain(
      '"fonts": {"title":"Font Name","latin":"Font Name","body":"Font Name"}',
    )
    expect(STYLE_SKILL_PROMPT).not.toMatch(
      /cover_typography_hero|highest priority|28-60|at least 2/,
    )
    expect(OUTLINE_PROMPT).toContain('Layout names in common use (a vocabulary, not a menu):')
    expect(OUTLINE_PROMPT).not.toMatch(/Selection criteria|at most 20|tension|must not/)
    const page = pageSpecPrompt(1280, 720)
    expect(page).toContain('the composition, the hierarchy and the emphasis are yours to decide')
    expect(page).not.toMatch(/32-48|visual anchor|use the whole page|one stroke weight/)
  })

  it('says what a retest showed the pages had to guess', () => {
    const page = pageSpecPrompt(960, 720)
    expect(page).toContain('1 px is 0.75 pt')
    expect(page).toContain('"flipV":true draws it from bottom-left to top-right')
    expect(page).toContain('their coordinates are not positions to copy')
    expect(page).toContain('A cover or a closing page is not a content page')
    expect(page).toContain('let the body reach the bottom margin')
    expect(page).toContain(
      'something the deck style or the page brief explicitly asks for is not one',
    )
    expect(STYLE_SKILL_PROMPT).toContain('how the cover and the closing page are treated')
    expect(STYLE_SKILL_PROMPT).not.toContain('"backgrounds":{"cover"')
    expect(OUTLINE_PROMPT).toContain('in one short sentence (about 25 words or 40 CJK characters')
  })

  it("draws the look from the subject and names the looks that are nobody's choice", () => {
    expect(STYLE_SKILL_PROMPT).toContain('it comes from the subject')
    expect(STYLE_SKILL_PROMPT).toContain('A stated preference always wins')
    expect(STYLE_SKILL_PROMPT).toContain('Spend the boldness in one place')
    const page = pageSpecPrompt(1280, 720)
    expect(page).toContain('\n- Numbered markers (01 / 02 / 03) on items that are not a sequence')
    expect(page).not.toMatch(/eyebrow/)
  })

  it('leaves the number of photos and their fit to the page plan', () => {
    const page = pageSpecPrompt(1280, 720)
    expect(page).toContain('Photos may only use URLs from the "available images" list')
    expect(page).not.toMatch(/At most 3 image|stock photo/)
  })

  it('sizes type in points everywhere and no longer speaks of HTML', () => {
    expect(STYLE_SKILL_PROMPT).toContain('Sizes are in pt')
    expect(STYLE_SKILL_PROMPT).not.toMatch(/\dpx|\]px/)
    for (const prompt of [systemPrompt, OUTLINE_PROMPT, STYLE_SKILL_PROMPT]) {
      expect(prompt).not.toMatch(/HTML|CSS/)
    }
  })
})
