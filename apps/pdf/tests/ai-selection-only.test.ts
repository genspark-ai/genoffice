/**
 * "Selection only" and "Select region for AI" in the PDF app
 * (genspark-ai/genoffice#3161): the context of a scoped request, the pages its
 * tools may change, and the region helpers.
 */
import { describe, expect, it } from 'vitest'
import type { AgentToolCall } from '@genoffice/agent-core'
import { createPdfSkill } from '../src/renderer/ai/pdf-skill'
import type { PdfAiDeps } from '../src/renderer/ai/tools'
import { SCOPE_OFF_TOOLS, scopeRefusal } from '../src/renderer/ai/selection-scope'
import { regionDisplayRect, regionNeedsPicture, textUnderRect } from '../src/renderer/ai/region'
import type { PageEntry } from '../src/renderer/search'

type Sel = ReturnType<PdfAiDeps['selection']>

function makeDeps(over: Partial<PdfAiDeps> = {}): PdfAiDeps {
  return {
    fileName: () => 'cv.pdf',
    pageCount: () => 4,
    currentPage: () => 2,
    readOnly: () => false,
    ocrText: () => null,
    selection: () => null,
    pendingSummary: () => '3 pending highlights',
    annotationSummary: () => 'Saved annotations: 5 notes',
    metadata: () => ({ title: 'Jane Doe CV' }),
    outline: () => [{ title: 'Summary' }],
    selectionOnly: () => false,
    regionPictureSent: () => false,
    ...over,
  } as unknown as PdfAiDeps
}

const textSel: Sel = { page: 2, lastPage: 2, text: 'Engineer with ten years of experience.' }
const call = (name: string, input: Record<string, unknown> = {}): AgentToolCall => ({
  id: name,
  name,
  input,
})

describe('the context of a Selection only request', () => {
  it('carries the selection and its page, and nothing about the rest of the document', () => {
    const skill = createPdfSkill(makeDeps({ selection: () => textSel, selectionOnly: () => true }))
    const ctx = skill.buildContext?.() ?? ''
    expect(ctx).toContain('Selection-only request')
    expect(ctx).toContain('only page 2 may be changed')
    expect(ctx).toContain('Engineer with ten years of experience.')
    expect(ctx).not.toContain('outline')
    expect(ctx).not.toContain('Jane Doe CV')
    expect(ctx).not.toContain('pending highlights')
    expect(ctx).not.toContain('Saved annotations')
    expect(ctx).not.toContain('viewing page')
  })

  it('is off by default: the same selection keeps the document context', () => {
    const ctx = createPdfSkill(makeDeps({ selection: () => textSel })).buildContext?.() ?? ''
    expect(ctx).not.toContain('Selection-only request')
    expect(ctx).toContain('Jane Doe CV')
    expect(ctx).toContain('Engineer with ten years of experience.')
  })

  it('does nothing without a selection, even with the toggle on', () => {
    const ctx = createPdfSkill(makeDeps({ selectionOnly: () => true })).buildContext?.() ?? ''
    expect(ctx).not.toContain('Selection-only request')
    expect(ctx).toContain('"cv.pdf", 4 pages')
  })

  it('hides the document-wide tools only in a scoped run', () => {
    let on = false
    const skill = createPdfSkill(makeDeps({ selection: () => textSel, selectionOnly: () => on }))
    skill.buildContext?.()
    expect(skill.tools.map((t) => t.name)).toContain('apply_ops')
    on = true
    skill.buildContext?.()
    const names = skill.tools.map((t) => t.name)
    for (const name of SCOPE_OFF_TOOLS) expect(names).not.toContain(name)
    expect(names).toContain('edit_text')
    expect(names).toContain('read_pages')
  })
})

describe('tools in a Selection only run', () => {
  it('refuses edits on other pages and document-wide tools', () => {
    expect(scopeRefusal(call('edit_text', { page: 3 }), 2, 2)?.isError).toBe(true)
    expect(scopeRefusal(call('markup_text', { page: 1 }), 2, 2)?.output).toMatch(/page 2/)
    expect(scopeRefusal(call('set_watermark', { text: 'X' }), 2, 2)?.isError).toBe(true)
    expect(scopeRefusal(call('apply_ops', { ops: [] }), 2, 2)?.isError).toBe(true)
    // a page tool without a usable page is refused rather than guessed
    expect(scopeRefusal(call('insert_text', {}), 2, 2)?.isError).toBe(true)
  })

  it('allows edits on the selected pages and reading anywhere', () => {
    expect(scopeRefusal(call('edit_text', { page: 2 }), 2, 3)).toBeNull()
    expect(scopeRefusal(call('insert_text', { page: 3 }), 2, 3)).toBeNull()
    expect(scopeRefusal(call('read_pages', { start: 1, end: 4 }), 2, 2)).toBeNull()
    expect(scopeRefusal(call('search_text', { query: 'x' }), 2, 2)).toBeNull()
  })

  it('the skill applies the refusal before the tool runs', async () => {
    const skill = createPdfSkill(makeDeps({ selection: () => textSel, selectionOnly: () => true }))
    skill.buildContext?.()
    // makeDeps has no editing deps: reaching the tool would throw
    const exec = await skill.executeTool(
      call('edit_text', { page: 4, old_text: 'a', new_text: 'b' }),
    )
    expect(exec.isError).toBe(true)
  })
})

describe('a region as the AI scope', () => {
  const region: Sel = {
    page: 1,
    lastPage: 1,
    text: '',
    region: { x: 40, y: 60, width: 200, height: 120, picture: true },
  }

  it('says where the region is and that its picture is attached', () => {
    const ctx =
      createPdfSkill(
        makeDeps({ selection: () => region, regionPictureSent: () => true }),
      ).buildContext?.() ?? ''
    expect(ctx).toContain('marked a region on page 1')
    expect(ctx).toContain('x 40, y 60, 200 × 120 pt')
    expect(ctx).toContain('a picture of it is attached')
  })

  it('tells the model when it cannot see the picture', () => {
    const ctx = createPdfSkill(makeDeps({ selection: () => region })).buildContext?.() ?? ''
    expect(ctx).toContain('cannot see pictures')
  })

  it('quotes the text inside a text region', () => {
    const withText: Sel = {
      page: 1,
      lastPage: 1,
      text: 'Quarterly revenue grew 12%.',
      region: { x: 0, y: 0, width: 100, height: 20, picture: false },
    }
    const ctx = createPdfSkill(makeDeps({ selection: () => withText })).buildContext?.() ?? ''
    expect(ctx).toContain('Quarterly revenue grew 12%.')
    expect(ctx).not.toContain('picture')
  })
})

describe('region helpers', () => {
  // two lines of text in PDF user space (y up): "Hello world" at y 700, "Second line" at y 680
  const entry: PageEntry = {
    text: 'Hello world\nSecond line\n',
    lower: 'hello world\nsecond line\n',
    items: [
      { start: 0, end: 11, x: 100, y: 700, w: 110, h: 12 },
      { start: 12, end: 23, x: 100, y: 680, w: 110, h: 12 },
    ],
  }

  it('reads the text inside the rectangle only', () => {
    expect(textUnderRect(entry, [90, 695, 220, 715])).toBe('Hello world')
    expect(textUnderRect(entry, [90, 675, 220, 715])).toBe('Hello worldSecond line')
    expect(textUnderRect(entry, [90, 100, 220, 200])).toBe('')
  })

  it('treats a region with next to no text as a picture', () => {
    expect(regionNeedsPicture('')).toBe(true)
    expect(regionNeedsPicture(' a b ')).toBe(true)
    expect(regionNeedsPicture('Hello world')).toBe(false)
  })

  it('reports the region as displayed, from the page’s top-left', () => {
    const geom = { pw: 600, ph: 800, rot: 0 }
    // PDF y is up: a box from y 700 to 750 sits 50 pt below the top
    expect(regionDisplayRect(geom, [100, 700, 300, 750])).toEqual({
      x: 100,
      y: 50,
      width: 200,
      height: 50,
    })
    // rotated a quarter turn, the page is displayed 800 wide and 600 tall
    const turned = regionDisplayRect({ pw: 600, ph: 800, rot: 90 }, [100, 700, 300, 750])
    expect(turned.width).toBe(50)
    expect(turned.height).toBe(200)
  })
})
