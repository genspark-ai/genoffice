/**
 * The three generation requests (deck style, outline, one page's spec) as the
 * system and user text a model is sent. The app's AI panel and
 * `genoffice slides prompt` both build their requests here, so a request
 * written for training reads exactly like the one sent in production.
 *
 * Free of the pptx engine: the renderer imports this file on its own.
 */
import { DESIGN_PARTS, fillTemplate } from './design-parts'
import outlineMd from './prompts/outline.md?raw'
import pageSpecMd from './prompts/page-spec.md?raw'
import pageContainersMd from './prompts/page/containers.md?raw'
import pageShapeFlatMd from './prompts/page/shape-flat.md?raw'
import pageShapeMd from './prompts/page/shape.md?raw'
import pageStyleNamesMd from './prompts/page/style-names.md?raw'
import styleSkillMd from './prompts/style-skill.md?raw'

/** Bumped whenever the text of a request changes; a training sample records the one it was built with. */
export const PROMPT_VERSION = 10

export interface PromptText {
  system: string
  user: string
}

export type FontScript = 'latin' | 'sc' | 'tc' | 'ja' | 'ko'

/** A family the style may choose, with the script it is for. */
export interface FontChoice {
  family: string
  script: FontScript
}

const SCRIPT_LABEL: Record<FontScript, string> = {
  latin: 'Latin',
  sc: 'Simplified CJK',
  tc: 'Traditional CJK',
  ja: 'Japanese',
  ko: 'Korean',
}

export const STYLE_SKILL_PROMPT = fillTemplate(styleSkillMd.trimEnd(), DESIGN_PARTS)
export const OUTLINE_PROMPT = fillTemplate(outlineMd.trimEnd(), DESIGN_PARTS)

/**
 * `flat` is the page written out in full: every element by x/y/w/h and by its own values, no
 * containers, no style names, no notes. It is the form pages converted from HTML are in, and the
 * prompt a model trained on them is sent.
 */
export type PagePromptVariant = 'full' | 'flat'

export function pageSpecPrompt(
  canvasW: number,
  canvasH: number,
  variant: PagePromptVariant = 'full',
): string {
  const flat = variant === 'flat'
  const filled = fillTemplate(pageSpecMd.trimEnd(), {
    ...DESIGN_PARTS,
    page_shape: (flat ? pageShapeFlatMd : pageShapeMd).trimEnd(),
    page_containers: flat ? '' : pageContainersMd.trimEnd(),
    page_style_names: flat ? '' : pageStyleNamesMd.trimEnd(),
    page_layout: flat ? DESIGN_PARTS.page_layout_flat! : DESIGN_PARTS.page_layout!,
    W: String(canvasW),
    H: String(canvasH),
  })
  // A part left out leaves its line empty
  return flat ? filled.replace(/\n{3,}/g, '\n\n') : filled
}

/** The font menu as the block the style request carries; empty when there is nothing to choose from. */
export function fontMenuBlock(menu: readonly FontChoice[]): string {
  if (menu.length === 0) return ''
  const lines = (Object.keys(SCRIPT_LABEL) as FontScript[])
    .map((script) => {
      const families = menu.filter((o) => o.script === script).map((o) => o.family)
      return families.length ? `  ${SCRIPT_LABEL[script]}: ${families.join(', ')}` : ''
    })
    .filter(Boolean)
  return `\nAvailable fonts (choose every font from this list, written exactly as listed):\n${lines.join('\n')}`
}

function canvasLine(canvas: { w: number; h: number } | undefined, what: string): string {
  if (!canvas || (canvas.w === 1280 && canvas.h === 720)) return ''
  return `\nSlide canvas: ${canvas.w}x${canvas.h} px (${canvas.h > canvas.w ? 'portrait' : canvas.h < canvas.w ? 'landscape' : 'square'}); ${what} for this shape.`
}

export interface StyleRequest {
  topic: string
  styleHint?: string
  questionnaire?: string
  /** The material and requirements the deck is made from */
  context?: string
  canvas?: { w: number; h: number }
  /** Families this machine has or can download; absent or empty leaves the choice open */
  fonts?: readonly FontChoice[]
}

export function styleRequest(r: StyleRequest): PromptText {
  const hint = r.styleHint ? `\nStyle preference: ${r.styleHint}` : ''
  const q = r.questionnaire ? `\nUser questionnaire answers: ${r.questionnaire}` : ''
  const ctx = r.context ? `\nReference material/requirements: ${r.context}` : ''
  return {
    system: STYLE_SKILL_PROMPT,
    user: `Topic and style preferences: ${r.topic}${hint}${q}${ctx}${canvasLine(r.canvas, 'set the sizes')}${fontMenuBlock(r.fonts ?? [])}\nOutput the Style Skill.`,
  }
}

export interface OutlineRequest {
  topic: string
  /** How many pages this request plans */
  count: number
  context?: string
  styleSkill?: string
  canvas?: { w: number; h: number }
  /** A later batch of a long deck: the page it starts at and the hook the earlier pages were planned around */
  startPage?: number
  continueFrom?: { coreHook: string; pages?: readonly NeighborPage[] }
}

/** How much of an earlier page's brief a later planning batch is shown. */
export const EARLIER_BRIEF_CHARS = 160

function briefOf(p: NeighborPage, max: number): string {
  const brief = p.brief?.trim().replace(/\s+/g, ' ').slice(0, max)
  return `${p.type ? `[${p.type}] ` : ''}${p.title}${brief ? ` \u2014 ${brief}` : ''}`
}

function earlierPages(pages: readonly NeighborPage[] | undefined): string {
  if (!pages?.length) return ''
  return `\nThe pages planned so far:\n${pages.map((p, i) => `${i + 1}. ${briefOf(p, EARLIER_BRIEF_CHARS)}`).join('\n')}`
}

export function outlineRequest(r: OutlineRequest): PromptText {
  const styleBlock = r.styleSkill
    ? `\n[Confirmed design style Style Skill; choose layout accordingly while planning]:\n${r.styleSkill}`
    : ''
  const contHint = r.continueFrom
    ? `\nThis continues the earlier plan starting at page ${r.startPage}, ${r.count} pages in total; stay narratively coherent with what came before. Core Hook: ${r.continueFrom.coreHook}. Return only these ${r.count} pages' pages (core_hook identical to before).${earlierPages(r.continueFrom.pages)}`
    : `\nPlan ${r.count} pages in total.`
  const canvasHint = canvasLine(r.canvas, 'plan layouts and the amount of content per page')
  return {
    system: OUTLINE_PROMPT,
    user: `Topic: ${r.topic}${r.context ? `\nReference material/requirements: ${r.context}` : ''}${styleBlock}${canvasHint}${contHint}\nOutput the JSON.`,
  }
}

/** What follows the outline request when the outline it produced has defects: the defects and the outline itself. */
export function outlineRepairFollowUp(outline: string, defects: readonly string[]): string {
  return (
    '\n\nYour previous outline was read. Defects found:\n' +
    defects.map((d) => `- ${d}`).join('\n') +
    `\n\nPrevious outline:\n${outline.trim()}\n\n` +
    'Return the whole corrected JSON object. Fix every defect and change nothing the fixes do not need.'
  )
}

/** Reference material beyond this is cut: every page request repeats it. */
export const PAGE_CONTEXT_CHARS = 4000

/** How much of a neighboring page's brief a page request carries. */
export const NEIGHBOR_BRIEF_CHARS = 300

/** The page before or after the one being designed, as the outline plans it. */
export interface NeighborPage {
  title: string
  type?: string
  brief?: string
}

/** What the search knows of a picture the page may use. */
export interface PageImage {
  url: string
  /** The search the outline planned it from */
  query?: string
  width?: number
  height?: number
}

export interface PageRequest {
  canvasW: number
  canvasH: number
  /** The deck's Style Skill */
  style: string
  coreHook: string
  pageIndex: number
  totalPages: number
  title: string
  /** The outline's kind of page: cover, content, data, closing */
  type?: string
  layout: string
  brief: string
  images: readonly string[]
  /** What is known of the images, by URL */
  imageDetails?: readonly PageImage[]
  /** Searches the outline planned a photo from that found nothing */
  missingImages?: readonly string[]
  prev?: NeighborPage
  next?: NeighborPage
  topic?: string
  context?: string
  /** A saved template's chrome block for this page's role */
  skeleton?: string
  /** Which page prompt the request carries; `full` when left out */
  variant?: PagePromptVariant
}

function neighborLine(label: string, p: NeighborPage): string {
  return `\n${label}: ${briefOf(p, NEIGHBOR_BRIEF_CHARS)}`
}

function imageNote(d: PageImage | undefined): string {
  if (!d) return ''
  const parts: string[] = []
  if (d.query) parts.push(`searched for "${d.query}"`)
  if (d.width && d.height) {
    const ratio = d.width / d.height
    const shape = ratio > 1.1 ? 'landscape' : ratio < 0.9 ? 'portrait' : 'square'
    parts.push(`${d.width}x${d.height} px, ${shape}`)
  }
  return parts.length ? ` (${parts.join('; ')})` : ''
}

function neighborBlock(prev?: NeighborPage, next?: NeighborPage): string {
  if (!prev && !next) return ''
  return (
    '\n' +
    (prev ? neighborLine('The page before', prev) : '') +
    (next ? neighborLine('The page after', next) : '') +
    `\nContext only: this page leaves to ${prev && next ? 'them' : 'it'} what ${prev && next ? 'they carry' : 'it carries'}${next ? ', and its notes lead into the page after' : ''}. Design only this page.`
  )
}

/** A page request, and how much of the start of `user` every page of the deck repeats. */
export interface PagePromptText extends PromptText {
  sharedChars: number
}

export function pageRequest(r: PageRequest): PagePromptText {
  const imgBlock = r.images.length
    ? `\nAvailable image URLs (put them into image elements; do not invent placeholder blocks):\n${r.images.map((u, i) => `${i + 1}. ${u}${imageNote(r.imageDetails?.find((d) => d.url === u))}`).join('\n')}`
    : ''
  const missingBlock = r.missingImages?.length
    ? `\nNo picture was found for: ${r.missingImages.map((q) => `"${q}"`).join(', ')}. The page does without ${r.missingImages.length > 1 ? 'them' : 'it'}.`
    : ''
  const ctxBlock = r.context
    ? `\n\nReference material (all real names/figures/facts come from here; do not invent):\n${r.context.slice(0, PAGE_CONTEXT_CHARS)}`
    : ''
  const skeletonBlock = r.skeleton ? `\n\n${r.skeleton}` : ''
  const shared =
    `This is the deck's unified style (this page must follow it strictly to stay consistent across pages):\n${r.style}\n\n` +
    (r.topic ? `Deck topic: ${r.topic}\n` : '') +
    `Deck-wide narrative Core Hook: ${r.coreHook}\n\n`
  return {
    system: pageSpecPrompt(r.canvasW, r.canvasH, r.variant),
    sharedChars: shared.length,
    user:
      shared +
      `Now design page ${r.pageIndex}/${r.totalPages}.\n` +
      `Title: ${r.title}\n${r.type ? `Type: ${r.type}\n` : ''}Layout: ${r.layout}\nContent brief (use real data/facts): ${r.brief}${imgBlock}${missingBlock}${neighborBlock(r.prev, r.next)}${ctxBlock}${skeletonBlock}\n\n` +
      "Return only this page's spec JSON.",
  }
}

/** A page that built with defects, as the request that asks for it again. */
export interface PageRepairRequest extends PageRequest {
  /** The spec the model wrote */
  spec: string
  issues: readonly string[]
  /** Text boxes the builder grew, with the height the real fonts need */
  notes?: readonly string[]
}

export function pageRepairRequest(r: PageRepairRequest): PromptText {
  const page = pageRequest(r)
  return {
    system: page.system,
    user: page.user + pageRepairFollowUp(r.spec, r.issues, r.notes ?? [], r.variant),
  }
}

/** What follows the page request when the spec it produced could not be read or built. */
export function pageRejectedFollowUp(error: string): string {
  return `\n\nYour previous output was rejected: ${error}. Output the corrected JSON object only.`
}

/** What the page loop reports for a turn that stopped at the output limit. */
export const PAGE_TRUNCATED_ERROR =
  'the answer reached the output limit before the spec was complete'

/** What follows the page request when the answer stopped at the output limit: nothing was rejected, the spec was never finished. */
export function pageTruncatedFollowUp(): string {
  return '\n\nYour previous answer reached the output limit before the spec was complete, so none of it was kept. Write the spec JSON now, directly, without drafting it first.'
}

/** What follows the page request when the spec built with defects: the defects, the measured heights and the spec itself. */
export function pageRepairFollowUp(
  spec: string,
  issues: readonly string[],
  notes: readonly string[],
  variant: PagePromptVariant = 'full',
): string {
  const list = (items: readonly string[]) => items.map((s) => `- ${s}`).join('\n')
  const nested =
    variant === 'flat'
      ? ''
      : ' "element 3.1" is children[1] of the container at 3, whose own box is "element 3".'
  return (
    `\n\nYour previous spec for this page was built and measured with the real fonts. "element N" is the N-th entry of your "elements" array, counted from 0;${nested} Defects found:\n` +
    list(issues) +
    (notes.length
      ? `\n\nMeasured text heights (the builder grew these boxes downwards, which is what pushed them into their neighbors):\n${list(notes)}`
      : '') +
    `\n\nPrevious spec:\n${spec.trim()}\n\n` +
    'Return the whole corrected spec JSON for this page. Fix every defect by moving or resizing boxes, by reducing a font size within the allowed ranges, or by shortening copy that cannot fit; keep the content, palette and composition, and change nothing the fixes do not need.'
  )
}
