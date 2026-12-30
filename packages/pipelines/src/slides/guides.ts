import { DESIGN_PARTS, fillTemplate } from './design-parts'
import designMd from './guides/design.md?raw'
import narrationMd from './guides/narration.md?raw'
import specMd from './guides/spec.md?raw'
import { NARRATION_PARTS } from './narration-prompts'

/** Agent-facing guides for building a deck from a spec; the app and the genoffice CLI print the same text. */
export const SLIDES_GUIDES: Readonly<
  Record<'design' | 'spec' | 'narration', { description: string; content: string }>
> = {
  design: {
    description:
      'Deck design workflow: the deck style first, then a page-by-page outline, the page layout rules, anti-patterns and the QC loop',
    content: fillTemplate(designMd, DESIGN_PARTS),
  },
  spec: {
    description:
      'The deck spec JSON that `create --type pptx --spec` turns into a pptx: canvas, element types, fields and limits',
    content: specMd,
  },
  narration: {
    description:
      "Narrating a deck: writing each slide's script for the ear, linking sentences to the elements they are about, pacing, then voicing it",
    content: fillTemplate(narrationMd, NARRATION_PARTS),
  },
}
