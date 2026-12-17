import antiPatternsMd from './guides/parts/anti-patterns.md?raw'
import layoutLibraryMd from './guides/parts/layout-library.md?raw'
import outlineGuideMd from './guides/parts/outline-guide.md?raw'
import pageLayoutContainersMd from './guides/parts/page-layout-containers.md?raw'
import pageLayoutMd from './guides/parts/page-layout.md?raw'
import qcDefectsMd from './guides/parts/qc-defects.md?raw'
import styleGuideMd from './guides/parts/style-guide.md?raw'
import styleShapeMd from './guides/parts/style-shape.md?raw'
import { GENERATED_PICTURES_HINT } from './outline'

/** Design text the app's prompts, the CLI guide and the QC pass all quote, so they cannot drift. */
export const DESIGN_PARTS: Readonly<Record<string, string>> = {
  style_shape: styleShapeMd.trimEnd(),
  style_guide: styleGuideMd.trimEnd(),
  outline_guide: outlineGuideMd.trimEnd(),
  layout_library: layoutLibraryMd.trimEnd(),
  page_layout: `${pageLayoutContainersMd.trimEnd()}\n${pageLayoutMd.trimEnd()}`,
  page_layout_flat: pageLayoutMd.trimEnd(),
  anti_patterns: antiPatternsMd.trimEnd(),
  qc_defects: qcDefectsMd.trimEnd(),
  generated_pictures: GENERATED_PICTURES_HINT,
}

/** Replaces `{{name}}` with its value; a placeholder alone on a line passes its indent on to every line of the value. */
export function fillTemplate(template: string, values: Readonly<Record<string, string>>): string {
  const has = (key: string) => Object.prototype.hasOwnProperty.call(values, key)
  return template
    .replace(/^([ \t]*)\{\{(\w+)\}\}$/gm, (whole, indent: string, key: string) =>
      has(key)
        ? values[key]!.split('\n')
            .map((line) => indent + line)
            .join('\n')
        : whole,
    )
    .replace(/\{\{(\w+)\}\}/g, (whole, key: string) => (has(key) ? values[key]! : whole))
}
