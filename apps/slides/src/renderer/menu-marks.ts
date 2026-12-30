/** Which row of a dropdown is the current one, read from the slide as it is drawn. */
import type { PictureRenderNode } from '@genoffice/pptx-render'
import { applyColorMods } from '../../../../packages/pptx-engine/src/color'
import type { ActionCtx } from './action-context'
import { PICTURE_STYLES, RECOLOR_ACCENTS } from './picture-presets'
import { hasTextBody, selectionNodes } from './selection-targets'
import { BUILTIN_VARIANTS, sameColors, type ThemeScheme } from './theme-variants'
import { THEME_PRESETS } from './themes'

const common = <T>(values: T[]): T | null =>
  values.length && values.every((v) => v === values[0]) ? values[0]! : null

/** Line Spacing and Columns: the value every selected text shape agrees on */
export function readTextMarks(ctx: ActionCtx): {
  lineSpacingPct: number | null
  columns: number | null
} {
  const texts = selectionNodes(
    ctx.editing ? { ...ctx, selectedIds: [ctx.editing.sourceId] } : ctx,
    hasTextBody,
  ).flatMap(({ node }) =>
    (node.type === 'text' || node.type === 'shape') && node.text ? [node.text] : [],
  )
  const spacings = texts.flatMap((text) =>
    text.lines.flatMap(({ para }) =>
      para ? [para.lineExactPt != null ? null : (para.lineSpacingPct ?? 100)] : [],
    ),
  )
  return {
    // an open edit holds spacing the slide does not have yet
    lineSpacingPct: ctx.editing ? null : common(spacings),
    columns: common(texts.map((text) => text.columns?.count ?? 1)),
  }
}

/** The built-in theme whose colours, or one of its variants', the deck has */
export const currentThemeId = (scheme: ThemeScheme | null): string | null =>
  (scheme &&
    THEME_PRESETS.find((tp) => BUILTIN_VARIANTS.get(tp.name)?.some((v) => sameColors(v, scheme)))
      ?.id) ??
  null

type PictureLook = Pick<
  PictureRenderNode,
  'stroke' | 'shadow' | 'reflection' | 'softEdgePx' | 'clip' | 'scene3d'
>

const near = (a: number | undefined, b: number | undefined, tol: number) =>
  Math.abs((a ?? 0) - (b ?? 0)) <= tol

const rgb = (hex: string) => hex.slice(0, 7).toUpperCase()

/** The picture style a picture has, by what the style writes; null for none of them */
export function pictureStyleKey(node: PictureLook, scale: number): string | null {
  const px = (emu: number | undefined) => ((emu ?? 0) / 9525) * scale
  const hit = PICTURE_STYLES.find(({ style }) => {
    const { outline, shadow, reflection } = style
    return (
      !!node.clip === (style.prst !== 'rect') &&
      !!node.stroke === !!outline &&
      (!outline ||
        (near(node.stroke!.widthPt, outline.w / 12700, 0.05) &&
          rgb(node.stroke!.color) === rgb(outline.color))) &&
      !!node.shadow === !!shadow &&
      (!shadow ||
        (!!node.shadow!.inner === !!shadow.inner &&
          near(node.shadow!.blurPx, px(shadow.blurRad), 0.1) &&
          near(node.shadow!.distPx, px(shadow.dist), 0.1))) &&
      !!node.reflection === !!reflection &&
      near(node.softEdgePx, px(style.softEdge ?? undefined), 0.1) &&
      (node.scene3d?.bevelTop?.preset ?? null) === (style.bevel?.prst ?? null) &&
      (node.scene3d?.cameraPreset ?? 'orthographicFront') ===
        (style.camera?.prst ?? 'orthographicFront')
    )
  })
  return hit?.key ?? null
}

const BLACK = '#000000'
const WHITE = '#FFFFFF'
const pct = (value: number) => ({ '@_val': String(value) })
const mods = (kind: 'dark' | 'light' | 'sepia') =>
  kind === 'light'
    ? { 'a:shade': pct(45000), 'a:satMod': pct(135000) }
    : kind === 'dark'
      ? { 'a:tint': pct(45000), 'a:satMod': pct(400000) }
      : { 'a:tint': pct(50000), 'a:satMod': pct(180000) }

/** The Recolor cell a picture is on: a preset's key or `dark3` / `light0`; null for none of them */
export function recolorKey(
  look: Pick<PictureRenderNode, 'duotone' | 'biLevel' | 'lum'>,
  accentHex: (accent: number, kind: 'dark' | 'light') => string | undefined,
): string | null {
  if (look.biLevel != null) {
    const cut = [0.25, 0.5, 0.75].find((v) => near(v, look.biLevel, 0.005))
    return cut ? `bw${cut * 100}` : null
  }
  if (!look.duotone)
    return near(look.lum?.bright, 0.7, 0.001) && near(look.lum?.contrast, -0.7, 0.001)
      ? 'washout'
      : 'none'
  const [dark, light] = look.duotone.map(rgb) as [string, string]
  const is = (d: string, l: string) => dark === rgb(d) && light === rgb(l)
  if (is(BLACK, WHITE)) return 'gray'
  if (is(BLACK, applyColorMods('#D9C3A5', mods('sepia')))) return 'sepia'
  for (const kind of ['dark', 'light'] as const)
    for (const accent of RECOLOR_ACCENTS) {
      const hex = accentHex(accent, kind)
      if (!hex) continue
      const tone = applyColorMods(`#${hex.replace(/^#/, '')}`, mods(kind))
      if (kind === 'dark' ? is(BLACK, tone) : is(tone, WHITE)) return `${kind}${accent}`
    }
  return null
}

/** The colour scheme a chart's series are in; `default` when none states a colour of its own */
export function chartSchemeKey(
  data: {
    seriesColors: Array<string | undefined>
    pointColors: Array<Array<string | undefined> | undefined>
    sizeRows: number[]
  } | null,
  schemes: ReadonlyArray<{ key: string; colors: string[] }> | null,
): string | null {
  if (!data || !schemes) return null
  // points with colours of their own show those; otherwise the series' colour tells
  const points = data.pointColors.find((row) => row?.some(Boolean))
  const colors = points
    ? [...points]
    : data.seriesColors.filter((_, row) => !data.sizeRows.includes(row))
  const inColors = (own: string[]) =>
    own.length > 0 && colors.every((c, i) => !!c && rgb(c) === rgb(own[i % own.length]!))
  // the default takes the theme's accents, which the first colourful scheme spells out
  const accents = schemes.find((s) => s.key === 'colorful')?.colors ?? []
  if (colors.every((c) => !c) || inColors(accents)) return 'default'
  return schemes.find((s) => inColors(s.colors))?.key ?? null
}
