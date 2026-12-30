import type { MenuGlyphName } from '@genoffice/ui/office-glyphs'

/** Page Number ▾: the glyph of a place on the page */
export const pageNumberIcon = (
  kind: 'header' | 'footer',
  align: 'left' | 'center' | 'right',
): MenuGlyphName =>
  (
    ({
      header: { left: 'numberTopLeft', center: 'numberTopCenter', right: 'numberTopRight' },
      footer: {
        left: 'numberBottomLeft',
        center: 'numberBottomCenter',
        right: 'numberBottomRight',
      },
    }) as const
  )[kind][align]

/** Text Direction ▾: by the direction's name, since a cell and a page call theirs differently */
export const directionIcon = (label: string): MenuGlyphName =>
  label === 'ribbonDocVertical'
    ? 'directionVertical'
    : label === 'ribbonTextDirectionRotate90'
      ? 'directionRotate90'
      : label === 'ribbonTextDirectionRotate270'
        ? 'directionRotate270'
        : label === 'ribbonTextDirectionStacked'
          ? 'directionStacked'
          : 'directionHorizontal'
