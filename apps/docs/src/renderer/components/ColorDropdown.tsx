import type { ComponentProps } from 'react'
import { ColorDropdown as SharedColorDropdown } from '@genoffice/ui'
import { usePaletteStrings } from './ribbon-color-palette'

/** The shared colour list with Docs' palette strings */
export function ColorDropdown(
  props: Omit<ComponentProps<typeof SharedColorDropdown>, 'strings' | 'paletteClassName'>,
) {
  const strings = usePaletteStrings()
  return <SharedColorDropdown {...props} strings={strings} paletteClassName="docs-color-pop" />
}
