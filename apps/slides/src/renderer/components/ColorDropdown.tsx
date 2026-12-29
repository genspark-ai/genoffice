import type { ComponentProps } from 'react'
import { ColorDropdown as SharedColorDropdown } from '@genoffice/ui'
import { useI18n } from '../i18n/locale'

/** The shared colour list with Slides' palette strings */
export function ColorDropdown(
  props: Omit<ComponentProps<typeof SharedColorDropdown>, 'strings' | 'paletteClassName'>,
) {
  const { t } = useI18n()
  return (
    <SharedColorDropdown
      {...props}
      strings={{
        themeColors: t('ribbonThemeColorsSection'),
        standardColors: t('ribbonStandardColors'),
        moreColors: t('ribbonMoreColors'),
      }}
    />
  )
}
