import type { ComponentProps } from 'react'
import { RibbonGroup } from '@genoffice/ui/ribbon-group'
import { RIBBON_GROUP_LABELS, type RibbonGroupName } from '@genoffice/ui/ribbon-group-labels'
import { useI18n } from '../i18n/locale'

/** a band group; `name` is its fold button's caption and its key in ribbon-fit.ts */
export function PdfGroup({
  name,
  ...rest
}: { name: RibbonGroupName | 'ai' } & Omit<ComponentProps<typeof RibbonGroup>, 'id' | 'label'>) {
  const { lang } = useI18n()
  return (
    <RibbonGroup
      id={name}
      label={name === 'ai' ? 'AI' : RIBBON_GROUP_LABELS[lang][name]}
      {...rest}
    />
  )
}
