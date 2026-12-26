import { ColorDropdown } from '@genoffice/ui'

import { useI18n } from './i18n/locale'

/// The shared colour list for dialogs, in the #rrggbb form the Sheets commands
/// use. The ribbon and the chart panes keep ./ColorDropdown.
export function DialogColorDropdown({
  label,
  value,
  auto,
  disabled,
  onPick,
}: {
  readonly label: string
  /// #rrggbb; '' shows the `auto` words
  readonly value: string
  /// names the state without a colour and offers it in the palette
  readonly auto?: string
  readonly disabled?: boolean
  readonly onPick: (hex: string | null) => void
}): React.JSX.Element {
  const { t } = useI18n()
  return (
    <ColorDropdown
      value={value ? value.replace('#', '').toUpperCase() : null}
      autoLabel={auto}
      ariaLabel={label}
      disabled={disabled}
      strings={{
        themeColors: t('appThemeColors'),
        standardColors: t('appStandardColors'),
        moreColors: t('appMoreColors'),
      }}
      onPick={(hex) => onPick(hex ? `#${hex.toLowerCase()}` : null)}
    />
  )
}
