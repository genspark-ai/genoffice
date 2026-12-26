import {
  builtInQuickStyleInfos,
  type StyleInfo,
  type ThemeColors,
  type ThemeFonts,
} from '@genoffice/docx-engine'

/** Word's quick styles read once per theme */
let cached: {
  colors: ThemeColors | null
  fonts: ThemeFonts | null
  infos: Promise<Map<string, StyleInfo>>
} | null = null

export function loadBuiltInQuickStyleInfos(
  colors: ThemeColors | null,
  fonts: ThemeFonts | null,
): Promise<Map<string, StyleInfo>> {
  if (!cached || cached.colors !== colors || cached.fonts !== fonts)
    cached = { colors, fonts, infos: builtInQuickStyleInfos(colors, fonts) }
  return cached.infos
}
