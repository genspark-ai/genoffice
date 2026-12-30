/**
 * Every extension the suite opens, by the app family that takes it. The open
 * route, the open dialog, launch arguments, drops, the folder tree and the
 * sidebar filters all derive from this table, so a format is added once.
 */
export const OPENABLE_FAMILIES = {
  docx: ['docx', 'doc', 'dot', 'odt', 'ott', 'hwpx', 'hwp'],
  xlsx: ['xlsx', 'xlsm', 'xls', 'csv', 'tsv', 'ods', 'ots'],
  pptx: ['pptx', 'ppt', 'odp', 'otp'],
  pdf: ['pdf'],
  md: ['md', 'markdown', 'txt', 'json'],
  html: ['html', 'htm'],
  whiteboard: ['board', 'whiteboard', 'vsdx', 'vsdm', 'xmind', 'mm', 'opml'],
} as const satisfies Record<string, readonly string[]>

export type OpenableFamily = keyof typeof OPENABLE_FAMILIES

export const OPENABLE_EXTENSIONS: readonly string[] = Object.values(OPENABLE_FAMILIES).flat()

/** Recognized formats nothing opens: they get an explanation instead of silence. */
export const KNOWN_UNSUPPORTED_EXTENSIONS: readonly string[] = [
  'rtf',
  'pps',
  'xlsb',
  'pages',
  'key',
  'numbers',
  'vsd',
]

export function extensionPattern(extensions: readonly string[]): RegExp {
  return new RegExp(`\\.(${extensions.join('|')})$`, 'i')
}
