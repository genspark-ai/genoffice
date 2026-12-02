/**
 * A template (.potx) is the same package as a presentation: only the content
 * type of the main part differs, here and in what PowerPoint checks on open.
 */
import type { PackageArchive } from './zip'

export type PackageKind = 'presentation' | 'template'

const MAIN = 'application/vnd.openxmlformats-officedocument.presentationml'
const TYPES: Record<PackageKind, string> = {
  presentation: `${MAIN}.presentation.main+xml`,
  template: `${MAIN}.template.main+xml`,
}
const CT_PATH = '[Content_Types].xml'

const kindOf = (contentTypes: string): PackageKind | null =>
  contentTypes.includes(`ContentType="${TYPES.template}"`)
    ? 'template'
    : contentTypes.includes(`ContentType="${TYPES.presentation}"`)
      ? 'presentation'
      : null

export function packageKind(archive: PackageArchive): PackageKind | null {
  return kindOf(archive.readText(CT_PATH) ?? '')
}

/** [Content_Types].xml declaring the main part as `kind`; null when it is neither today */
export function contentTypesAs(contentTypes: string, kind: PackageKind): string | null {
  const from = kindOf(contentTypes)
  if (!from) return null
  return contentTypes.split(`ContentType="${TYPES[from]}"`).join(`ContentType="${TYPES[kind]}"`)
}

/** Declares the main part as a presentation or a template; false when it is neither today */
export function setPackageKind(archive: PackageArchive, kind: PackageKind): boolean {
  const next = contentTypesAs(archive.readText(CT_PATH) ?? '', kind)
  if (next === null) return false
  if (packageKind(archive) !== kind) archive.entries.set(CT_PATH, Buffer.from(next, 'utf8'))
  return true
}
