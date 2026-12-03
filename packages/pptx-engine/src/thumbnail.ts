/**
 * The package's preview picture: `docProps/thumbnail.jpeg` behind the root
 * thumbnail relationship, as PowerPoint writes it. The template gallery shows
 * it; Save as Template adds one to a deck that has none.
 */
import JSZip from 'jszip'
import { resolveTarget } from './zip'

const REL_TYPE = 'http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail'
const ROOT_RELS = '_rels/.rels'
const PATH = 'docProps/thumbnail.jpeg'
const MIME: Record<string, string> = {
  jpeg: 'image/jpeg',
  jpg: 'image/jpeg',
  png: 'image/png',
}

function thumbnailTarget(rootRels: string): string | null {
  for (const rel of rootRels.match(/<Relationship\b[^>]*>/g) ?? []) {
    if (!rel.includes(`Type="${REL_TYPE}"`)) continue
    const target = /\bTarget="([^"]*)"/.exec(rel)?.[1]
    if (target) return resolveTarget('', target).replace(/^\//, '')
  }
  return null
}

/** The preview picture of a pptx / potx file; null when it carries none we can show. */
export async function readPackageThumbnail(
  bytes: Uint8Array,
): Promise<{ mime: string; data: Uint8Array } | null> {
  const zip = await JSZip.loadAsync(bytes)
  const rels = await zip.file(ROOT_RELS)?.async('string')
  const target = rels ? thumbnailTarget(rels) : null
  const mime = target ? MIME[target.slice(target.lastIndexOf('.') + 1).toLowerCase()] : undefined
  const entry = target && mime ? zip.file(target) : null
  return entry && mime ? { mime, data: await entry.async('uint8array') } : null
}

/**
 * The two package parts that register a JPEG thumbnail, or null when the
 * package already has a thumbnail (it keeps its own).
 */
export function withThumbnailParts(
  contentTypes: string,
  rootRels: string,
): { path: string; contentTypes: string; rootRels: string } | null {
  if (thumbnailTarget(rootRels) !== null || !rootRels.includes('</Relationships>')) return null
  const ids = [...rootRels.matchAll(/\bId="rId(\d+)"/g)].map((m) => Number(m[1]))
  const id = `rId${Math.max(0, ...ids) + 1}`
  const declared = /<Default\b[^>]*\bExtension="jpeg"/i.test(contentTypes)
  return {
    path: PATH,
    contentTypes: declared
      ? contentTypes
      : contentTypes.replace(
          /(<Types\b[^>]*>)/,
          '$1<Default Extension="jpeg" ContentType="image/jpeg"/>',
        ),
    rootRels: rootRels.replace(
      '</Relationships>',
      `<Relationship Id="${id}" Type="${REL_TYPE}" Target="${PATH}"/></Relationships>`,
    ),
  }
}
