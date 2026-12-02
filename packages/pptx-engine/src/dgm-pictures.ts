/**
 * Pictures in a diagram of this app's picture layouts. A picture is where PowerPoint keeps
 * it: the fill of the presentation point of the shape it goes in, in the data part, and the
 * fill of that shape in the cached drawing, each part naming the image through a
 * relationship of its own. PowerPoint keeps such a fill only when the data part holds the
 * whole presentation of the diagram, so a diagram with a picture is written with one.
 */
import {
  isPictureLayout,
  pictureLayoutPresTree,
  type PictureLayoutKey,
  type PresNode,
} from './dgm-layouts-pics'
import { readDgmDataTree, type DgmDataNode, type DgmLayoutKey } from './dgm-model'
import { attrOf, joinData, splitData } from './dgm-nodes'
import { dgmDocId, readDgmPictures, R_NS } from './dgm-picture-fill'
import { escapeXmlAttr } from './xml-utils'
import { relsPathFor, resolveTarget, type PackageArchive } from './zip'

export { dgmDocId, pictureFillXml, pictureRelId, readDgmPictures, R_NS } from './dgm-picture-fill'

/** The point a layout's picture place is for: the item's, or the document's for the one place */
export const pictureKeyOf = (
  layout: DgmLayoutKey,
  dataXml: string,
  path: readonly number[] | undefined,
): string | undefined => {
  if (!isPictureLayout(layout)) return undefined
  if (layout === 'radialList') return path ? undefined : dgmDocId(dataXml)
  return path?.length === 1 ? readDgmDataTree(dataXml)[path[0]!]?.modelId : undefined
}

const newId = (): string => `{${globalThis.crypto.randomUUID().toUpperCase()}}`

function presXml(
  root: PresNode,
  layoutId: string,
  pictures: ReadonlyMap<string, string>,
): { pts: string[]; cxns: string[] } {
  const counts = new Map<string, number>()
  const count = (n: PresNode): void => {
    if (n.label) counts.set(n.label, (counts.get(n.label) ?? 0) + 1)
    n.children?.forEach(count)
  }
  count(root)
  const seen = new Map<string, number>()
  const shown = new Map<string, number>()
  const pts: string[] = []
  const cxns: string[] = []
  const cxn = (type: string, src: string, dest: string, srcOrd: number, destOrd: number): void => {
    cxns.push(
      `<dgm:cxn modelId="${newId()}" type="${type}" srcId="${escapeXmlAttr(src)}" destId="${dest}" ` +
        `srcOrd="${srcOrd}" destOrd="${destOrd}" presId="${escapeXmlAttr(layoutId)}"/>`,
    )
  }
  const walk = (n: PresNode): string => {
    const id = newId()
    const at = n.label ? (seen.get(n.label) ?? 0) : 0
    if (n.label) seen.set(n.label, at + 1)
    const style = n.label
      ? ` presStyleLbl="${n.label}" presStyleIdx="${at}" presStyleCnt="${counts.get(n.label)}"`
      : ' presStyleCnt="0"'
    const fill = n.photo ? pictures.get(n.of) : undefined
    pts.push(
      `<dgm:pt modelId="${id}" type="pres"><dgm:prSet presAssocID="${escapeXmlAttr(n.of)}" presName="${n.name}"${style}` +
        (n.vars ? `><dgm:presLayoutVars>${n.vars}</dgm:presLayoutVars></dgm:prSet>` : '/>') +
        `${fill ? `<dgm:spPr>${fill}</dgm:spPr>` : '<dgm:spPr/>'}</dgm:pt>`,
    )
    n.shows?.forEach((point, i) => {
      const ord = shown.get(point) ?? 0
      shown.set(point, ord + 1)
      cxn('presOf', point, id, ord, i)
    })
    n.children?.forEach((child, i) => cxn('presParOf', id, walk(child), i, 0))
    return id
  }
  walk(root)
  return { pts, cxns }
}

const PRES_CXN = new Set(['presOf', 'presParOf'])

/** The data part without the presentation of its points */
function withoutPresentation(dataXml: string): string {
  const d = splitData(dataXml)
  if (!d || !d.pts.some((p) => p.type === 'pres')) return dataXml
  return joinData(
    d,
    d.pts.filter((p) => p.type !== 'pres').map((p) => p.xml),
    d.cxns.filter((c) => !PRES_CXN.has(c.type ?? '')).map((c) => c.xml),
  )
}

/**
 * The data part with `pictures` in their places under `layout`: the presentation of its
 * points written whole, as PowerPoint makes it, each picture on the point of the shape it
 * goes in. Pictures of points that are gone, or that the layout has no place for, are left
 * out; with none left the part has no presentation of ours.
 */
export function withDgmPictures(
  dataXml: string,
  layout: DgmLayoutKey,
  pictures: ReadonlyMap<string, string>,
): string {
  // a presentation that held a picture is one written here: without its pictures it goes
  const had = readDgmPictures(dataXml).size > 0 || pictures.size > 0
  if (!isPictureLayout(layout)) return had ? withoutPresentation(dataXml) : dataXml
  const d = splitData(dataXml)
  const doc = d?.pts.find((p) => p.type === 'doc')
  if (!d || !doc) return dataXml
  const tree = readDgmDataTree(dataXml)
  const root = pictureLayoutPresTree(layout as PictureLayoutKey, tree, doc.id)
  const places = new Set<string>()
  const find = (n: PresNode): void => {
    if (n.photo) places.add(n.of)
    n.children?.forEach(find)
  }
  find(root)
  // A picture of the diagram's one place and an item's are one picture to the user: between a
  // layout with one place and a layout with a place an item, it goes with the first item.
  const moved = new Map(pictures)
  const first = tree[0]?.modelId
  if (first && places.has(doc.id) && !moved.has(doc.id) && moved.has(first))
    moved.set(doc.id, moved.get(first)!)
  if (first && !places.has(doc.id) && moved.has(doc.id) && !moved.has(first))
    moved.set(first, moved.get(doc.id)!)
  const kept = new Map([...moved].filter(([point]) => places.has(point)))
  if (!kept.size) return had ? withoutPresentation(dataXml) : dataXml
  const layoutId = attrOf(/<dgm:prSet\b([^>]*)/.exec(doc.xml)?.[1] ?? '', 'loTypeId') ?? ''
  const bare = splitData(withoutPresentation(dataXml))!
  const pres = presXml(root, layoutId, kept)
  return joinData(
    bare,
    [...bare.pts.map((p) => p.xml), ...pres.pts],
    [...bare.cxns.map((c) => c.xml), ...pres.cxns],
  )
}

/** Every item of a tree, with the items under it */
export const eachDgmNode = (tree: readonly DgmDataNode[]): DgmDataNode[] =>
  tree.flatMap((n) => [n, ...eachDgmNode(n.children ?? [])])

const IMAGE_REL = `${R_NS}/image`
const RELS_HEAD =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'

/**
 * The relationships the pictures of a data part need, on both parts that show them: the
 * drawing names each image under the id the data part names it by, and neither part keeps
 * an image relationship no picture uses.
 */
export function syncDgmPictureRels(
  archive: PackageArchive,
  dataPath: string,
  drawingPath: string | undefined,
): void {
  const dataRels = relsPathFor(dataPath)
  const had = archive.readRels(dataPath)
  // every image the data part names: on a presentation point, or on a node's own shape
  const used = new Set(
    [...(archive.readText(dataPath) ?? '').matchAll(/\br:embed="([^"]+)"/g)].map((m) => m[1]),
  )
  const images = [...had.values()].filter((r) => r.type === IMAGE_REL && used.has(r.id))
  const xml = images
    .map(
      (r) => `<Relationship Id="${r.id}" Type="${IMAGE_REL}" Target="${escapeXmlAttr(r.target)}"/>`,
    )
    .join('')
  const others = [...had.values()].filter((r) => r.type !== IMAGE_REL)
  if (archive.entries.has(dataRels)) {
    if (!images.length && !others.length) archive.entries.delete(dataRels)
    else if ([...had.values()].some((r) => r.type === IMAGE_REL && !used.has(r.id))) {
      let rels = archive.readText(dataRels)!
      for (const r of had.values())
        if (r.type === IMAGE_REL && !used.has(r.id))
          rels = rels.replace(
            new RegExp(
              `<Relationship\\b[^>]*\\bId\\s*=\\s*(["'])${r.id}\\1[^>]*>(?:</Relationship>)?`,
            ),
            '',
          )
      archive.entries.set(dataRels, Buffer.from(rels, 'utf8'))
    }
  }
  const drawingRels = drawingPath ? relsPathFor(drawingPath) : undefined
  if (drawingRels) {
    if (images.length)
      archive.entries.set(drawingRels, Buffer.from(`${RELS_HEAD}${xml}</Relationships>`, 'utf8'))
    else archive.entries.delete(drawingRels)
  }
  // an image no part names any more leaves the package with its last relationship
  for (const r of had.values()) {
    if (r.type !== IMAGE_REL || used.has(r.id) || r.targetMode === 'External') continue
    const media = resolveTarget(dataPath, r.target)
    const file = media.split('/').pop()!
    const named = [...archive.entries.keys()].some(
      (path) => path.endsWith('.rels') && (archive.readText(path) ?? '').includes(`/${file}"`),
    )
    if (!named) archive.entries.delete(media)
  }
}
