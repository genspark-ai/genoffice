/**
 * Layout of an Organization Chart's SmartArt Design tab: how the items under one item are
 * set. PowerPoint keeps the choice as the `hierBranch` variable on the item's own
 * presentation point.
 */
import type { DgmDataNode } from './dgm-model'

const PT_RE = /<dgm:pt\b([^>]*?)(?:\/>|>[\s\S]*?<\/dgm:pt>)/g
const attrOf = (attrs: string, name: string): string | undefined =>
  new RegExp(`\\s${name}="([^"]*)"`).exec(attrs)?.[1]

export const DGM_BRANCH_CHOICES = ['standard', 'both', 'leftHanging', 'rightHanging'] as const
export type DgmBranchChoice = (typeof DGM_BRANCH_CHOICES)[number]

const WRITTEN: Record<DgmBranchChoice, string> = {
  standard: '<dgm:hierBranch/>',
  both: '<dgm:hierBranch val="hang"/>',
  leftHanging: '<dgm:hierBranch val="l"/>',
  rightHanging: '<dgm:hierBranch val="r"/>',
}

const BRANCH = /<dgm:hierBranch\b[^>]*?(?:\/>|>\s*<\/dgm:hierBranch\s*>)/

const newModelId = (): string => `{${globalThis.crypto.randomUUID().toUpperCase()}}`

/** The node of a definition that lays one item out with what is under it, by the item's kind */
function branchNodeName(layoutXml: string, kind: 'top' | 'item' | 'asst'): string {
  // PowerPoint's Organization Chart names them by kind; this app's has one for all
  if (layoutXml.includes('<dgm:layoutNode name="hierRoot1"'))
    return { top: 'hierRoot1', item: 'hierRoot2', asst: 'hierRoot3' }[kind]
  return 'branch'
}

/**
 * The data part with the choice on the item's presentation point. A point that states the
 * variable keeps all else it says; an item with no such point gets one, named after the
 * definition's node for it and presenting the item. Null when nothing changes.
 */
export function setDgmHierBranch(
  dataXml: string,
  nodeId: string,
  choice: DgmBranchChoice,
  at: { layoutXml: string; layoutId: string; kind: 'top' | 'item' | 'asst' },
  newId: () => string = newModelId,
): string | null {
  const written = WRITTEN[choice]
  const of = `presAssocID="${nodeId}"`
  let own: string | undefined
  let named: string | undefined
  const name = `presName="${branchNodeName(at.layoutXml, at.kind)}"`
  for (const m of dataXml.matchAll(PT_RE)) {
    if (attrOf(m[1]!, 'type') !== 'pres' || !m[0].includes(of)) continue
    if (BRANCH.test(m[0])) own ??= m[0]
    else if (m[0].includes(name)) named ??= m[0]
  }
  if (own) {
    const next = own.replace(BRANCH, () => written)
    return next === own ? null : dataXml.replace(own, () => next)
  }
  if (named) {
    const vars = /<dgm:presLayoutVars\s*\/>/.test(named)
      ? named.replace(
          /<dgm:presLayoutVars\s*\/>/,
          () => `<dgm:presLayoutVars>${written}</dgm:presLayoutVars>`,
        )
      : /<dgm:presLayoutVars\s*>/.test(named)
        ? named.replace(/<dgm:presLayoutVars\s*>/, (open) => `${open}${written}`)
        : named.replace(
            /<dgm:prSet\b([^>]*?)(\/?)>/,
            (_m, attrs: string, closed: string) =>
              `<dgm:prSet${attrs}><dgm:presLayoutVars>${written}</dgm:presLayoutVars>${closed ? '</dgm:prSet>' : ''}`,
          )
    return dataXml.replace(named, () => vars)
  }
  if (!dataXml.includes('</dgm:ptLst>')) return null
  const presId = newId()
  const pt =
    `<dgm:pt modelId="${presId}" type="pres"><dgm:prSet ${of} ${name} presStyleCnt="0">` +
    `<dgm:presLayoutVars>${written}</dgm:presLayoutVars></dgm:prSet><dgm:spPr/></dgm:pt>`
  const cxn =
    `<dgm:cxn modelId="${newId()}" type="presOf" srcId="${nodeId}" destId="${presId}" srcOrd="0" destOrd="0" ` +
    `presId="${at.layoutId}"/>`
  const withPt = dataXml.replace('</dgm:ptLst>', () => `${pt}</dgm:ptLst>`)
  return /<dgm:cxnLst\s*\/>/.test(withPt)
    ? withPt.replace(/<dgm:cxnLst\s*\/>/, () => `<dgm:cxnLst>${cxn}</dgm:cxnLst>`)
    : withPt.replace('</dgm:cxnLst>', () => `${cxn}</dgm:cxnLst>`)
}

const OFFICE_CHART =
  /\bloTypeId="urn:microsoft\.com\/office\/officeart\/2005\/8\/layout\/orgChart1(?:#\d+)?"/

export const isOfficeChart = (dataXml: string): boolean => OFFICE_CHART.test(dataXml)

/**
 * The items as PowerPoint's own Organization Chart definition sets them where an item
 * chooses nothing: under an item that is not at the top, items with nothing under them hang
 * at the right. This app's definition sets a row everywhere, so its trees are left alone.
 */
export function withOfficeChartBranches(
  dataXml: string,
  tree: readonly DgmDataNode[],
): readonly DgmDataNode[] {
  if (!OFFICE_CHART.test(dataXml)) return tree
  const set = (node: DgmDataNode, top: boolean): DgmDataNode => {
    const children = node.children?.map((c) => set(c, false))
    const hangs =
      !top && !node.hierBranch && !!children?.length && children.every((c) => !c.children?.length)
    return {
      ...node,
      ...(hangs ? { hierBranch: 'r' as const } : {}),
      ...(children ? { children } : {}),
    }
  }
  return tree.map((node) => set(node, true))
}
