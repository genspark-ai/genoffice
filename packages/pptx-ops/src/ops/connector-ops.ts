/**
 * Reroute Connectors: move each attached end of a connector to the connection
 * site of its shape that makes the connector shortest. The sites are the ones
 * the shape's geometry declares. With `group` the connector is a member of that
 * group: sites are compared, and its frame written, in the space it sits in.
 */
import {
  findGroupMember,
  groupMemberXml,
  isConnectorXml,
  rerouteConnector,
  type GroupElement,
  type Slide,
  type SlideElement,
} from '@genoffice/pptx-engine'
import {
  GuidedError,
  register,
  resolveElement,
  resolveGroup,
  resolveGroupChildId,
  resolveSlide,
  type Op,
  type OpContext,
  type OpRecord,
} from './registry'

const NAME = 'rerouteConnectors'

function resolveConnector(
  ctx: OpContext,
  op: Op,
): { slide: Slide; el: SlideElement; groups: GroupElement[]; xml: string } {
  if (!op.group) {
    const { slide, el } = resolveElement(ctx, op)
    return { slide, el, groups: [], xml: el.anchor.originalXml }
  }
  const { index, slide } = resolveSlide(ctx, op)
  const groupId = resolveGroup(op, index, slide.elements)
  const ref = String(op.target?.el ?? '')
  const found = findGroupMember(slide, groupId, resolveGroupChildId(slide, groupId, ref))
  if (!found) throw new GuidedError(`op "${NAME}": group "${groupId}" has no member "${ref}".`)
  const el = found.chain.at(-1)!
  const groups = [found.grp, ...found.chain.slice(0, -1)] as GroupElement[]
  return { slide, el, groups, xml: groupMemberXml(found.grp, found.chain) ?? '' }
}

register({
  name: NAME,
  validate(op, ctx) {
    const { el, xml } = resolveConnector(ctx, op)
    if (!isConnectorXml(xml)) {
      throw new GuidedError(`op "${NAME}": element "${el.id}" is not a connector.`)
    }
  },
  apply(op, ctx): OpRecord {
    const { slide, el, groups } = resolveConnector(ctx, op)
    const r = rerouteConnector(slide, el, groups)
    if (!r) {
      throw new GuidedError(
        `op "${NAME}": connector "${el.id}" is not connected to any shape — attach an end with setConnectorEndpoints (start/end) or create it with addConnector.`,
      )
    }
    const { before, changed, ...after } = r
    return changed
      ? { op, before, after: { ...after, changed } }
      : { op, after: { ...after, changed } }
  },
})
