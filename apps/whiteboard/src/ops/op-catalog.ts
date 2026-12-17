import { LIBRARY } from '../renderer/shape-library'

/** One entry per operation: the prompt and command help are generated from this list. */
export const OP_CATALOG = [
  {
    name: 'add',
    fields: 'shape, x, y, width?, height?, text?, color?, id?',
    does: 'new object with its top-left corner at x, y; "id" names it for later operations in the list',
  },
  {
    name: 'update',
    fields: 'id, text?, color?, route?',
    does: 'text (a connector label), color, connector route "straight", "elbow" or "curved"',
  },
  {
    name: 'move',
    fields: 'id, x, y | id, dx, dy',
    does: 'to a top-left corner or by an offset; attached connectors follow and are not moved themselves',
  },
  { name: 'resize', fields: 'id, width, height', does: 'not for connectors, pen strokes, lanes' },
  {
    name: 'rotate',
    fields: 'id, angle | id, by',
    does: 'degrees clockwise: each object to an angle about its middle, or the objects together by one; not for frames, lanes, attached connectors',
  },
  { name: 'delete', fields: 'id', does: 'a flow through the object is rejoined around it' },
  {
    name: 'connect',
    fields: 'from, to, label?, route?, color?',
    does: 'connector that stays attached to both objects',
  },
  { name: 'disconnect', fields: 'from, to', does: 'removes the connectors between two objects' },
  { name: 'lock', fields: 'id', does: 'no moving, editing or deleting' },
  { name: 'unlock', fields: 'id', does: 'needed before changing a locked object' },
  { name: 'order', fields: 'id, to', does: 'stacking: "front", "forward", "backward", "back"' },
  {
    name: 'style',
    fields:
      'id, fontSize?, bold?, italic?, align?, textColor?, stroke?, strokeWidth?, dash?, noFill?, fillOpacity?, ends?, head?',
    does: 'the look, each object taking the parts it shows: align "left", "center", "right"; stroke, a box outline color or "none"; strokeWidth 0.5 to 24, also of a line; dash "solid", "dash", "dot", "dashDot"; fillOpacity 0 to 1, how much of the fill shows; connector ends "none", "end", "both"; head "open", "triangle", "oval", "diamond"',
  },
  {
    name: 'align',
    fields: 'id, edge',
    does: 'two or more objects on one "left", "center", "right", "top", "middle" or "bottom"',
  },
  {
    name: 'distribute',
    fields: 'id, axis',
    does: 'equal gaps between three or more objects, "horizontal" or "vertical"',
  },
  { name: 'group', fields: 'id', does: 'two or more objects select and move as one' },
  { name: 'ungroup', fields: 'id', does: 'dissolves the groups the objects are in' },
  {
    name: 'layout',
    fields: 'id?, direction?',
    does: 'tidies the connected diagram the objects are in, or every one, "down" or "right"',
  },
] as const

export type OpName = (typeof OP_CATALOG)[number]['name']
export const OP_NAMES = OP_CATALOG.map((entry) => entry.name) as [OpName, ...OpName[]]

export const ADD_SHAPES = [
  ...new Set(['note', 'text', 'frame', 'comment', ...Object.keys(LIBRARY)]),
]

export const OP_COLORS = {
  yellow: '#fef08a',
  pink: '#fecdd3',
  blue: '#bfdbfe',
  green: '#bbf7d0',
  purple: '#e9d5ff',
  white: '#ffffff',
  ink: '#253247',
  accent: '#0869d6',
  red: '#ef4444',
} as const

/** The operations as text. `shapes` replaces the list of shape names where the reader already has one. */
export function opCatalogText(shapes = ADD_SHAPES.join(', ')): string {
  return [
    ...OP_CATALOG.map((entry) => `{"op":"${entry.name}", ${entry.fields}}: ${entry.does}.`),
    `"id" is one object id or an array of ids. "shape": ${shapes}.`,
    `Colors are #rrggbb; the palette is ${Object.entries(OP_COLORS)
      .map(([name, hex]) => `${name} ${hex}`)
      .join(', ')}.`,
  ].join(' ')
}
