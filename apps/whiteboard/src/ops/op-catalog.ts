import { LIBRARY } from '../renderer/shape-library'
import { MARKER_GROUPS } from '../shared/mind-markers'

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
  {
    name: 'delete',
    fields: 'id',
    does: 'a flow through the object is rejoined around it; a topic of a mind map goes with all under it',
  },
  {
    name: 'connect',
    fields: 'from, to, label?, route?, avoid?, color?',
    does: 'connector that stays attached to both objects; avoid true leads an "elbow" or "curved" one round the objects in its way',
  },
  { name: 'disconnect', fields: 'from, to', does: 'removes the connectors between two objects' },
  { name: 'lock', fields: 'id', does: 'no moving, editing or deleting' },
  { name: 'unlock', fields: 'id', does: 'needed before changing a locked object' },
  { name: 'order', fields: 'id, to', does: 'stacking: "front", "forward", "backward", "back"' },
  {
    name: 'style',
    fields:
      'id, font?, fontSize?, bold?, italic?, underline?, align?, valign?, textColor?, stroke?, strokeWidth?, dash?, noFill?, fillOpacity?, ends?, head?, startHead?, endHead?, avoid?',
    does: 'the look, each object taking the parts it shows: font, the family its text is set in as the system names it ("Georgia", "Microsoft YaHei"), "" for the board\'s own; align "left", "center", "right"; valign "top", "middle", "bottom", where text stands in a box; stroke, a box outline color or "none"; strokeWidth 0.5 to 24, also of a line; dash "solid", "dash", "dot", "dashDot"; fillOpacity 0 to 1, how much of the fill shows; connector ends "none", "end", "both"; head "open", "triangle", "oval", "diamond", "hollowTriangle" (UML inheritance), "hollowDiamond" (UML aggregation; "diamond" is composition), "hollowOval", "bar", "cross", or an entity-relationship mark "one", "onlyOne", "many", "zeroOrOne", "oneOrMany", "zeroOrMany"; startHead and endHead set one end each to "none" or any head; avoid true or false, whether an "elbow" or "curved" connector goes round the objects in its way',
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
  {
    name: 'diagram',
    fields: 'nodes, edges?, layout?, direction?, title?, lanes?, tiers?, x?, y?',
    does: 'a whole diagram laid out by the board, so no positions are given: nodes [{id, text, shape?, lane?, tier?}] (up to 40) and edges [{from, to, label?}] between node ids; layout "layered" (a flow, the default), "tree" (a hierarchy or org chart) or "mindmap" (a mind map, its lines the branches; the edges must make one tree); direction "down" or "right"; lanes [{id, label}] make it a swimlane diagram with each node in its "lane"; tiers [{id, label}] frame the layers of an architecture with each node in its "tier"; x, y is its top-left corner, under what the page holds when left out; the node ids name the objects for later operations in the list',
    whole: true,
  },
  {
    name: 'sequence',
    fields: 'participants, messages, title?, x?, y?',
    does: 'a sequence diagram as one group: participants [{id, label, shape?}] (up to 8) in a row with a lifeline each, messages [{from, to, text?, kind?}] from top to bottom, kind "reply" (dashed) or "async" (open head)',
    whole: true,
  },
  {
    name: 'topic',
    fields: 'under, text?, id? | beside, text?, id?',
    does: 'new topic of a mind map, under a topic or right after one beside it; the map is laid out again',
  },
  {
    name: 'reparent',
    fields: 'id, under',
    does: 'hangs a topic, with all under it, from another topic of its mind map',
  },
  {
    name: 'mindmap',
    fields: 'id, structure?',
    does: 'makes the tree of objects and connectors the object is in a mind map',
  },
  {
    name: 'structure',
    fields: 'id, structure',
    does: 'lays out the mind map of the topic as "map", "right", "left", "org", "tree" (a list), "timeline" or "fishbone"',
  },
  {
    name: 'theme',
    fields: 'id, theme',
    does: 'colours the mind map of the topic: "classic", "fresh", "business", "warm", "vivid" or "mono", or colours of your own as {"center","words"?,"line","branch":[one per main branch, in turn]}',
  },
  {
    name: 'mark',
    fields: 'id, markers',
    does: "the markers before a topic's words, in place of the ones it has ([] for none), one of a group",
  },
  {
    name: 'label',
    fields: 'id, labels',
    does: 'the labels under a topic, in place of the ones it has',
  },
  {
    name: 'fold',
    fields: 'id, open?',
    does: 'collapses a topic: its subtopics are kept in it, off the page; open true brings them back',
  },
  { name: 'boundary', fields: 'id, title?', does: 'an outline around topics and all under them' },
  { name: 'summary', fields: 'id, title', does: 'a brace beside topics and all under them, named' },
  {
    name: 'relate',
    fields: 'from, to, label?',
    does: 'a relationship: a dashed line from a topic to another object, which is no branch',
  },
  {
    name: 'copy',
    fields: 'id, dx?, dy?',
    does: "copies of the objects, with the lines between them, moved by dx, dy (a little down and right when left out); the ids are the copies'",
  },
  {
    name: 'link',
    fields: 'id, to? | id, page?',
    does: 'what the objects open when clicked: a web or mail address, or a page of the board counted from 1; neither takes the link off',
  },
  {
    name: 'reshape',
    fields: 'id, shape',
    does: 'makes a shape with words another kind of shape, in place, with its words, colour and lines',
  },
  {
    name: 'pool',
    fields: 'lanes, title?, columns?, length?, x?, y?, names?',
    does: 'swimlanes: a lane for each name in "lanes", as rows (or columns: true), under a title bar when "title" is given; an object belongs to the lane it stands in; names [..] names the lanes, in order, for later operations',
  },
  {
    name: 'lane',
    fields: 'after, text?, id?',
    does: 'a new lane in a pool, after the lane named',
  },
  {
    name: 'picture',
    fields: 'src, x, y, width?, height?, id? | on, src?',
    does: 'a picture (png, jpeg, gif or webp as a data: URL), at its own size up to 400 px when no size is given; with "on", the picture in that topic of a mind map, over its words (no src takes it out)',
    whole: true,
  },
  {
    name: 'table',
    fields: 'rows, x?, y?',
    does: 'the diagram a table describes: rows of cells, the first the headings (such as ID, Text, Next, Line label, Shape, Lane); a row is an object and the column that names other rows joins them',
    whole: true,
  },
] as const

/** Operations on the pages of a board, for a list that is run over the whole board. */
export const PAGE_OP_CATALOG = [
  {
    name: 'add_page',
    fields: 'name?',
    does: 'new empty page after the current one; the operations after it work on the new page',
  },
  { name: 'rename_page', fields: 'name', does: 'names the current page' },
  {
    name: 'delete_page',
    fields: '',
    does: 'removes the current page with its objects and moves to the one after it; a board keeps one page',
  },
  {
    name: 'use_page',
    fields: 'page',
    does: 'the operations after it work on that page, counted from 1',
  },
] as const

export type PageOpName = (typeof PAGE_OP_CATALOG)[number]['name']
export const PAGE_OP_NAMES = PAGE_OP_CATALOG.map((entry) => entry.name)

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

const entryText = (entry: { name: string; fields: string; does: string }) =>
  `{"op":"${entry.name}"${entry.fields ? `, ${entry.fields}` : ''}}: ${entry.does}.`

/** The page operations as text, for a reader whose list runs over the whole board. */
export function pageOpCatalogText(): string {
  return [
    'A board has one or more pages, each its own canvas; an object id is found on its own page only.',
    ...PAGE_OP_CATALOG.map(entryText),
  ].join(' ')
}

// the marker names by group, the part of the name they share written once
const markerNames = () =>
  MARKER_GROUPS.map(
    ([group, names]) => `${group}-${names.map((name) => name.slice(group.length + 1)).join('|')}`,
  ).join(', ')

/**
 * The operations as text. `shapes` replaces the list of shape names where the reader already
 * has one; `whole` leaves in the ones that draw a whole diagram, for a reader with no other
 * way to ask for one.
 */
export function opCatalogText(shapes = ADD_SHAPES.join(', '), whole = false): string {
  return [
    ...OP_CATALOG.filter((entry) => whole || !('whole' in entry)).map(entryText),
    `"id" is one object id or an array of ids. "shape": ${shapes}.`,
    'The text of a "umlClass" or "entity" is its name, then a line "---" before each section, one member to a line.',
    `Markers: ${markerNames()}.`,
    `Colors are #rrggbb; the palette is ${Object.entries(OP_COLORS)
      .map(([name, hex]) => `${name} ${hex}`)
      .join(', ')}.`,
  ].join(' ')
}
