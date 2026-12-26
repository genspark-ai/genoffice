/**
 * The inline objects of a run beyond text, tables and pictures: characters
 * Hangul overlays (hp:compose) or annotates (hp:dutmal) have a counterpart in
 * Word; the rest is named here for the `dropped` report, so that nothing in a
 * run or a control goes missing without a word.
 */

import { generateRubyXml, type Run } from '../../docx-engine/src/index'
import { attr, children, descendants, firstChild, nodeName, textOf, type XNode } from './xml'

/** run children without a counterpart, by the name they are reported under */
const UNSUPPORTED_OBJECTS: Record<string, string> = {
  'hp:equation': 'equations',
  'hp:ole': 'ole-objects',
  'hp:textart': 'shapes',
  'hp:chart': 'charts',
  'hp:video': 'videos',
  'hp:btn': 'form-controls',
  'hp:radioBtn': 'form-controls',
  'hp:checkBtn': 'form-controls',
  'hp:comboBox': 'form-controls',
  'hp:listBox': 'form-controls',
  'hp:edit': 'form-controls',
  'hp:scrollBar': 'form-controls',
}

export const unsupportedObject = (name: string): string =>
  UNSUPPORTED_OBJECTS[name] ?? 'unsupported-objects'

/** the enclosures Word's own field offers; Hangul's other shapes have no field */
const ENCLOSURE: Record<string, string> = {
  SHAPE_CIRCLE: '○',
  SHAPE_RECTANGLE: '□',
  SHAPE_TRIANGLE: '△',
  SHAPE_RHOMBUS: '◇',
}

/** what an inline object adds to a run in the format around it */
interface InlineObject {
  run: Pick<Run, 'text' | 'eqLayout' | 'ruby'>
  /** reported when the text is kept but not the way Hangul draws it */
  changed?: string
}

/**
 * hp:compose, characters drawn over each other in one place: up to two characters inside a circle, square, triangle or
 * diamond are Word's Enclose Characters; anything else keeps its characters
 * side by side.
 */
function composedCharacters(node: XNode): InlineObject | null {
  const text = attr(node, 'composeText') ?? ''
  if (!text) return null
  const enclosure = ENCLOSURE[attr(node, 'circleType') ?? '']
  // the field's own syntax characters cannot stand inside it
  if (enclosure && /^[^\s,()\\]{1,2}$/u.test(text)) {
    return { run: { text, eqLayout: { kind: 'enclose', a: enclosure, b: text, style: 'shrink' } } }
  }
  return { run: { text }, changed: 'overlaid-characters' }
}

/** hp:dutmal, a small note set over or under a word: Word's phonetic guide, which only sits above */
function annotatedText(node: XNode, sizeHalfPoints: number | undefined): InlineObject | null {
  const part = (name: string): string => {
    const found = firstChild(node, name)
    return found
      ? children(found)
          .map((child) => textOf(child) ?? '')
          .join('')
      : ''
  }
  const text = part('hp:mainText')
  const rt = part('hp:subText')
  if (!text) return rt ? { run: { text: rt }, changed: 'annotations-moved' } : null
  if (!rt) return { run: { text } }
  return {
    run: { text, ruby: { rt, xml: generateRubyXml(text, rt, sizeHalfPoints ?? 20, 'ko-KR') } },
    ...(attr(node, 'posType') === 'BOTTOM' ? { changed: 'annotations-moved' } : {}),
  }
}

/** hp:compose or hp:dutmal as a run; null when it holds no text */
export const inlineObject = (
  node: XNode,
  sizeHalfPoints: number | undefined,
): InlineObject | null =>
  nodeName(node) === 'hp:compose' ? composedCharacters(node) : annotatedText(node, sizeHalfPoints)

/** the literal text of every hp:t below a node */
export function plainText(node: XNode): string {
  return descendants(node, 'hp:t')
    .flatMap((t) => children(t).map((child) => textOf(child) ?? ''))
    .join('')
}

/** the report name of a control that is not converted; null when it holds no text of its own */
export function unsupportedControl(name: string, node: XNode): string | null {
  if (!plainText(node).trim()) return null
  if (name === 'hp:hiddenComment') return 'hidden-comments'
  if (name === 'hp:fieldBegin' && attr(node, 'type') === 'MEMO') return 'memos'
  return 'unsupported-controls'
}
