import { expect, it } from 'vitest'
// first on purpose: through convert.ts this import used to run extensions.ts before the mark existed
import { DocRedaction } from '../src/renderer/editor/redaction'
import { editorExtensions } from '../src/renderer/editor/extensions'

it('the redaction mark loads ahead of the extension list that holds it', () => {
  expect(editorExtensions.map((extension) => extension.name)).toContain(DocRedaction.name)
})
