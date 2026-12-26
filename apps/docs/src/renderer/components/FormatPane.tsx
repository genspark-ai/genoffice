import type { ComponentProps } from 'react'
import { NodeSelection } from '@tiptap/pm/state'
import type { ThemeColors } from '@genoffice/docx-engine'
import { getActiveSubEditor } from '../editor/active-editor'
import { PictureFormatPane } from './PictureFormatPane'
import { TextFormatPane } from './TextFormatPane'

/**
 * Word's format pane: open, it turns to what is selected. A picture has Format
 * Picture, text and a caret in text Format Text Effects; another object has
 * nothing here yet, and the pane says what to select.
 */
export function FormatPane({
  theme,
  ...picture
}: ComponentProps<typeof PictureFormatPane> & { theme: ThemeColors | null | undefined }) {
  const { editor, fs, hfPicture, onCommand, onClose } = picture
  const target = getActiveSubEditor() ?? editor
  // text with a picture among it is text
  const onText = !hfPicture && !(target.state.selection instanceof NodeSelection)
  if (onText)
    return (
      <TextFormatPane
        editor={editor}
        editable={fs.editable}
        theme={theme}
        onCommand={onCommand}
        onClose={onClose}
      />
    )
  return <PictureFormatPane {...picture} />
}
