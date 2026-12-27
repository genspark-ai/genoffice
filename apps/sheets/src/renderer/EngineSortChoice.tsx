import { Radio, RadioGroup } from '@univerjs/design'
import { useState } from 'react'

/// The answers of the engine's sort question, as the engine names them.
export const EXTEND_SORT = '1'
const KEEP_SORT = '0'

/**
 * The content of the engine's sort question (sort the selection alone, or with
 * the data around it) with "extend" chosen first, as in Excel and in our own
 * Sort Warning; the engine's own content opens on "keep". Drawn with the
 * engine's controls, so the box looks like its other ones (dialogs-engine.css).
 */
export function EngineSortChoice({
  text,
  extend,
  keep,
  onChange,
}: {
  readonly text: string
  readonly extend: string
  readonly keep: string
  /// The engine's, which keeps the answer for its OK.
  readonly onChange: (answer: string) => void
}): React.JSX.Element {
  const [answer, setAnswer] = useState(EXTEND_SORT)
  return (
    // no text size of its own, unlike the engine's content: the sentence reads as in its other boxes
    <div>
      <div>{text}</div>
      <RadioGroup
        className="univer-mt-4"
        value={answer}
        direction="vertical"
        onChange={(value) => {
          setAnswer(String(value))
          onChange(String(value))
        }}
      >
        <Radio value={EXTEND_SORT}>{extend}</Radio>
        <Radio value={KEEP_SORT}>{keep}</Radio>
      </RadioGroup>
    </div>
  )
}
