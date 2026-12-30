import type { Editor } from '@tiptap/core'
import { useI18n, type StringKey } from '../i18n/locale'
import { useRunCommand } from './ribbon-command'
import { LineSample } from './table-border-pens'
import { WordIcon } from './word-icons'

/** The underline menu, in its order: the w:u value and the name read out for its line */
const LINES: ReadonlyArray<[string, StringKey]> = [
  ['single', 'appUnderline'],
  ['double', 'ribbonTcMarkDoubleUnderline'],
  ['thick', 'appFontULThick'],
  ['dotted', 'appFontULDotted'],
  ['dash', 'appFontULDashed'],
  ['dotDash', 'ribbonPenDotDash'],
  ['dotDotDash', 'ribbonPenDotDotDash'],
  ['wave', 'appFontULWavy'],
]

const SAMPLE_WIDTH = 156
const WAVE = `M0 6${'q1.5 -3 3 0t3 0'.repeat(SAMPLE_WIDTH / 6)}`

function UnderlineSample({ line }: { line: string }) {
  if (line === 'wave')
    return (
      <svg width={SAMPLE_WIDTH} height={12} aria-hidden="true">
        <path d={WAVE} fill="none" stroke="currentColor" />
      </svg>
    )
  return (
    <LineSample
      pen={{ style: line === 'dash' ? 'dashed' : line, szEighths: 6 }}
      width={SAMPLE_WIDTH}
    />
  )
}

/** Home > Underline: each line drawn as it looks, then the underline that skips the spaces */
export function UnderlineMenu({ editor, onClose }: { editor: Editor; onClose: () => void }) {
  const { t } = useI18n()
  const runCommand = useRunCommand()
  const current = editor.isActive('underline')
    ? ((editor.getAttributes('underline').line as string | null) ?? 'single')
    : null
  const pick = (line: string) => {
    runCommand('underline-style', line)
    onClose()
  }
  return (
    <div data-rb-panel="" className="layout-menu rb-icon-menu underline-menu">
      {LINES.map(([line, label]) => (
        <button
          key={line}
          className={`underline-line${current === line ? ' active' : ''}`}
          data-line={line}
          data-tip={t(label)}
          aria-label={t(label)}
          onClick={() => pick(line)}
        >
          <UnderlineSample line={line} />
        </button>
      ))}
      <div className="rb-menu-sep" />
      <button className={current === 'words' ? 'active' : ''} onClick={() => pick('words')}>
        <WordIcon name="underlineWords" />
        {t('appScWordUnderline')}
      </button>
    </div>
  )
}
