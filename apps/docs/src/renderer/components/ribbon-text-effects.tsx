import { TEXT_FX_PRESETS, textFxDecls } from '../editor/text-fx'
import { useI18n, type StringKey } from '../i18n/locale'
import { WordIcon, type WordIconName } from './word-icons'
import { IconCaret } from './icons'
import { useRibbonCommand, useRunCommand } from './ribbon-command'
import { styleOf } from './TextEffectsDialog'
import type { TextPaneSection } from './TextFormatPane'

/** Word's items under the looks, each to its own part of the pane */
const PARTS: ReadonlyArray<{ section: TextPaneSection; label: StringKey; icon: WordIconName }> = [
  { section: 'outline', label: 'ribbonTfxTextOutline', icon: 'fxOutline' },
  { section: 'shadow', label: 'ribbonPbShadow', icon: 'fxShadow' },
  { section: 'reflection', label: 'ribbonTfxReflection', icon: 'fxReflection' },
  { section: 'glow', label: 'ribbonTfxGlow', icon: 'fxGlow' },
]

/** Home > Text Effects: the ready-made looks, and the ways into the format pane */
export function RbTextEffects({
  open,
  onToggle,
  onClose,
}: {
  open: boolean
  onToggle: () => void
  onClose: () => void
}) {
  const { t } = useI18n()
  const command = useRibbonCommand('text-effects-pane')
  const runCommand = useRunCommand()
  const tip = t(command.control.tip)
  const pick = (id: 'text-effects-preset' | 'text-effects-pane', payload?: string) => {
    runCommand(id, payload)
    onClose()
  }
  return (
    <div className="rb-split-wrap">
      <button
        className="rb-icon"
        disabled={command.disabled}
        data-tip={tip}
        aria-label={tip}
        // command-exempt: opens this control's own gallery
        onClick={onToggle}
      >
        <WordIcon name="textEffects" />
        <span className="rb-caret-inline">
          <IconCaret />
        </span>
      </button>
      {open && (
        <div data-rb-panel="" className="spacing-menu text-fx-gallery">
          {TEXT_FX_PRESETS.map((item, index) => (
            <button
              key={item.id}
              className="text-fx-tile"
              data-preset={item.id}
              aria-label={`${t('ribbonColPresets')} ${index + 1}`}
              onClick={() => pick('text-effects-preset', item.id)}
            >
              {/* a document colour, not chrome */}
              <span style={{ ...styleOf(textFxDecls(item.fx)), color: `#${item.color}` }}>A</span>
            </button>
          ))}
          {PARTS.map(({ section, label, icon }) => (
            <button
              key={section}
              className="text-fx-more"
              data-part={section}
              onClick={() => pick('text-effects-pane', section)}
            >
              <WordIcon name={icon} />
              {t(label)}…
            </button>
          ))}
          <button className="text-fx-more all" onClick={() => pick('text-effects-pane')}>
            <WordIcon name="textEffects" />
            {t('ribbonTextEffects')}…
          </button>
        </div>
      )}
    </div>
  )
}
