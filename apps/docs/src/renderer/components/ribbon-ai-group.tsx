import type { ReactNode } from 'react'
import { RibbonAiButton, type RibbonCollapse } from '@genoffice/ui'
import { useI18n } from '../i18n/locale'
import { useRibbonCommand, useRunCommand } from './ribbon-command'
import type { RibbonFormatState } from './ribbon-format-state'
import { GensparkMark, IconCaret } from './icons'

/**
 * Home ▸ Genspark AI as one split button, like Paste: the glyph half opens and
 * closes the panel, the ⌄ lists the one-click AI actions (summarize, polish,
 * tidy, mind map). They need text to work on, so they stay greyed out on an
 * empty document.
 */
const MENU = 'genspark-ai'

const glyph = (body: ReactNode) => (
  <svg
    viewBox="0 0 24 24"
    width="16"
    height="16"
    fill="none"
    stroke="currentColor"
    strokeWidth="1.5"
    strokeLinecap="round"
    strokeLinejoin="round"
    aria-hidden="true"
  >
    {body}
  </svg>
)

const SPARKLE =
  'M17 14L17.2579 14.697C17.5961 15.611 17.7652 16.068 18.0986 16.4014C18.432 16.7348 18.889 16.9039 19.803 17.2421L20.5 17.5L19.803 17.7579C18.889 18.0961 18.432 18.2652 18.0986 18.5986C17.7652 18.932 17.5961 19.389 17.2579 20.303L17 21L16.7421 20.303C16.4039 19.389 16.2348 18.932 15.9014 18.5986C15.568 18.2652 15.111 18.0961 14.197 17.7579L13.5 17.5L14.197 17.2421C15.111 16.9039 15.568 16.7348 15.9014 16.4014C16.2348 16.068 16.4039 15.611 16.7421 14.697L17 14Z'

const ICON_SUMMARIZE = glyph(
  <>
    <path d="M13.88 21H12H6A1.5 1.5 0 0 1 4.5 19.5V4.5A1.5 1.5 0 0 1 6 3H18A1.5 1.5 0 0 1 19.5 4.5V9V12V13" />
    <path d="M8.00001 7H16" />
    <path d="M8.00007 10.2032H14.0001" />
    <path d="M8.00007 13.4062H12.0001" />
    <path d={SPARKLE} />
  </>,
)

const ICON_POLISH = glyph(
  <>
    <path d="M5.00012 20.7481L8.80319 20.7482L21.7482 7.80317L17.945 4L5 16.945L5.00012 20.7481Z" />
    <path d="M15.1406 6.80469L18.9438 10.6079" />
    <path d="M8 3L8.22106 3.59745C8.51094 4.38087 8.65589 4.77259 8.94166 5.05833C9.22743 5.34409 9.61914 5.48903 10.4026 5.77893L11 6L10.4026 6.22107C9.61914 6.51097 9.22743 6.65592 8.94166 6.94167C8.65589 7.22741 8.51094 7.61913 8.22106 8.40255L8 9L7.77894 8.40255C7.48906 7.61913 7.34411 7.22741 7.05834 6.94167C6.77257 6.65592 6.38086 6.51097 5.59743 6.22107L5 6L5.59743 5.77893C6.38086 5.48903 6.77257 5.34409 7.05834 5.05833C7.34411 4.77259 7.48906 4.38087 7.77894 3.59745L8 3Z" />
  </>,
)

const ICON_TIDY = glyph(
  <>
    <path d="M4 5H20" />
    <path d="M4 9H16" />
    <path d="M4 13H11" />
    <path d="M4 17H10" />
    <path d={SPARKLE} />
  </>,
)

const ICON_MIND_MAP = glyph(
  <>
    <rect x="2.5" y="9.5" width="6" height="5" rx="1.5" />
    <rect x="15.5" y="4" width="6" height="5" rx="1.5" />
    <rect x="15.5" y="15" width="6" height="5" rx="1.5" />
    <path d="M8.5 12h3.5M12 12V6.5h3.5M12 12v5.5h3.5" />
  </>,
)

/** the same entry on the tab row, while the ribbon is collapsed */
export function AiTabRowButton({ collapse }: { collapse: RibbonCollapse }) {
  const { t } = useI18n()
  const aiEntry = useRibbonCommand('toggle-ai')
  return (
    <RibbonAiButton
      state={collapse}
      open={!!aiEntry.pressed}
      tip={t(aiEntry.control.tip)}
      onToggle={aiEntry.run}
    />
  )
}

export function AiRibbonGroup({
  hasDoc,
  fs,
  dropdown,
  setDropdown,
}: {
  hasDoc: boolean
  fs: RibbonFormatState
  /** the ribbon's one open dropdown, so a press elsewhere closes this menu like the others */
  dropdown: string | null
  setDropdown: (update: (open: string | null) => string | null) => void
}) {
  const { t } = useI18n()
  const aiEntry = useRibbonCommand('toggle-ai')
  const runCommand = useRunCommand()
  const open = dropdown === MENU
  // The one-click AI actions need text to work on; grey them out on an empty document
  const docEmpty = !hasDoc || fs.docEmpty
  const items = [
    { label: t('aiSummarizeBtn'), prompt: t('aiSummarizePrompt'), icon: ICON_SUMMARIZE },
    {
      label: t('aiPolishBtn'),
      prompt: t(fs.hasSelection ? 'aiPolishSelectionPrompt' : 'aiPolishPrompt'),
      icon: ICON_POLISH,
    },
    { label: t('aiTidyBtn'), prompt: t('aiTidyPrompt'), icon: ICON_TIDY },
    { label: t('aiMindMapBtn'), prompt: t('aiMindMapPrompt'), icon: ICON_MIND_MAP },
  ]
  return (
    <div className="ribbon-group rb-ai-group">
      <div className="ribbon-group-items">
        <div className="rb-split-wrap rb-big-split rb-ai-split">
          <button
            className={`rb-big ai-entry ${aiEntry.pressed ? 'active' : ''}`}
            data-tip={t(aiEntry.control.tip)}
            onClick={aiEntry.run}
          >
            <span className="rb-big-icon">
              <GensparkMark size={26} />
            </span>
            <span>Genspark</span>
          </button>
          <button
            className={`rb-big-split-caret ${open ? 'active' : ''}`}
            aria-label="Genspark"
            aria-haspopup="menu"
            aria-expanded={open}
            onClick={() => setDropdown((v) => (v === MENU ? null : MENU))}
          >
            <IconCaret />
          </button>
          {open && (
            <div data-rb-panel="" className="spacing-menu paste-menu ai-menu" role="menu">
              {items.map((item) => (
                <button
                  key={item.label}
                  role="menuitem"
                  disabled={docEmpty}
                  onClick={() => {
                    setDropdown(() => null)
                    runCommand('ai-preset', item.prompt)
                  }}
                >
                  {item.icon}
                  {item.label}
                </button>
              ))}
            </div>
          )}
        </div>
      </div>
      <div className="ribbon-group-label">Genspark</div>
    </div>
  )
}
