/**
 * Story bar's writing-font picker: the bundled faces, the writing faces the
 * machine has, and a free-text field for any installed family. The choice is
 * a view preference — the document's own fonts stay untouched. The open state
 * lives in the app so the story view's Escape guard closes the picker before
 * it would leave the view. The panel renders through a portal: the bar's
 * transform would otherwise trap position: fixed (a transformed ancestor is
 * the containing block), clipping the backdrop to the bar and pushing the
 * panel off the window edge.
 */
import { useEffect, useLayoutEffect, useRef, useState } from 'react'
import { createPortal } from 'react-dom'
import { t } from '../i18n/locale'
import { STORY_FACE_CHOICES, sanitizeFaceName } from '../story-font'
import { useSystemFontFamilies } from '../system-fonts'

export function StoryFontPicker({
  value,
  open,
  onOpenChange,
  onChange,
}: {
  value: string
  open: boolean
  onOpenChange: (open: boolean) => void
  onChange: (family: string) => void
}) {
  const btnRef = useRef<HTMLButtonElement>(null)
  const popRef = useRef<HTMLDivElement>(null)
  const inputRef = useRef<HTMLInputElement>(null)
  const [draft, setDraft] = useState('')
  const [pos, setPos] = useState<{ left: number; bottom: number } | null>(null)
  const { families, load } = useSystemFontFamilies()

  useEffect(() => {
    if (open) {
      // reopen from scratch: the free-text field ready for a name the list
      // does not carry
      setDraft('')
      inputRef.current?.focus()
    }
  }, [open])

  // the panel anchors itself above the bar from the button's own box, clamped
  // inside the window; measured in a layout effect, so it never paints at the
  // unpositioned spot
  useLayoutEffect(() => {
    if (!open) {
      setPos(null)
      return
    }
    load()
    const btn = btnRef.current
    const pop = popRef.current
    if (!btn || !pop) return
    const b = btn.getBoundingClientRect()
    const p = pop.getBoundingClientRect()
    const left = Math.min(
      Math.max(8, b.left + b.width / 2 - p.width / 2),
      window.innerWidth - p.width - 8,
    )
    setPos({ left: Math.max(8, left), bottom: window.innerHeight - b.top + 8 })
  }, [open, load])

  const current =
    value === ''
      ? t('storyFontAuto')
      : (STORY_FACE_CHOICES.find((c) => c.family === value)?.family ?? value)

  const pick = (family: string): void => {
    onChange(family)
    onOpenChange(false)
  }

  return (
    <>
      <button
        ref={btnRef}
        type="button"
        className="story-bar-btn"
        aria-haspopup="true"
        aria-expanded={open}
        onClick={() => onOpenChange(!open)}
      >
        {value === '' ? t('storyBarFont') : `Aa ${current}`}
      </button>
      {open &&
        createPortal(
          <>
            <div className="story-font-backdrop" onMouseDown={() => onOpenChange(false)} />
            <div
              ref={popRef}
              className="story-font-pop"
              role="menu"
              style={pos ? { left: pos.left, bottom: pos.bottom } : undefined}
            >
              <button
                type="button"
                role="menuitem"
                className="story-font-item"
                onClick={() => pick('')}
              >
                <span className="story-font-face">{t('storyFontAuto')}</span>
                <span className="story-font-hint">{t('storyFontAutoHint')}</span>
              </button>
              {STORY_FACE_CHOICES.map((choice) => (
                <button
                  key={choice.family}
                  type="button"
                  role="menuitem"
                  className={`story-font-item${value === choice.family ? ' on' : ''}`}
                  onClick={() => pick(choice.family)}
                >
                  <span className="story-font-face">{choice.family}</span>
                  {choice.bundled ? (
                    <span className="story-font-bundled">{t('storyFontBundled')}</span>
                  ) : (
                    // the enumerated families answer "the machine has it":
                    // document.fonts.check only reports loading state, it says
                    // yes for families the system lacks
                    <span
                      className={`story-font-dot${families.includes(choice.family) ? ' has' : ''}`}
                    />
                  )}
                </button>
              ))}
              <div className="story-font-any">
                <input
                  ref={inputRef}
                  value={draft}
                  placeholder={t('storyFontPlaceholder')}
                  spellCheck={false}
                  onChange={(e) => setDraft(e.target.value)}
                  onKeyDown={(e) => {
                    if (e.key === 'Enter' && sanitizeFaceName(draft)) {
                      pick(sanitizeFaceName(draft))
                    }
                  }}
                />
                <button
                  type="button"
                  className="story-bar-btn"
                  disabled={!sanitizeFaceName(draft)}
                  onClick={() => {
                    if (sanitizeFaceName(draft)) pick(sanitizeFaceName(draft))
                  }}
                >
                  {t('storyFontUse')}
                </button>
              </div>
            </div>
          </>,
          document.body,
        )}
    </>
  )
}
