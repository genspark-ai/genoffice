import { useRef, useState, type ReactNode } from 'react'
import { useDismissablePopover } from '@genoffice/ui'
import { GensparkMark } from '../ai/AiPanel'
import { RbCaret } from './caret'

/**
 * Home ▸ Genspark AI as one split button, as on the Docs ribbon:
 * the glyph half opens and closes the AI panel, the ⌄ lists the one-click AI
 * actions this tab had as their own big buttons. Same commands, now in one
 * place.
 */
export interface AiSplitItem {
  label: string
  icon: ReactNode
  run: () => void
  disabled?: boolean
}

export function AiSplit({
  open: panelOpen,
  tip,
  onToggle,
  items,
}: {
  /** the AI panel is open */
  open: boolean
  tip: string
  onToggle: () => void
  items: AiSplitItem[]
}) {
  const [menu, setMenu] = useState(false)
  const wrapRef = useRef<HTMLDivElement>(null)
  useDismissablePopover(menu, () => setMenu(false), {
    inside: () => [wrapRef.current],
    escape: true,
  })
  return (
    <div className="ribbon-group rb-ai-group">
      <div className="ribbon-group-items">
        <div ref={wrapRef} className="rb-drop-wrap rb-split-wrap rb-big-split rb-ai-split">
          <button
            className={`rb-big ai-entry${panelOpen ? ' active' : ''}`}
            data-tip={tip}
            // inside the menu's own wrapper, where a click does not dismiss
            // the menu: close it here, or it stays open over the panel
            onClick={() => {
              setMenu(false)
              onToggle()
            }}
          >
            <span className="rb-big-icon">
              <GensparkMark size={26} />
            </span>
            <span>Genspark</span>
          </button>
          <button
            className={`rb-big-split-caret${menu ? ' active' : ''}`}
            aria-label="Genspark"
            aria-haspopup="menu"
            aria-expanded={menu}
            onClick={() => setMenu((v) => !v)}
          >
            <RbCaret />
          </button>
          {menu && (
            <div className="rb-drop layout-menu rb-icon-menu" role="menu">
              {items.map((item) => (
                <button
                  key={item.label}
                  role="menuitem"
                  disabled={item.disabled}
                  onClick={() => {
                    setMenu(false)
                    item.run()
                  }}
                >
                  <span className="rb-menu-glyph ai-feature-icon" aria-hidden="true">
                    {item.icon}
                  </span>
                  {item.label}
                </button>
              ))}
            </div>
          )}
        </div>
      </div>
    </div>
  )
}
