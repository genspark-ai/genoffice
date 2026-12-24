/**
 * The ribbon's inline gallery, in the frame of Docs' style gallery
 * (packages/ui/RIBBON-SPEC.md ▸ Control shapes ▸ Gallery): one white hairline
 * frame holding a row of cards, with the full gallery's ⌄ always in view at its
 * end. Design ▸ Themes, Transitions ▸ Transition to This Slide and Animations ▸
 * Entrance / Emphasis / Exit use it.
 *
 * The cards are the caller's (each keeps its own button and data-* hooks);
 * the frame shows `visible` of them, and the card the caller marks `pinned`
 * (the current pick) slides into the row when it changes.
 */
import { useEffect, useState, type ReactNode } from 'react'
import { RbCaret } from './ribbon-shared'

export function GalleryFrame({
  cards,
  visible,
  least,
  pinned = -1,
  moreLabel,
  moreOpen,
  moreDisabled,
  onMore,
  onMoreMouseDown,
  menu,
  className,
  moreData,
}: {
  cards: ReactNode[]
  /** how many cards the row shows where the band has room */
  visible: number
  /** the fewest worth showing: with less room the group folds into its button */
  least: number
  /** index of the card in force: the row pages to it when it changes */
  pinned?: number
  moreLabel: string
  moreOpen: boolean
  moreDisabled?: boolean
  onMore: () => void
  onMoreMouseDown?: (e: React.MouseEvent<HTMLButtonElement>) => void
  /** the full gallery, rendered under the frame while open */
  menu?: ReactNode
  className?: string
  /** data-* hooks on the ⌄ (the e2e suites find it by them) */
  moreData?: Record<string, string>
}) {
  const page = Math.max(1, visible)
  const [start, setStart] = useState(0)
  const max = Math.max(0, cards.length - page)
  // the current pick pages into view, and a shrinking list never leaves the row empty
  useEffect(() => {
    if (pinned >= 0) setStart((s) => (pinned < s || pinned >= s + page ? Math.min(max, pinned) : s))
  }, [pinned, page, max])
  const at = Math.min(start, max)
  return (
    <div className={`rb-gallery${className ? ` ${className}` : ''}`}>
      <div className="rb-gallery-frame">
        <div className="rb-gallery-cards" data-fit-gallery={least}>
          {cards.slice(at, at + page)}
        </div>
        <button
          className={`rb-gallery-tab${moreOpen ? ' active' : ''}`}
          disabled={moreDisabled}
          aria-label={moreLabel}
          aria-haspopup="menu"
          aria-expanded={moreOpen}
          data-tip={moreLabel}
          {...moreData}
          onMouseDown={onMoreMouseDown}
          onClick={onMore}
        >
          <RbCaret />
        </button>
      </div>
      {menu}
    </div>
  )
}
