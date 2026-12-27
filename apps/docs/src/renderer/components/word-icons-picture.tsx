import type { Glyph } from '@genoffice/ui/word-glyph'

/**
 * Picture Format tab glyphs: our own drawings on the shared 32-unit grid (see
 * word-icons.tsx for the grid and colour classes). The Arrange group beside
 * them keeps its glyphs in word-icons-layout.tsx.
 */
export const PICTURE_GLYPHS = {
  // Graphics Fill: the Shading button's tipped bucket at large-button size, a
  // blue drop leaving its lip, over the colour bar
  pictureFill: {
    box: 32,
    body: (accent) => (
      <>
        <path d="M8.5 11V5.5a3.5 3.5 0 0 1 7 0V9" />
        <path className="wd-f-paper" d="M12.5 5.5l9 9-9 9-9-9z" />
        <path className="wd-f-blue wd-s-blue" d="M21.5 14.5c3.5 1 6 3.5 6 6.3a2.5 2.5 0 0 1-5 0z" />
        <rect
          x="3"
          y="26"
          width="26"
          height="4"
          style={{ fill: accent ?? 'var(--wd-ico-bar)', stroke: 'none' }}
        />
      </>
    ),
  },
  // Remove Background: the subject stays, the picture around it is only a
  // dashed outline
  pictureRemoveBg: {
    box: 32,
    body: () => (
      <>
        <rect style={{ strokeDasharray: '2.5 2.5' }} x="3.5" y="3.5" width="25" height="25" />
        <circle className="wd-f-blue-light wd-s-blue" cx="16" cy="11.5" r="4" />
        <path
          className="wd-f-blue-light wd-s-blue"
          d="M8.5 25.5V24a5.5 5.5 0 0 1 5.5-5.5h4a5.5 5.5 0 0 1 5.5 5.5v1.5z"
        />
      </>
    ),
  },
  // Replace Picture: the Insert tab's picture with two blue arrows chasing
  // each other round its lower-right corner; the picture stops short of them
  pictureReplace: {
    box: 32,
    body: () => (
      <>
        <rect className="wd-f-paper" x="2.5" y="3.5" width="26" height="21" />
        <path
          className="wd-f-blue-light"
          style={{ stroke: 'none' }}
          d="M2.5 24.5v-5l7-7 7 7 4-4 8 8v1z"
        />
        <path className="wd-s-blue-fill" d="M2.5 19.5l7-7 7 7 4-4 8 8" />
        <circle className="wd-f-orange-mark" cx="21.5" cy="9" r="2.5" style={{ stroke: 'none' }} />
        <rect x="2.5" y="3.5" width="26" height="21" />
      </>
    ),
    knock: () => <circle cx="23" cy="22.5" r="8" />,
    badge: () => (
      <path
        className="wd-s-blue"
        d="M18.2 20.7a5.2 5.2 0 0 1 9.8.3M28 17.5V21h-3.5M27.8 24.3a5.2 5.2 0 0 1-9.8-.3M18 27.5V24h3.5"
      />
    ),
  },
} satisfies Record<string, Glyph>
