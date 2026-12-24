/**
 * The ⌄ of a drop-down or split button: Docs' IconCaret (same 24-grid path and
 * line); the ribbon stylesheet redraws it as Word's 6 x 4 caret in the darker
 * caret ink, so a caret outside the band keeps this one.
 */
export const RbCaret = () => (
  <svg className="rb-caret" width="10" height="10" viewBox="0 0 24 24" fill="none" aria-hidden>
    <path
      d="M5.5 9.25 12 15.75l6.5-6.5"
      stroke="currentColor"
      strokeWidth="2.6"
      strokeLinecap="round"
      strokeLinejoin="round"
    />
  </svg>
)
