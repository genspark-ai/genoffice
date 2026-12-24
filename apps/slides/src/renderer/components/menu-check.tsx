/**
 * The tick before a picked menu row: Docs' IconCheck
 * (apps/docs/src/renderer/components/icons.tsx), the same 16-unit path on
 * its 1.25px line at the menus' 16px glyph size, in place of a "✓" character
 * whose size and weight came from the font.
 */
export function MenuCheck({ size = 16 }: { size?: number }) {
  return (
    <svg
      className="rb-menu-check"
      width={size}
      height={size}
      viewBox="0 0 16 16"
      fill="none"
      stroke="currentColor"
      strokeWidth={(1.25 * 16) / size}
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      <path d="M2.8 8.6 6.2 12l7-7.5" />
    </svg>
  )
}
