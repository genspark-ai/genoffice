/** Line icons of the Ask AI menu, one per quick action. */
const PATHS = {
  polish: 'M3 13l.6-2.6 6.9-6.9 2 2-6.9 6.9L3 13zM9.2 4.8l2 2M12.6 10v3M11.1 11.5h3',
  shorten: 'M3 4h10M3 8h7M3 12h4',
  expand: 'M3 4h4M3 8h7M3 12h10',
  grammar: 'M2.5 10.5L5.5 3l3 7.5M3.5 8h4M8.5 12l1.8 1.8 3.7-4',
  image: 'M2.5 3.5h11v9h-11zM2.5 11l3-3 2.5 2.5 2-2 3.5 3M10.5 6h.01',
  regenerate: 'M13 8a5 5 0 1 1-1.5-3.6L13 5.8M13 2.8v3h-3',
  caption: 'M3 2.5h10v7H3zM4.5 13h7',
  chart: 'M3 13h10M4.5 10.5v-3M8 10.5v-7M11.5 10.5v-5',
  title: 'M3.5 4.5v-1.5h9v1.5M8 3v10M6.5 13h3',
  table: 'M2.5 3.5h11v9h-11zM2.5 6.5h11M2.5 9.5h11M7 3.5v9',
  queue: 'M3 4h10M3 8h5M3 12h5M11.5 8.5v5M9 11h5',
  explain: 'M6 12.5h4M6.8 14.3h2.4M5.8 10.5C4.6 9.6 4 8.4 4 7a4 4 0 0 1 8 0c0 1.4-.6 2.6-1.8 3.5z',
  translate:
    'M2.5 4h6M5.5 2.5V4M7.5 4c-.5 2.2-2.2 4-4.5 5M4 6c.7 1.3 1.9 2.4 3.5 3M8.5 13.5L11 7.5l2.5 6M9.3 11.7h3.4',
  summarize: 'M6 4h7M6 8h7M6 12h7M3 4h.01M3 8h.01M3 12h.01',
  rewrite: 'M3 13l.6-2.6 6.9-6.9 2 2-6.9 6.9L3 13zM9.2 4.8l2 2M9 13.5h4.5',
  verify: 'M8 2.5a5.5 5.5 0 1 0 0 11 5.5 5.5 0 0 0 0-11zM5.5 8.2l1.8 1.8 3.2-3.6',
  cutout:
    'M2.5 5V2.5H5M11 2.5h2.5V5M13.5 11v2.5H11M5 13.5H2.5V11M8 4.8a1.6 1.6 0 1 0 0 3.2 1.6 1.6 0 0 0 0-3.2zM5 11.5c.3-1.4 1.4-2.2 3-2.2s2.7.8 3 2.2',
  recolor:
    'M8 2.5c2.4 2.7 3.8 4.7 3.8 6.6a3.8 3.8 0 0 1-7.6 0C4.2 7.2 5.6 5.2 8 2.5zM6.2 9.4A1.9 1.9 0 0 0 8 11.2',
  unify: 'M2.5 2.5H7V7H2.5zM9 2.5h4.5V7H9zM2.5 9H7v4.5H2.5zM9 9h4.5v4.5H9z',
  fixCode: 'M5 4L1.8 8 5 12M11 4l3.2 4-3.2 4M9 4.5l-2 7',
  comment: 'M3 3h10v7.5H7.5L5 13v-2.5H3zM5.5 5.8h5M5.5 8h3',
  split: 'M3 3v9h3M3 7.5h3M3 3h10M8.5 7.5H13M8.5 12H13',
  prioritize: 'M4.5 3v10M2.5 11l2 2 2-2M9 4h5M9 8h3.5M9 12h2',
} as const

export type AiAskIconName = keyof typeof PATHS

export function AiAskIcon({ name }: { name: AiAskIconName }) {
  return (
    <svg
      viewBox="0 0 16 16"
      width={16}
      height={16}
      fill="none"
      stroke="currentColor"
      strokeWidth="1.2"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      <path d={PATHS[name]} />
    </svg>
  )
}
