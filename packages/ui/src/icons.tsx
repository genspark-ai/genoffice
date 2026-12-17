import type { ReactNode } from 'react'

export interface IconProps {
  size?: number
}

function Svg({ size = 16, children }: IconProps & { children: ReactNode }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 16 16"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.2"
      strokeLinecap="round"
      aria-hidden
    >
      {children}
    </svg>
  )
}

export function IconSend(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M2.2 8 13.8 2.6 11 13.4 7.6 9.6z" strokeLinejoin="round" />
      <path d="M7.6 9.6 13.8 2.6" />
    </Svg>
  )
}

export function IconStop(props: IconProps) {
  return (
    <Svg {...props}>
      <rect x="4" y="4" width="8" height="8" rx="1" fill="currentColor" stroke="none" />
    </Svg>
  )
}

/** The AI sparkle: one soft four-point star, filled, edge to edge on a 36 canvas. Marks an AI action
 *  wherever it starts from the document (the Ask AI entry beside a selection), in every editor.
 *  Sized from the label it stands beside, not in pixels: the star fills its box, so at 0.8em it is
 *  as tall as the capitals next to it look - a full em would tower over them. */
export function IconAiSpark({ size = '0.8em' }: { size?: number | string }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 36 36"
      fill="currentColor"
      style={{ flexShrink: 0 }}
      aria-hidden
    >
      <path d="M18 0C18.8368 2.76629e-07 19.5855 0.520875 19.876 1.30566L21.0547 4.49219L21.6152 5.99805C22.8298 9.23015 23.4371 10.5642 24.4365 11.5635C25.436 12.5628 26.77 13.1703 30.002 14.3848L31.5078 14.9453L34.6943 16.124C35.4791 16.4145 36 17.1632 36 18C36 18.8368 35.4791 19.5855 34.6943 19.876L31.5078 21.0547C27.1581 22.6642 25.5787 23.2945 24.4365 24.4365C23.4371 25.4358 22.8298 26.7699 21.6152 30.002L21.0547 31.5078L19.876 34.6943C19.5855 35.4791 18.8368 36 18 36C17.1632 36 16.4145 35.4791 16.124 34.6943L14.9453 31.5078C13.3357 27.1579 12.7056 25.5785 11.5635 24.4365C10.4213 23.2945 8.84193 22.6642 4.49219 21.0547L1.30566 19.876C0.520872 19.5855 2.76621e-07 18.8368 0 18C2.38406e-07 17.1632 0.520872 16.4145 1.30566 16.124L4.49219 14.9453L5.99805 14.3848C9.23005 13.1703 10.564 12.5628 11.5635 11.5635C12.7056 10.4215 13.3357 8.84206 14.9453 4.49219L16.124 1.30566L16.1836 1.16211C16.5081 0.45797 17.2153 2.23546e-07 18 0Z" />
    </svg>
  )
}

/** Filled return arrow (↵) on the composer's send button: the Genspark glyph, drawn on a 24 canvas. */
export function IconComposerEnter({ size = 24 }: IconProps) {
  return (
    <svg width={size} height={size} viewBox="0 0 24 24" fill="currentColor" aria-hidden>
      <path
        fillRule="evenodd"
        clipRule="evenodd"
        d="M20.0001 5C20.0001 4.44772 19.5524 4 19.0001 4C18.4478 4 18.0001 4.44772 18.0001 5V10C18.0001 11.6569 16.6569 13 15.0001 13H7.0006L8.83774 11.0593C9.21742 10.6582 9.21742 10.0079 8.83774 9.60687C8.45806 9.20579 7.84249 9.20579 7.46281 9.60687L4.30047 12.9475C3.54112 13.7496 3.54112 15.0502 4.30047 15.8523L7.46281 19.1929C7.84249 19.594 8.45806 19.594 8.83774 19.1929C9.21742 18.7919 9.21742 18.1416 8.83774 17.7405L6.24348 15H15.0001C17.7615 15 20.0001 12.7614 20.0001 10V5Z"
      />
    </svg>
  )
}

/** Filled rounded square on the composer's stop button: a 24 canvas shown at 14px. */
export function IconComposerStop({ size = 14 }: IconProps) {
  return (
    <svg width={size} height={size} viewBox="0 0 24 24" fill="currentColor" aria-hidden>
      <path d="M4.75 3A1.75 1.75 0 0 0 3 4.75v14.5c0 .966.784 1.75 1.75 1.75h14.5A1.75 1.75 0 0 0 21 19.25V4.75A1.75 1.75 0 0 0 19.25 3H4.75z" />
    </svg>
  )
}

/** pencil for the queued-message edit action */
export function IconPencil(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M9.3 3.2l3.5 3.5L6 13.5l-4 .5.5-4z" strokeLinejoin="round" />
      <path d="M8.2 4.3l3.5 3.5" />
    </Svg>
  )
}

/** trash can for the queued-message remove action */
export function IconTrash(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M3 4.5h10" />
      <path d="M6.5 4.5V3h3v1.5" />
      <path d="M4.5 4.5l.6 8.2a1 1 0 0 0 1 .8h3.8a1 1 0 0 0 1-.8l.6-8.2" strokeLinejoin="round" />
      <path d="M6.7 7v3.8M9.3 7v3.8" />
    </Svg>
  )
}

/** broom for the clear-queue action */
export function IconBroom(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M13.6 2.4L8.5 7.5" />
      <path d="M6.2 5.2l4.6 4.6" strokeLinejoin="round" />
      <path d="M7.8 8.4L4 12.2c-.8-.2-1.6-1-1.8-1.8L6 6.6z" strokeLinejoin="round" />
      <path d="M3.2 13.6c1.2.4 2.4.4 3.4-.1" />
    </Svg>
  )
}

/** chevron down for the queue strip's expand toggle */
export function IconChevronDown(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M4 6l4 4 4-4" strokeLinejoin="round" />
    </Svg>
  )
}

/** two bars: hold the queue where it is */
export function IconPause(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M6 4v8" />
      <path d="M10 4v8" />
    </Svg>
  )
}

/** triangle: let the queue run again */
export function IconPlay(props: IconProps) {
  return (
    <Svg {...props}>
      <path d="M5.5 3.5l7 4.5-7 4.5z" strokeLinejoin="round" />
    </Svg>
  )
}
