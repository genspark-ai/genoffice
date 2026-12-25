import React from 'react'
import { AiComposer } from './AiComposer'

export function GensparkPanel({
  title,
  actions,
  leading,
  className,
  children,
  ...props
}: Omit<React.ComponentProps<'aside'>, 'title'> & {
  title: string
  actions?: React.ReactNode
  leading?: React.ReactNode
}) {
  return (
    <aside {...props} className={`ai-panel${className ? ` ${className}` : ''}`}>
      {leading}
      <div className="ai-panel-header">
        <span className="ai-panel-title">
          <GensparkMark size={22} />
          {title}
        </span>
        <div className="ai-panel-header-actions">{actions}</div>
      </div>
      {children}
    </aside>
  )
}

export function GensparkChat(props: Omit<React.ComponentProps<'div'>, 'className'>) {
  return <div {...props} className="ai-chat" />
}

export function GensparkEmptyState({
  title,
  body,
  prompts,
}: {
  title: string
  body: React.ReactNode
  prompts: readonly { label: string; onSelect(): void }[]
}) {
  return (
    <div className="ai-chat-empty">
      <div className="ai-chat-empty-title">{title}</div>
      <div className="ai-chat-empty-body">{body}</div>
      <div className="ai-starter-list">
        {prompts.map(({ label, onSelect }) => (
          <button key={label} type="button" className="ai-starter" onClick={onSelect}>
            {label}
          </button>
        ))}
      </div>
    </div>
  )
}

export function GensparkComposer(
  props: Omit<
    React.ComponentProps<typeof AiComposer>,
    'iconOnly' | 'sendIconEnabled' | 'sendIconDisabled' | 'stopIcon'
  >,
) {
  return <AiComposer {...props} iconOnly />
}

export function GensparkLoginButton(
  props: Omit<React.ComponentProps<'button'>, 'className' | 'type'>,
) {
  return <button {...props} type="button" className="ai-login-btn" />
}

export function GensparkRetryIcon() {
  return (
    // 17px: the round glyph then draws level with the 18px copy glyph beside it; stroke 1.58
    // on the 24 canvas paints 1.12px, that glyph's line weight at 18px
    <svg
      style={{ width: 17, height: 17 }}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.58"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      <path d="M3.68881 9.85339C4.1791 8.0054 5.28205 6.30704 6.9459 5.09101C10.8046 2.27085 16.2188 3.11279 19.0389 6.97147C19.7242 7.90904 20.1932 8.93842 20.4553 10.0001" />
      <path d="M2.00452 8.46411L2.87229 10.7059C2.96814 10.9535 3.24658 11.0765 3.4942 10.9807L5.73594 10.1129" />
      <path d="M20.3308 14.4908C19.8405 16.3388 18.7376 18.0372 17.0738 19.2532C13.215 22.0734 7.80083 21.2314 4.98071 17.3728C4.22167 16.3342 3.72792 15.183 3.48686 13.9999" />
      <path d="M22.0151 15.8801L21.1474 13.6384C21.0515 13.3908 20.7731 13.2677 20.5255 13.3636L18.2837 14.2314" />
    </svg>
  )
}

export function GensparkMark({ size = 30 }: { size?: number }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="0 0 130 130.025"
      fill="none"
      xmlns="http://www.w3.org/2000/svg"
      aria-hidden
    >
      <path
        d="M105.115 0H24.6428C11.0443 0 0 11.0686 0 24.6915V105.334C0 118.981 11.0199 130.025 24.6428 130.025H105.115C118.714 130.025 129.758 118.957 129.758 105.334V24.6915C129.758 11.0443 118.714 0 105.115 0ZM71.5201 35.2735C85.5078 33.1571 86.7729 31.9164 88.865 17.88C88.938 17.4421 89.3028 17.1259 89.7407 17.1259C90.1786 17.1259 90.5435 17.4421 90.6164 17.88C92.7328 31.8921 93.9735 33.1571 107.961 35.2735C108.399 35.3465 108.715 35.7114 108.715 36.1493C108.715 36.5871 108.399 36.952 107.961 37.025C93.9249 39.1414 92.7085 40.4064 90.5677 54.6131C90.5191 54.9537 90.2516 55.197 89.911 55.197C89.5704 55.197 89.3028 54.9537 89.2542 54.6131C87.1134 40.4064 85.5565 39.1658 71.4958 37.025C71.0579 36.952 70.7417 36.5871 70.7417 36.1493C70.7417 35.7114 71.0579 35.3465 71.4958 35.2735H71.5201ZM101.758 78.5261C101.758 78.8181 101.563 79.037 101.271 79.0856C92.3193 80.4236 91.5652 81.2264 90.2029 90.2759C90.1786 90.4948 89.9839 90.6408 89.7893 90.6408C89.5703 90.6408 89.4001 90.4948 89.3758 90.2759C88.0135 81.2507 87.0161 80.4479 78.0883 79.0856C77.7964 79.037 77.6017 78.7937 77.6017 78.5261C77.6017 78.2342 77.7964 78.0153 78.0883 77.9666C86.9918 76.6287 87.7703 75.8259 89.1326 66.898C89.1812 66.6061 89.4244 66.4115 89.692 66.4115C89.9839 66.4115 90.2028 66.6061 90.2515 66.898C91.5894 75.8259 92.3923 76.6043 101.296 77.9666C101.588 78.0153 101.782 78.2585 101.782 78.5261H101.758ZM16.5178 54.8077C16.5178 54.1023 17.0286 53.4941 17.7341 53.3968C40.1388 50.0154 42.1093 47.9963 45.4907 25.5672C45.588 24.8861 46.1961 24.3509 46.9016 24.3509C47.6071 24.3509 48.191 24.8617 48.3126 25.5672C51.694 47.9963 53.6887 50.0154 76.0691 53.3968C76.7503 53.4941 77.2855 54.1023 77.2855 54.8077C77.2855 55.5132 76.7746 56.1214 76.0691 56.2187C53.5914 59.6244 51.6696 61.6192 48.2639 84.3645C48.1909 84.8754 47.7287 85.2889 47.2179 85.2889C46.707 85.2889 46.2448 84.8997 46.1718 84.3645C42.7418 61.6435 40.2604 59.6244 17.7584 56.2187C17.0772 56.1214 16.542 55.5132 16.542 54.8077H16.5178ZM112.097 109.591C112.097 111.416 110.613 112.9 108.813 112.9H21.2614C19.4369 112.9 17.9774 111.416 17.9774 109.591V102.658C17.9774 100.834 19.4612 99.3497 21.2614 99.3497H108.813C110.637 99.3497 112.097 100.834 112.097 102.658V109.591Z"
        fill="currentColor"
      />
    </svg>
  )
}

/** The design-supplied collapse glyph (24 grid, 1.5 line). The view box trims 2 units of
 *  its empty margin, so at 15px it draws 13px wide on a 1.13px line, level with the
 *  New chat glyph beside it. */
export function IconSidebarCollapse({ size = 20 }: { size?: number }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="2 2 20 20"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.5"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden
    >
      <path d="M5.33333 4H18.6667C19.403 4 20 4.59695 20 5.33333V18.6667C20 19.403 19.403 20 18.6667 20H5.33333C4.59695 20 4 19.403 4 18.6667V5.33333C4 4.59695 4.59695 4 5.33333 4Z" />
      <path d="M9.33337 4V20" />
      <path d="M15.5556 10.2222L13.7778 11.9999L15.5556 13.7777" />
    </svg>
  )
}

/** The design-supplied New conversation glyph, trimmed to the same view box as the
 *  collapse glyph beside it: 16 units = 12px at 15px, on the same 1.13px line */
export function IconNewChat({ size = 20 }: { size?: number }) {
  return (
    <svg
      width={size}
      height={size}
      viewBox="2 2 20 20"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.49992"
      aria-hidden
    >
      <path
        d="M10.0005 4.00085H8.00064C5.79162 4.00085 4.00085 5.79162 4.00085 8.00064V15.0003C4.00085 17.7616 6.23931 20 9.00059 20H16.0002C18.2092 20 20 18.2092 20 16.0003V14.0004"
        strokeLinecap="round"
      />
      <path d="M14.5933 12.558C13.4516 13.6997 11.9946 14.4741 10.4095 14.7816L10.154 14.8312C9.55116 14.9482 9.02129 14.4183 9.13827 13.8154L9.18784 13.5599C9.4954 11.9748 10.2698 10.5179 11.4115 9.37614L15.5469 5.24076C16.4255 4.36213 17.8501 4.36213 18.7287 5.24076C19.6073 6.11939 19.6073 7.54394 18.7287 8.42257L14.5933 12.558Z" />
    </svg>
  )
}
