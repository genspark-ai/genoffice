/** Signed-out avatar: a person outline, shared by the Home account button and the Settings nav. */
export function PersonIcon({ className, size = 16 }: { className?: string; size?: number }) {
  return (
    <svg
      className={className}
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      aria-hidden="true"
    >
      <path
        d="M15.4 6.4C15.4 8.27776 13.8777 9.8 12 9.8C10.1222 9.8 8.59998 8.27776 8.59998 6.4C8.59998 4.52223 10.1222 3 12 3C13.8777 3 15.4 4.52223 15.4 6.4Z"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d="M19.65 20C19.65 15.775 16.2249 12.35 12 12.35C7.77501 12.35 4.34998 15.775 4.34998 20"
        stroke="currentColor"
        strokeWidth="1.5"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}
