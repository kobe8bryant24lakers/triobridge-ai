/** The three-arch mark from public/icon.svg, drawn in the indigo ramp without its tile. */
export function Mark({ size = 16 }: { size?: number }) {
  return (
    <svg
      className="ui-mark"
      width={size}
      height={size}
      viewBox="16 13 56 56"
      aria-hidden="true"
      focusable="false"
    >
      <g fill="none" strokeLinecap="round" strokeWidth="6">
        <path d="M19 51V36a9 9 0 0 1 18 0v15" style={{ stroke: 'var(--mark-1)' }} />
        <path d="M37 51V29a9 9 0 0 1 18 0v22" style={{ stroke: 'var(--mark-2)' }} />
        <path d="M55 51V39a7 7 0 0 1 14 0" style={{ stroke: 'var(--mark-3)' }} />
        <path d="M17 61h45" strokeWidth="5" style={{ stroke: 'var(--mark-1)' }} />
      </g>
    </svg>
  );
}
