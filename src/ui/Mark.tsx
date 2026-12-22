import { cx } from './cx';

/** The mark's lines: three arches, then the ground they stand on. */
const LINES = [
  { d: 'M19 51V36a9 9 0 0 1 18 0v15', width: 6, colour: 'var(--mark-1)' },
  { d: 'M37 51V29a9 9 0 0 1 18 0v22', width: 6, colour: 'var(--mark-2)' },
  { d: 'M55 51V39a7 7 0 0 1 14 0', width: 6, colour: 'var(--mark-3)' },
  { d: 'M17 61h45', width: 5, colour: 'var(--mark-1)' },
];

/**
 * The three-arch mark from public/icon.svg, drawn in the indigo ramp without its tile. While
 * something is under way it draws itself, line by line, over a pale copy (controls.css).
 */
export function Mark({ size = 16, drawing = false }: { size?: number; drawing?: boolean }) {
  const lines = LINES.map(({ d, width, colour }) => (
    <path key={d} d={d} strokeWidth={width} pathLength={1} style={{ stroke: colour }} />
  ));
  return (
    <svg
      className={cx('ui-mark', drawing && 'ui-mark--drawing')}
      width={size}
      height={size}
      viewBox="16 13 56 56"
      aria-hidden="true"
      focusable="false"
    >
      {drawing && (
        <g className="ui-mark__pale" fill="none" strokeLinecap="round">
          {lines}
        </g>
      )}
      <g className="ui-mark__lines" fill="none" strokeLinecap="round">
        {lines}
      </g>
    </svg>
  );
}
