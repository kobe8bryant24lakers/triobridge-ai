import type { ReactNode } from 'react';
import type { SlideLayout } from '../presentation/types';

const heading = <path className="layout-drawing__text" d="M4.5 4.5h11" />;
const box = (x: number, width: number) => (
  <rect className="layout-drawing__box" x={x} y="8" width={width} height="8" rx="1" />
);
const block = (x: number) => (
  <rect className="layout-drawing__fill" x={x} y="8.5" width="6.4" height="7.5" rx="1" />
);
const dot = (x: number, y: number, r = 1) => (
  <circle className="layout-drawing__fill" cx={x} cy={y} r={r} />
);
const bar = (x: number, height: number) => (
  <rect className="layout-drawing__fill" x={x} y={16 - height} width="3" height={height} />
);

const DRAWINGS: Record<SlideLayout, ReactNode> = {
  cover: (
    <>
      <path
        className="layout-drawing__fill"
        d="M2 .5h9.5v19H2A1.5 1.5 0 0 1 .5 18V2A1.5 1.5 0 0 1 2 .5z"
      />
      <path className="layout-drawing__text" d="M15.5 8.5h11M15.5 12h7" />
    </>
  ),
  agenda: (
    <>
      {dot(6, 5, 1.4)}
      {dot(6, 10, 1.4)}
      {dot(6, 15, 1.4)}
      <path className="layout-drawing__text" d="M10.5 5h15M10.5 10h12M10.5 15h14" />
    </>
  ),
  section: (
    <>
      <path className="layout-drawing__accent" d="M6 7.5h5" />
      <path className="layout-drawing__text" d="M6 12h17" />
    </>
  ),
  statement: <path className="layout-drawing__accent" d="M7 8h18M10.5 12h11" />,
  bullets: (
    <>
      {heading}
      {dot(5.5, 9.5)}
      {dot(5.5, 14)}
      <path className="layout-drawing__text" d="M9 9.5h16M9 14h12" />
    </>
  ),
  twoColumn: (
    <>
      {heading}
      {box(4.5, 10.5)}
      {box(17, 10.5)}
    </>
  ),
  comparison: (
    <>
      {heading}
      {box(4.5, 6.4)}
      {block(12.8)}
      {box(21.1, 6.4)}
    </>
  ),
  metrics: (
    <>
      {heading}
      {block(4.5)}
      {block(12.8)}
      {block(21.1)}
    </>
  ),
  process: (
    <>
      {heading}
      <path className="layout-drawing__text" d="M6.5 12h19" />
      {dot(6.5, 12, 2.2)}
      {dot(16, 12, 2.2)}
      {dot(25.5, 12, 2.2)}
    </>
  ),
  chart: (
    <>
      {heading}
      {bar(6, 4)}
      {bar(12, 6.5)}
      {bar(18, 5)}
      {bar(24, 8.5)}
    </>
  ),
  image: (
    <>
      <rect className="layout-drawing__box" x="4.5" y="4.5" width="10.5" height="11" rx="1" />
      <path className="layout-drawing__accent" d="m5.5 14 3-4 2.2 2.6 1.3-1.4 2 2.8" />
      <path className="layout-drawing__text" d="M18.5 6.5h9M18.5 10h7M18.5 13.5h8" />
    </>
  ),
  table: (
    <>
      <rect className="layout-drawing__box" x="4.5" y="4.5" width="23" height="11" rx="1" />
      <path className="layout-drawing__grid" d="M4.5 8.2h23M4.5 11.8h23M12.2 4.5v11M19.8 4.5v11" />
    </>
  ),
  dashboard: (
    <>
      <rect className="layout-drawing__fill" x="4.5" y="3.5" width="6.4" height="4" rx="1" />
      <rect className="layout-drawing__fill" x="12.8" y="3.5" width="6.4" height="4" rx="1" />
      <rect className="layout-drawing__fill" x="21.1" y="3.5" width="6.4" height="4" rx="1" />
      {bar(5.5, 3)}
      {bar(10.5, 4.5)}
      {bar(15.5, 6)}
      <path className="layout-drawing__text" d="M21.1 11.5h6.4M21.1 14.5h5" />
    </>
  ),
  closing: (
    <>
      <rect className="layout-drawing__tint" x=".5" y=".5" width="31" height="19" rx="1.5" />
      <path className="layout-drawing__accent" d="M9 8.5h14M12 12h8" />
    </>
  ),
};

/** A slide layout as a small drawing, for a row that also names it. */
export function LayoutDrawing({ layout }: { layout: SlideLayout }) {
  return (
    <svg
      className="layout-drawing"
      width="32"
      height="20"
      viewBox="0 0 32 20"
      aria-hidden="true"
      focusable="false"
    >
      <rect className="layout-drawing__page" x=".5" y=".5" width="31" height="19" rx="1.5" />
      {DRAWINGS[layout]}
    </svg>
  );
}
