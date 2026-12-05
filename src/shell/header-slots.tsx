import type { ReactNode } from 'react';
import { createPortal } from 'react-dom';

/** The header's two slots on the work page, and whether the wide layout is in use. */
export interface HeaderSlots {
  wide: boolean;
  start: HTMLElement | null;
  end: HTMLElement | null;
}

/**
 * Renders a page's header controls into the app header.
 * - `undefined`: the component is rendered without the shell (unit tests), so render inline.
 * - `null`: the page is hidden, so render nothing.
 * - slots: portal into the slot once its element exists.
 */
export function HeaderPortal({
  slots,
  slot,
  children,
}: {
  slots: HeaderSlots | null | undefined;
  slot: 'start' | 'end';
  children: ReactNode;
}): ReactNode {
  if (slots === undefined) return children;
  const target = slots?.[slot];
  return target ? createPortal(children, target) : null;
}
