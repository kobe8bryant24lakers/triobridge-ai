import { createContext, useContext, useEffect, useRef, type HTMLAttributes } from 'react';
import { createPortal } from 'react-dom';
import { cx } from '../../ui/cx';
import { revealOpened, shownSlide } from '../../ui/reveal';

/** Where open tools show, when not under their row: a deck's right column on desktop. */
export const SheetSlot = createContext<HTMLElement | null>(null);

/** An open tool's settings, under the tools or in their slot: it comes into view as it opens. */
export function ToolSheet({ className, ...rest }: HTMLAttributes<HTMLDivElement>) {
  const slot = useContext(SheetSlot);
  const sheet = useRef<HTMLDivElement>(null);
  useEffect(() => revealOpened(sheet.current, shownSlide(sheet.current)), []);
  const content = <div ref={sheet} className={cx('theme-sheet', className)} {...rest} />;
  return slot ? createPortal(content, slot) : content;
}
