import { useEffect, useRef, type RefObject } from 'react';

/**
 * Scrolls down so that `part`, which has just opened, shows as much as fits above what is
 * pinned over the bottom of the window: a card's footer, or a page's bar. The top of `keep`
 * stays in view, such as the slide the part changes; once that has scrolled away, or without
 * it, the part's own top does.
 */
export function revealOpened(part: Element | null, keep: Element | null = null) {
  if (!part) return;
  // A card's own footer, or the page's bar: a plan folded inside either has buttons too.
  const pinned =
    part.closest('.result-area')?.querySelector(':scope > .action-footer') ??
    [...(part.closest('.ppt-flow')?.querySelectorAll('.ppt-insert-bar') ?? [])].find(
      (bar) => !bar.closest('details'),
    );
  const limit = pinned?.getBoundingClientRect().top ?? window.innerHeight;
  const header = document.querySelector('.app-header')?.getBoundingClientRect().bottom ?? 0;
  const top = part.getBoundingClientRect().top;
  const kept = keep?.getBoundingClientRect().top ?? top;
  const hidden = part.getBoundingClientRect().bottom + 8 - limit;
  const by = Math.min(hidden, (kept >= header ? kept : top) - header - 8);
  // At once, as the thread's other scrolls are: WebKit drops a smooth one if the part resizes.
  if (by > 0) window.scrollBy({ top: by });
}

/** The slide a card shows, for a part of that card. */
export const shownSlide = (part: Element | null) =>
  part?.closest('.deck-card')?.querySelector('.deck-preview') ?? null;

/**
 * Brings what `ref` holds into view each time `open` turns true, but not as it first shows.
 * With `slide`, the slide its card shows stays in view too, for a part that changes it.
 */
export function useRevealOpened(ref: RefObject<Element | null>, open: boolean, slide = true) {
  const was = useRef(open);
  useEffect(() => {
    if (open && !was.current) revealOpened(ref.current, slide ? shownSlide(ref.current) : null);
    was.current = open;
  }, [open, ref, slide]);
}
