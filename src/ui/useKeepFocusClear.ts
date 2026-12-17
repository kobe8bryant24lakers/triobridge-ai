import { useEffect, type RefObject } from 'react';

/** The element `element` scrolls with: its nearest scrolling ancestor, or the page. */
function scrollerOf(element: Element): Element {
  for (let node = element.parentElement; node; node = node.parentElement) {
    const { overflowY } = getComputedStyle(node);
    if ((overflowY === 'auto' || overflowY === 'scroll') && node.scrollHeight > node.clientHeight)
      return node;
  }
  return document.scrollingElement ?? document.documentElement;
}

/**
 * Keeps a focused element clear of `bar`, a bar pinned to the bottom of what scrolls: a
 * result's insert bar, or the request box under the conversation. A browser won't scroll to
 * a field it already counts as visible, even when the bar covers it (for a text field it
 * only brings the caret into view), so once its own focus scrolling is done, the field is
 * moved up by what the bar covers. It never moves past the room it keeps above it (its
 * scroll-margin-top, which clears the header), so a card focused as it comes into view
 * stays at its title. What scrolls is the container the bar sticks to, not one the field
 * sits in, such as the filmstrip. Only focus within the bar's parent counts, outside the bar.
 */
export function useKeepFocusClear(bar: RefObject<HTMLElement | null>) {
  useEffect(() => {
    const area = bar.current?.parentElement;
    if (!area) return;
    function keepClear(event: FocusEvent) {
      const field = event.target;
      if (!(field instanceof Element) || bar.current?.contains(field)) return;
      // Menus already sit above the bar. Scrolling on focus can move a menu item
      // out from under the pointer between mouse down and mouse up.
      if (field.closest('[role="menu"]')) return;
      requestAnimationFrame(() => {
        if (!bar.current || document.activeElement !== field) return;
        const box = field.getBoundingClientRect();
        const covered = box.bottom - bar.current.getBoundingClientRect().top;
        if (covered <= 0) return;
        const scroller = scrollerOf(bar.current);
        const page =
          scroller === document.scrollingElement || scroller === document.documentElement;
        const top = page ? 0 : scroller.getBoundingClientRect().top;
        const room = box.top - top - (parseFloat(getComputedStyle(field).scrollMarginTop) || 0);
        const by = Math.min(covered + 8, room);
        if (by > 0) scroller.scrollBy?.({ top: by });
      });
    }
    area.addEventListener('focusin', keepClear);
    return () => area.removeEventListener('focusin', keepClear);
  }, [bar]);
}
