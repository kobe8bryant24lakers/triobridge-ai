import { useEffect } from 'react';

/**
 * Marks a row that scrolls sideways with data-fade="start", "end" or "both" while it hides
 * content past that edge, so its CSS can fade the edge as a sign that there is more. The
 * attribute goes when everything fits.
 */
export function useEdgeFade(element: HTMLElement | null, active: boolean): void {
  useEffect(() => {
    if (!element || !active || typeof ResizeObserver === 'undefined') return;
    const update = () => {
      const start = element.scrollLeft > 1;
      const end = element.scrollLeft + element.clientWidth < element.scrollWidth - 1;
      const fade = start && end ? 'both' : start ? 'start' : end ? 'end' : '';
      if (fade) element.dataset.fade = fade;
      else delete element.dataset.fade;
    };
    const resize = new ResizeObserver(update);
    const observe = () => {
      resize.observe(element);
      // The workbench renders its tabs into the row; their size changes with task and language.
      for (const child of element.children) resize.observe(child);
    };
    const mutation = new MutationObserver(() => {
      observe();
      update();
    });
    observe();
    update();
    mutation.observe(element, { childList: true, subtree: true, characterData: true });
    element.addEventListener('scroll', update, { passive: true });
    return () => {
      resize.disconnect();
      mutation.disconnect();
      element.removeEventListener('scroll', update);
      delete element.dataset.fade;
    };
  }, [element, active]);
}
