import { useSyncExternalStore } from 'react';

/** From this width the desktop window uses the top bar and columns. */
export const WIDE_QUERY = '(min-width: 960px)';

function wideQuery(): MediaQueryList | undefined {
  return typeof window !== 'undefined' && typeof window.matchMedia === 'function'
    ? window.matchMedia(WIDE_QUERY)
    : undefined;
}

function subscribe(onChange: () => void): () => void {
  const query = wideQuery();
  query?.addEventListener('change', onChange);
  return () => query?.removeEventListener('change', onChange);
}

/** True in the desktop layout. Without matchMedia (jsdom) the narrow pane is assumed. */
export function useWideLayout(): boolean {
  return useSyncExternalStore(
    subscribe,
    () => wideQuery()?.matches ?? false,
    () => false,
  );
}
