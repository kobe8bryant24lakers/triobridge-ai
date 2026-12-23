/** Focus has nowhere useful to be: it fell to the page or sits on a disabled or removed control. */
export function focusIsLost(): boolean {
  const current = document.activeElement as (HTMLElement & { disabled?: boolean }) | null;
  return !current || current === document.body || !current.isConnected || Boolean(current.disabled);
}
