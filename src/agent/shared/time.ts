export const secondsSince = (started: number) =>
  Math.max(1, Math.round((Date.now() - started) / 1000));
export function check(signal: AbortSignal) {
  if (signal.aborted) throw new DOMException('Stopped', 'AbortError');
}
