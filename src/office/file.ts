import type { OpenFile } from '../core/types';

/**
 * The file this pane is in: what it is called and where it is. Office tells its address, and none
 * for one that was never saved. Nothing in it is read for that.
 */
export function openFile(): OpenFile | undefined {
  const { url } = Office.context.document ?? {};
  if (!url) return undefined;
  const [last = ''] = url.split(/[?#]/)[0].split(/[\\/]/).slice(-1);
  try {
    return { name: /^(?:https?|file):/i.test(url) ? decodeURIComponent(last) : last, place: url };
  } catch {
    return { name: last, place: url };
  }
}
