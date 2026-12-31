import { afterEach, describe, expect, it, vi } from 'vitest';
import { openFile } from '../src/office/file';
import { createNativeBridge } from '../src/offline/office';
import type { NativeWorkbench } from '../src/offline/transport';

afterEach(() => vi.unstubAllGlobals());
const inOffice = (url: unknown) =>
  vi.stubGlobal('Office', { context: { document: url === undefined ? undefined : { url } } });

describe('which file is open', () => {
  it('is told by its address in a pane', () => {
    for (const [url, name] of [
      ['/Users/ann/Q3 100% done.docx', 'Q3 100% done.docx'],
      ['C:\\Users\\ann\\Report.docx', 'Report.docx'],
      [
        'https://example.sharepoint.com/Shared%20Documents/Q3%20Report.docx?web=1',
        'Q3 Report.docx',
      ],
      ['file:///Users/ann/50%.docx', '50%.docx'],
    ]) {
      inOffice(url);
      expect(openFile()).toEqual({ name, place: url });
    }
  });

  it('is not known until it is saved', () => {
    for (const url of ['', null, undefined]) {
      inOffice(url);
      expect(openFile()).toBeUndefined();
    }
  });

  it('is told by the helper in a window', async () => {
    const file = { name: 'Report.docx', place: 'Macintosh HD:Report.docx' };
    let value: unknown = file;
    const native: NativeWorkbench = {
      ...{ host: 'word', model: vi.fn(), cancel: vi.fn(), app: vi.fn(), kept: vi.fn() },
      office: vi.fn(async () => ({ ok: true, value })),
    };
    const { file: open } = createNativeBridge(native);
    expect(await open!()).toEqual(file);
    expect(native.office).toHaveBeenCalledWith('file', undefined);
    value = null;
    expect(await open!()).toBeUndefined();
  });

  it('has its conversations in the window that shows it', async () => {
    const native: NativeWorkbench = {
      ...{ host: 'word', model: vi.fn(), cancel: vi.fn(), app: vi.fn(), office: vi.fn() },
      kept: vi.fn(async () => null),
    };
    const { kept } = createNativeBridge(native);
    expect(await kept!.read('one')).toBeUndefined();
    expect(native.kept).toHaveBeenCalledWith('read', { id: 'one' });
  });
});
