import { describe, expect, it, vi } from 'vitest';
import { EMPTY_RANGE, NO_SELECTION } from '../src/office/bridge';
import { createNativeBridge } from '../src/offline/office';
import type { NativeWorkbench } from '../src/offline/transport';

// The standalone helpers send a selection as text, even an empty one: Word's text, or Excel's
// values (JSON on Windows, tab-separated on macOS) with the formulas after "公式" when they differ.
function bridgeReading(host: 'word' | 'excel', text: string) {
  const office = vi.fn(async (action: string) =>
    action === 'selection'
      ? {
          ok: true,
          value: { token: 's', label: `${host} · 选区`, text, writable: host === 'word' },
        }
      : { ok: true },
  );
  const native: NativeWorkbench = {
    host,
    model: vi.fn(),
    cancel: vi.fn(),
    app: vi.fn(),
    kept: vi.fn(),
    office,
  };
  return { bridge: createNativeBridge(native), office };
}

describe('the standalone bridge reports an empty selection as the Office add-in does', () => {
  it.each([
    ['word', '', NO_SELECTION],
    ['word', ' \n\t', NO_SELECTION],
    ['excel', 'null\n公式\n""', EMPTY_RANGE],
    ['excel', '[[null,null],[null,null]]\n公式\n[["",""],["",""]]', EMPTY_RANGE],
    ['excel', '\t\n\t', EMPTY_RANGE],
  ] as const)('%s %j is empty, and its token is released', async (host, text, message) => {
    const { bridge, office } = bridgeReading(host, text);
    await expect(bridge.readSelection()).rejects.toThrow(message);
    expect(office).toHaveBeenCalledWith('release', { token: 's' });
  });

  it.each([
    ['word', '本季度'],
    ['excel', '[[128,156]]'],
    ['excel', '0'],
    ['excel', '""\n公式\n"=A1"'],
    ['excel', '区域\t销售额\n华东\t128'],
  ] as const)('%s %j has content', async (host, text) => {
    const { bridge } = bridgeReading(host, text);
    await expect(bridge.readSelection()).resolves.toMatchObject({ text });
  });
});
