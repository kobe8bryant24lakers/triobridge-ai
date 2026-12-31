import { describe, expect, it, vi } from 'vitest';
import { needsConfirmation } from '../src/core/write-policy';
import type { WritePlan } from '../src/core/types';
import { createNativeBridge } from '../src/offline/office';
import type { NativeWorkbench } from '../src/offline/transport';

const plan = (extra: Partial<WritePlan> = {}): WritePlan => ({
  label: '目标',
  before: '',
  commit: vi.fn(),
  ...extra,
});

describe('needsConfirmation: Apply writes at once unless a cell would be overwritten', () => {
  it('writes replacements, insertions, reports and new sheets at once', () => {
    for (const kind of ['replace', 'insert', 'document', 'table', 'slides'] as const)
      expect(needsConfirmation(kind, plan({ warning: '格式可能改变' }))).toBe(false);
  });

  it('writes a formula into an empty cell at once', () => {
    expect(needsConfirmation('formula', plan())).toBe(false);
    expect(needsConfirmation('formula', plan(), 'cell')).toBe(false);
  });

  it('asks before a formula overwrites a filled cell', () => {
    expect(needsConfirmation('formula', plan({ overwrites: true }))).toBe(true);
  });

  it('asks before filling a formula down a column', () => {
    expect(needsConfirmation('formula', plan(), 'column')).toBe(true);
  });

  it('never asks for a new sheet, even if a plan says it overwrites', () => {
    expect(needsConfirmation('table', plan({ overwrites: true }))).toBe(false);
  });
});

describe('the standalone Excel bridge marks a formula target that holds something', () => {
  // The helpers send the cell as text: Windows serializes Value2 and Formula as JSON, macOS
  // joins them as plain text, and either adds the formula after "公式" when the two differ.
  const target = async (text: string) => {
    const native: NativeWorkbench = {
      host: 'excel',
      model: vi.fn(),
      cancel: vi.fn(),
      app: vi.fn(),
      kept: vi.fn(),
      office: vi.fn(async () => ({
        ok: true,
        value: { token: 't', label: 'Excel · Sheet1!$E$2', text, writable: true },
      })),
    };
    return createNativeBridge(native).prepareWrite('formula', undefined, '=SUM(B2:D2)');
  };

  it.each([
    ['Windows', 'null\n公式\n""'],
    ['macOS', ''],
    ['macOS, no value', '\n公式\n'],
  ])('an empty cell (%s) is not an overwrite', async (_, text) => {
    expect((await target(text)).overwrites).toBe(false);
  });

  it.each([
    ['Windows, a number', '42\n公式\n"42"'],
    ['Windows, a formula', '5\n公式\n"=A1"'],
    ['Windows, the text null', '"null"'],
    ['macOS, a number', '42'],
    ['macOS, a formula', '5\n公式\n=A1'],
  ])('a filled cell (%s) is an overwrite', async (_, text) => {
    expect((await target(text)).overwrites).toBe(true);
  });
});
