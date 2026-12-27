import { describe, expect, it, vi } from 'vitest';
import { createNativeBridge } from '../src/offline/office';
import type { NativeWorkbench } from '../src/offline/transport';
import { UnsupportedEditError } from '../src/presentation/editing';
import type {
  PresentationInsertTarget,
  PresentationSnapshot,
  ShapeState,
} from '../src/presentation/types';

describe('native PowerPoint insertion targets', () => {
  it('binds each prepared target to its own append token without reading the selection', async () => {
    const targets: PresentationInsertTarget[] = [
      { slideIds: [], size: { width: 960, height: 540 } },
      { slideIds: ['s1'], size: { width: 720, height: 540 } },
    ];
    let prepared = 0;
    const native: NativeWorkbench = {
      host: 'powerpoint',
      model: vi.fn(),
      cancel: vi.fn(),
      app: vi.fn(),
      office: vi.fn(async (action) => {
        if (action === 'presentationTarget') {
          const index = prepared++;
          return { ok: true, value: { token: `insert-${index}`, target: targets[index] } };
        }
        if (action === 'append') return { ok: true };
        return { ok: false, message: '当前选区无法读取。' };
      }),
    };
    const access = createNativeBridge(native).presentation!;
    const first = await access.prepareInsert();
    const second = await access.prepareInsert();
    expect(first).toBe(targets[0]);
    expect(second).toBe(targets[1]);
    await access.insert('deck-one', 8, first);
    await access.insert('chart-two', 1, second);
    expect(vi.mocked(native.office).mock.calls).toEqual([
      ['presentationTarget', undefined],
      ['presentationTarget', undefined],
      ['append', { token: 'insert-0', base64: 'deck-one', count: 8 }],
      ['append', { token: 'insert-1', base64: 'chart-two', count: 1 }],
    ]);
  });

  it('asks what a read left out by that read, for its own slides', async () => {
    const snapshot: PresentationSnapshot = {
      scope: 'selected',
      slideIds: ['s1'],
      size: null,
      selectedShapeIds: [],
      skipped: 1,
      slides: [{ id: 's1', index: 0, title: '原页', shapes: [] }],
    };
    const details = { tables: [{ slideId: 's1', shapeId: '3', rows: [['a']] }] };
    const native: NativeWorkbench = {
      host: 'powerpoint',
      model: vi.fn(),
      cancel: vi.fn(),
      app: vi.fn(),
      office: vi.fn(async (action) => ({
        ok: true,
        value:
          action === 'presentation' ? { token: 'read-1', documentId: 'deck', snapshot } : details,
      })),
    };
    const access = createNativeBridge(native).presentation!;
    const read = await access.read('selected');
    expect(await access.details!(read, ['s1'])).toBe(details);
    expect(native.office).toHaveBeenLastCalledWith('presentationDetails', {
      token: 'read-1',
      ids: ['s1'],
    });
  });

  it('tells whether a place to insert is in the presentation a read was of', async () => {
    const places = ['deck-a', 'deck-b', undefined];
    const native: NativeWorkbench = {
      host: 'powerpoint',
      model: vi.fn(),
      cancel: vi.fn(),
      app: vi.fn(),
      office: vi.fn(async (action) => ({
        ok: true,
        value:
          action === 'presentation'
            ? { token: 'read-1', documentId: 'deck-a', snapshot: { slides: [], slideIds: ['s1'] } }
            : { token: 'place', documentId: places.shift(), target: { slideIds: ['s1'] } },
      })),
    };
    const access = createNativeBridge(native).presentation!;
    const read = await access.read('selected');
    const same = [];
    while (places.length) same.push(access.sameDocument!(read, await access.prepareInsert()));
    expect(same).toEqual([true, false, false]);
  });

  it('keeps editing snapshot tokens separate from append targets', async () => {
    const snapshot: PresentationSnapshot = {
      scope: 'selected',
      slideIds: ['s1'],
      size: { width: 960, height: 540 },
      selectedShapeIds: [],
      skipped: 0,
      slides: [{ id: 's1', index: 0, title: '原页', shapes: [] }],
    };
    const target: PresentationInsertTarget = { slideIds: ['s1'], size: snapshot.size };
    const native: NativeWorkbench = {
      host: 'powerpoint',
      model: vi.fn(),
      cancel: vi.fn(),
      app: vi.fn(),
      office: vi.fn(async (action) => ({
        ok: true,
        value:
          action === 'presentation'
            ? { token: 'edit-token', documentId: 'deck-a', snapshot }
            : action === 'presentationTarget'
              ? { token: 'append-token', target }
              : action === 'edit'
                ? { token: 'next-edit', documentId: 'deck-a', snapshot: structuredClone(snapshot) }
                : undefined,
      })),
    };
    const access = createNativeBridge(native).presentation!;
    const editing = await access.read('selected');
    const insertion = await access.prepareInsert();
    const { snapshot: next } = await access.apply(editing, {
      summary: '保留现有内容',
      changes: [],
    });
    expect(next).toBeDefined();
    expect(access.sameDocument?.(editing, next!)).toBe(true);
    await access.apply(next!, { summary: '下一轮', changes: [] });
    expect(native.office).toHaveBeenCalledWith('edit', {
      token: 'next-edit',
      refresh: true,
      proposal: { summary: '下一轮', changes: [] },
    });
    await access.insert('new-slides', 2, insertion);
    expect(native.office).toHaveBeenCalledWith('edit', {
      token: 'edit-token',
      refresh: true,
      proposal: { summary: '保留现有内容', changes: [] },
    });
    expect(native.office).toHaveBeenLastCalledWith('append', {
      token: 'append-token',
      base64: 'new-slides',
      count: 2,
    });
  });

  describe('a change to many objects', () => {
    const box = (id: string, change: Partial<ShapeState> = {}): ShapeState => ({
      id,
      name: `TextBox ${id}`,
      type: 'TextBox',
      left: 40,
      top: 20,
      width: 400,
      height: 30,
      text: '第一段\r第二段',
      font: { name: 'Arial', size: 16, color: '#404040', bold: false },
      ...change,
    });
    const slides = (...shapes: ShapeState[]): PresentationSnapshot => ({
      scope: 'selected',
      slideIds: ['s1'],
      size: { width: 960, height: 540 },
      selectedShapeIds: [],
      skipped: 0,
      slides: [{ id: 's1', index: 0, title: '原页', shapes }],
    });
    const read = slides(box('1'), box('2'), box('3'));
    const proposal = {
      summary: '改字号和文字',
      changes: ['1', '2', '3'].map((shapeId) => ({
        slideId: 's1',
        shapeId,
        text: '第一段\n改过的第二段',
        fontSize: 14,
      })),
    };
    async function applied(edit: unknown) {
      const native: NativeWorkbench = {
        host: 'powerpoint',
        model: vi.fn(),
        cancel: vi.fn(),
        app: vi.fn(),
        office: vi.fn(async (action) => ({
          ok: true,
          value:
            action === 'presentation'
              ? { token: 'read', documentId: 'deck', snapshot: read }
              : edit,
        })),
      };
      const access = createNativeBridge(native).presentation!;
      const result = access.apply(await access.read('selected'), proposal);
      return { result, native, access };
    }
    const made = { text: '第一段\r改过的第二段', font: { ...box('1').font!, size: 14 } };

    it('writes paragraphs as PowerPoint has them, and says what the helper left out', async () => {
      const left = [{ slideId: 's1', shapeId: '2', why: 'refused' }];
      const after = slides(
        box('1', made),
        box('2'),
        box('3', { ...made, font: { ...made.font, size: 12.6 } }),
      );
      const { result, native, access } = await applied({
        token: 'next',
        documentId: 'deck',
        snapshot: after,
        left,
      });
      expect(await result).toEqual({
        snapshot: after,
        left,
        differs: [{ slideId: 's1', shapeId: '3', key: 'fontSize', now: 12.6 }],
      });
      const [, sent] = vi.mocked(native.office).mock.calls[1] as [
        string,
        { proposal: typeof proposal },
      ];
      expect(sent.proposal.changes[0].text).toBe('第一段\r改过的第二段');
      // The next change starts from what is there now.
      await access.apply(after, { summary: '再改', changes: [] });
      expect(native.office).toHaveBeenLastCalledWith(
        'edit',
        expect.objectContaining({ token: 'next' }),
      );
    });

    it('still says what became of the changes when something else is selected by then', async () => {
      const after = slides(box('1', made), box('2', made), box('3', { ...made, text: '别的' }));
      const { result } = await applied({ left: [], after });
      expect(await result).toEqual({
        snapshot: undefined,
        left: [],
        differs: [{ slideId: 's1', shapeId: '3', key: 'text', now: '别的' }],
      });
    });

    it('keeps the proposal when nothing was taken', async () => {
      const left = ['1', '2', '3'].map((shapeId) => ({ slideId: 's1', shapeId, why: 'refused' }));
      const { result } = await applied({ left });
      await expect(result).rejects.toThrow('PowerPoint 没有接受这些改动，页面没有变化。');
      await expect(result).rejects.toBeInstanceOf(UnsupportedEditError);
    });
  });
});
