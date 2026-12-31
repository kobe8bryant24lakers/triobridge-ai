import { describe, expect, it, vi } from 'vitest';
import { createNativeBridge } from '../src/offline/office';
import type { NativeWorkbench } from '../src/offline/transport';
import { DEFAULT_THEME } from '../src/presentation/design-themes';
import { FixedSlideError, UnsupportedEditError } from '../src/presentation/editing';
import { renderDeck } from '../src/presentation/render';
import type {
  PresentationInsertTarget,
  PresentationSnapshot,
  ShapeState,
} from '../src/presentation/types';

const NIGHT = { kind: 'gradient' as const, from: '#18262D', to: '#2447A8' };
const PAGE = { kind: 'solid', color: '#FAFBFE' };
/** The file of a new deck, whose last slide is dark. */
const deck = (...titles: string[]) => {
  const slides = titles.map((title, n) => ({
    ...{ title, layout: 'closing' as const, notes: '', sources: [] },
    ...(n && n === titles.length - 1 && { background: NIGHT }),
  }));
  return renderDeck({ title: 'T', slides }, { materials: [], includeImages: false }, DEFAULT_THEME);
};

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
      kept: vi.fn(),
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
    const [one, two] = [await deck('A', 'B'), await deck('C')];
    await access.insert(one, 2, first);
    await access.insert(two, 1, second);
    expect(vi.mocked(native.office).mock.calls).toEqual([
      ['presentationTarget', undefined],
      ['presentationTarget', undefined],
      // What the slides have behind them is told, since PowerPoint drops it here.
      ['append', { token: 'insert-0', base64: one, count: 2, backgrounds: [PAGE, NIGHT] }],
      ['append', { token: 'insert-1', base64: two, count: 1, backgrounds: [PAGE] }],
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
      kept: vi.fn(),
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

  it('asks for speaker notes by the read, five slides at a time', async () => {
    const ids = ['s1', 's2', 's3', 's4', 's5', 's6'];
    const snapshot = { scope: 'all', slides: [], slideIds: ids } as unknown as PresentationSnapshot;
    const native: NativeWorkbench = {
      host: 'powerpoint',
      model: vi.fn(),
      cancel: vi.fn(),
      app: vi.fn(),
      kept: vi.fn(),
      office: vi.fn(async (action, data) => ({
        ok: true,
        value:
          action === 'presentation'
            ? { token: 'read-1', documentId: 'deck', snapshot }
            : { notes: { [(data as { ids: string[] }).ids[0]]: 'First.\rSecond.\vThird.' } },
      })),
    };
    const access = createNativeBridge(native).presentation!;
    const read = await access.read('all');
    expect(await access.notes!(read, ids)).toEqual({
      s1: 'First.\nSecond.\nThird.',
      s6: 'First.\nSecond.\nThird.',
    });
    expect(vi.mocked(native.office).mock.calls.slice(1)).toEqual([
      ['presentationDetails', { token: 'read-1', ids: ids.slice(0, 5), notes: true }],
      ['presentationDetails', { token: 'read-1', ids: ['s6'], notes: true }],
    ]);
  });

  it('tells whether a place to insert is in the presentation a read was of', async () => {
    const places = ['deck-a', 'deck-b', undefined];
    const native: NativeWorkbench = {
      host: 'powerpoint',
      model: vi.fn(),
      cancel: vi.fn(),
      app: vi.fn(),
      kept: vi.fn(),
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
      kept: vi.fn(),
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
    const slides = await deck('A', 'B');
    await access.insert(slides, 2, insertion);
    expect(native.office).toHaveBeenCalledWith('edit', {
      token: 'edit-token',
      refresh: true,
      proposal: { summary: '保留现有内容', changes: [] },
    });
    expect(native.office).toHaveBeenLastCalledWith('append', {
      token: 'append-token',
      base64: slides,
      count: 2,
      backgrounds: [PAGE, NIGHT],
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
        kept: vi.fn(),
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

describe('the assistant’s work on a whole deck in the window', () => {
  const shape = (id: string, more = {}): ShapeState => ({
    id,
    name: id,
    type: 'text',
    left: 0,
    top: 0,
    width: 100,
    height: 20,
    text: `Text ${id}`,
    ...more,
  });
  const quick = (): PresentationSnapshot => ({
    scope: 'all',
    slideIds: ['1', '2'],
    selectedShapeIds: [],
    size: { width: 960, height: 540 },
    skipped: 0,
    slides: ['1', '2'].map((id, index) => ({
      id,
      index,
      title: id,
      ...(id === '2' && { brief: true }),
      shapes: [shape('3')],
    })),
  });
  function windowed(answers: Record<string, unknown>, platform = 'MacIntel') {
    vi.spyOn(navigator, 'platform', 'get').mockReturnValue(platform);
    const office = vi.fn(async (action: string, _data?: unknown) =>
      action in answers ? { ok: true, value: answers[action] } : { ok: false, message: action },
    );
    const native = {
      host: 'powerpoint',
      model: vi.fn(),
      cancel: vi.fn(),
      app: vi.fn(),
      kept: vi.fn(),
      office,
    } as unknown as NativeWorkbench;
    return { office, access: createNativeBridge(native).presentation! };
  }

  it('reads quickly on a Mac, and then what is needed in full', async () => {
    const full = { ...quick().slides[1], brief: undefined, shapes: [shape('3', { fill: 'none' })] };
    const snapshot = quick();
    const blue = quick();
    blue.slides[1] = { ...full, shapes: [shape('3', { fill: '#2447A8' })] };
    const { access, office } = windowed({
      presentationOverview: { token: 'read', documentId: 'deck', selected: ['1'], snapshot },
      presentationSlides: { slides: [full] },
      edit: { left: [], token: 'read', documentId: 'deck', snapshot: blue },
    });
    const read = await access.overview!();
    expect(read).toEqual({ snapshot, selected: ['1'] });
    const more = await access.complete!(read.snapshot, ['2']);
    expect(office).toHaveBeenLastCalledWith('presentationSlides', { token: 'read', ids: ['2'] });
    expect(more.slides).toEqual([snapshot.slides[0], full]);
    expect(access.sameDocument!(read.snapshot, more)).toBe(true);
    // Changes to it go by the same read.
    await access.apply(more, {
      summary: '-',
      changes: [{ slideId: '2', shapeId: '3', fillColor: '#2447A8' }],
    });
    expect(office).toHaveBeenLastCalledWith('edit', expect.objectContaining({ token: 'read' }));
    expect((await access.apply(more, { summary: '-', changes: [] })).snapshot).toBe(blue);
  });

  it('reads everything at once on Windows, where that is fast', () => {
    const { access } = windowed({}, 'Win32');
    expect(access.overview).toBeUndefined();
    expect(access.complete).toBeUndefined();
  });

  it.each(['MacIntel', 'Win32'])('takes slides out, and puts them back: %s', async (platform) => {
    const snapshot = quick();
    const { access, office } = windowed(
      {
        presentation: { token: 'read', documentId: 'deck', snapshot },
        remove: { token: 'kept' },
        restore: { ids: { 2: '301' } },
      },
      platform,
    );
    const read = await access.read('all');
    const restore = await access.remove!(['2'], read);
    expect(office).toHaveBeenLastCalledWith('remove', { documentId: 'deck', ids: ['2'] });
    expect(await restore()).toEqual({ 2: '301' });
    expect(office).toHaveBeenLastCalledWith('restore', { token: 'kept' });
    expect(access.capabilities.reorder).toBe(true);
    await access.discard!(['2'], read);
    expect(office).toHaveBeenLastCalledWith('remove', {
      ...{ documentId: 'deck', ids: ['2'], keep: false },
    });
  });

  it('tells a slide that has to stay from any other refusal', async () => {
    const says = (message: string) => {
      const { access, office } = windowed({});
      office.mockImplementation(async () => ({ ok: false, message }));
      const read = quick();
      return Promise.all(
        [access.remove!(['2'], read), access.copy!('2', '2', read)].map((one) =>
          one.then(
            () => undefined,
            (error: Error) => error,
          ),
        ),
      );
    };
    const LOOKS = '没法原样恢复这一页的背景，所以没有删除它。请直接在 PowerPoint 中操作。';
    for (const error of await says(LOOKS)) {
      expect(error).toBeInstanceOf(FixedSlideError);
      expect(error!.message).toBe(LOOKS);
    }
    for (const error of await says('目标页面已经删除，请重新读取。')) {
      expect(error).toBeInstanceOf(Error);
      expect(error).not.toBeInstanceOf(FixedSlideError);
    }
  });

  it('copies a slide of the presentation that was read', async () => {
    const snapshot = quick();
    const { access, office } = windowed({
      presentation: { token: 'read', documentId: 'deck', snapshot },
      duplicate: null,
    });
    const read = await access.read('all');
    await access.copy!('1', '2', read);
    expect(office).toHaveBeenLastCalledWith('duplicate', {
      documentId: 'deck',
      id: '1',
      after: '2',
    });
    await access.copy!('1', null, read);
    expect(office).toHaveBeenLastCalledWith('duplicate', {
      documentId: 'deck',
      id: '1',
      after: null,
    });
  });

  it('puts slides at the front, which isn’t the end', async () => {
    const target = { slideIds: ['1'], size: null };
    const { access, office } = windowed({
      presentationTarget: { token: 'at', target },
      append: null,
    });
    const slides = await deck('A');
    await access.insert(slides, 1, await access.prepareInsert(), null);
    expect(office).toHaveBeenLastCalledWith('append', {
      token: 'at',
      base64: slides,
      count: 1,
      backgrounds: [PAGE],
      afterSlideId: null,
    });
  });
});
