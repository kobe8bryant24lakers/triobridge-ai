import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import { createPresentationAccess } from '../src/office/presentation';
import { UnsupportedEditError } from '../src/presentation/editing';
import type { PresentationAccess, ShapePatch } from '../src/presentation/types';

// About thirty changes to one crowded slide, in a PowerPoint that does what the real one does:
// it runs what it was sent in order and stops at the first change it refuses, fits text to its
// box or a box to its text, and keeps its own line breaks.

interface Box {
  id: string;
  name: string;
  type: string;
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
  font: Record<string, unknown> & { size: number };
  align: string;
  /** Its fill's type and color, and whether its outline shows and in which color. */
  /** `clear` is how transparent it is, from 0 to 1. */
  fill?: { type: string; color: string; clear?: number };
  line?: { visible: boolean | null; color: string; clear?: number };
  /** Shrink text on overflow: the largest size at which its text fits. */
  fits?: number;
  /** Resize shape to fit text: the height its text needs. */
  needs?: number;
  /** What it doesn't let anyone set. */
  refuses?: string[];
  /** What it takes without a word and leaves as it was. */
  ignores?: string[];
}

const COUNT = 30;
const boxes = (): Box[] =>
  Array.from({ length: COUNT }, (_, i) => ({
    id: String(i + 2),
    name: `TextBox ${i + 1}`,
    type: 'TextBox',
    text: `第 ${i + 1} 条`,
    left: 40,
    top: 20 + i * 15,
    width: 400,
    height: 14,
    font: { name: 'Arial', size: 16, color: '#404040', bold: false },
    align: 'Left',
    fill: { type: 'NoFill', color: '#FFFFFF' },
    line: { visible: false, color: '#000000' },
  }));

class Refusal extends Error {
  name = 'RichApi.Error';
}

function powerpoint() {
  const slides = ['256#1', '257#2'].map((id) => ({ id, boxes: id === '256#1' ? boxes() : [] }));
  // `most` is the most slides whose objects were asked for in one go.
  const state = {
    offline: false,
    sent: 0,
    replaced: [] as string[],
    loading: 0,
    most: 0,
    selected: [] as string[],
    /** The text PowerPoint calls selected, if any, or that it can't say. */
    selectedText: null as string | null | { unknown: true },
    /** Kinds of object that have no colors of their own to load. */
    colorless: ['Table', 'Group', 'Chart'],
  };
  const settle = (box: Box) => {
    if (box.fits) box.font.size = Math.min(box.font.size, box.fits);
    if (box.needs) box.height = box.needs;
  };
  const set = (box: Box, key: string, write: () => void) => {
    if (box.refuses?.includes(key)) throw new Refusal('InvalidArgument');
    if (!box.ignores?.includes(key)) write();
    settle(box);
  };
  function context() {
    const queue: (() => void)[] = [];
    // Loading changes nothing, but what can't be loaded fails the step it is in.
    const loads: (() => void)[] = [];
    const load = () => {};
    // An object asked for twice is the same one, as after a load in Office.js.
    const known = new Map<string, unknown>();
    const once = <T>(key: string, make: () => T): T => {
      if (!known.has(key)) known.set(key, make());
      return known.get(key) as T;
    };
    const newShape = (slideId: string, id: string) => {
      const box = () => {
        const found = slides.find((s) => s.id === slideId)?.boxes.find((b) => b.id === id);
        if (!found) throw new Refusal('ItemNotFound');
        return found;
      };
      const property = (key: 'left' | 'top' | 'width' | 'height') => ({
        get: () => box()[key],
        set: (value: number) =>
          queue.push(() => set(box(), key, () => Object.assign(box(), { [key]: value }))),
      });
      const text = (from = 0, length?: number) => ({
        get text() {
          return box().text;
        },
        set text(value: string) {
          queue.push(() =>
            set(box(), 'text', () => {
              state.replaced.push(value);
              const end = length === undefined ? box().text.length : from + length;
              box().text = (box().text.slice(0, from) + value + box().text.slice(end)).replace(
                /\n/g,
                '\r',
              );
            }),
          );
        },
      });
      const range = Object.assign(Object.create(null), {
        load,
        getSubstring: (from: number, length: number) => text(from, length),
        font: new Proxy({} as Record<string, unknown>, {
          get: (_, key) => (key === 'load' ? load : box().font[String(key)]),
          set: (_, key, value) => {
            queue.push(() =>
              set(box(), `font.${String(key)}`, () =>
                Object.assign(box().font, { [String(key)]: value }),
              ),
            );
            return true;
          },
        }),
        paragraphFormat: {
          load,
          get horizontalAlignment() {
            return box().align;
          },
          set horizontalAlignment(value: string) {
            queue.push(() => set(box(), 'align', () => Object.assign(box(), { align: value })));
          },
        },
      });
      Object.defineProperty(range, 'text', Object.getOwnPropertyDescriptor(text(), 'text')!);
      const colors = (key: 'fill' | 'line') => () =>
        loads.push(() => {
          if (state.colorless.includes(box().type)) throw new Refusal(`No ${key} here.`);
        });
      const setLine = (value: Partial<NonNullable<Box['line']>>) =>
        queue.push(() => set(box(), 'line', () => Object.assign(box().line!, value)));
      return Object.defineProperties(
        {
          id,
          fill: {
            load: colors('fill'),
            get type() {
              return box().fill!.type;
            },
            get foregroundColor() {
              return box().fill!.color;
            },
            get transparency() {
              return box().fill!.clear ?? 0;
            },
            set transparency(clear: number) {
              queue.push(() => set(box(), 'fill', () => Object.assign(box().fill!, { clear })));
            },
            setSolidColor: (color: string) =>
              queue.push(() =>
                set(box(), 'fill', () => Object.assign(box().fill!, { type: 'Solid', color })),
              ),
            clear: () =>
              queue.push(() =>
                set(box(), 'fill', () => Object.assign(box().fill!, { type: 'NoFill' })),
              ),
          },
          lineFormat: {
            load: colors('line'),
            get visible() {
              return box().line!.visible;
            },
            set visible(visible: boolean | null) {
              setLine({ visible });
            },
            get color() {
              return box().line!.color;
            },
            set color(color: string) {
              setLine({ color });
            },
            get transparency() {
              return box().line!.clear ?? 0;
            },
            set transparency(clear: number) {
              setLine({ clear });
            },
          },
          get name() {
            return box().name;
          },
          get type() {
            return box().type;
          },
          placeholderFormat: { load, type: 'Body' },
          textFrame: {
            load,
            get hasText() {
              return box().text.length > 0;
            },
            textRange: range,
          },
        },
        {
          left: property('left'),
          top: property('top'),
          width: property('width'),
          height: property('height'),
        },
      );
    };
    const shape = (slideId: string, id: string) =>
      once(`${slideId}/${id}`, () => newShape(slideId, id));
    const newSlide = (id: string) => ({
      id,
      shapes: {
        load: () => void state.loading++,
        get items() {
          return slides.find((s) => s.id === id)!.boxes.map((b) => shape(id, b.id));
        },
        getItem: (shapeId: string) => shape(id, shapeId),
      },
    });
    const slide = (id: string) => once(id, () => newSlide(id));
    return {
      presentation: {
        slides: {
          load,
          get items() {
            return slides.map((s) => slide(s.id));
          },
          getItem: (id: string) => slide(id),
        },
        pageSetup: { slideWidth: 960, slideHeight: 540, load },
        getSelectedSlides: () => ({ items: [slide('256#1')], load }),
        getSelectedShapes: () => ({
          get items() {
            return state.selected.map((id) => shape('256#1', id));
          },
          load,
        }),
        getSelectedTextRangeOrNullObject: () => {
          const { selectedText } = state;
          if (selectedText && typeof selectedText === 'object')
            loads.push(() => {
              throw new Refusal('Not here.');
            });
          return { load, text: selectedText, isNullObject: selectedText === null };
        },
      },
      sync: async () => {
        if (state.offline) throw new Refusal('The add-in is no longer connected.');
        state.most = Math.max(state.most, state.loading);
        state.loading = 0;
        for (const check of loads.splice(0)) check();
        if (queue.length) state.sent++;
        for (const run of queue.splice(0)) run();
      },
    };
  }
  vi.stubGlobal('Office', { context: { requirements: { isSetSupported: () => true } } });
  vi.stubGlobal('PowerPoint', {
    run: async (work: (ctx: ReturnType<typeof context>) => unknown) => work(context()),
  });
  return { access: createPresentationAccess(), slides, state, page: slides[0].boxes };
}

let f: ReturnType<typeof powerpoint>;
let access: PresentationAccess;
beforeEach(() => {
  f = powerpoint();
  access = f.access;
});
afterEach(() => vi.unstubAllGlobals());

const each = (change: (i: number) => Partial<ShapePatch>) => ({
  summary: '重排这一页',
  changes: Array.from({ length: COUNT }, (_, i) => ({
    slideId: '256#1',
    shapeId: String(i + 2),
    ...change(i),
  })),
});
const box = (n: number) => f.page.find((b) => b.name === `TextBox ${n}`)!;

describe('about thirty changes to one slide in the task pane', () => {
  it('applies them all, and says which values PowerPoint fitted itself', async () => {
    // Text that doesn't fit its box shrinks, and a box can grow with its text.
    box(3).fits = 12.6;
    box(9).fits = 11;
    box(12).needs = 31.2;
    const read = await access.read('selected');
    const result = await access.apply(
      read,
      each((i) => ({ left: 60, top: 24 + i * 16, height: 15, fontSize: 14 })),
    );
    expect(f.page.map((b) => b.left)).toEqual(Array(COUNT).fill(60));
    expect(result.left).toEqual([]);
    expect(result.differs).toEqual([
      { slideId: '256#1', shapeId: '4', key: 'fontSize', now: 12.6 },
      { slideId: '256#1', shapeId: '10', key: 'fontSize', now: 11 },
      { slideId: '256#1', shapeId: '13', key: 'height', now: 31.2 },
    ]);
    expect(result.snapshot?.slides[0].shapes[2].font?.size).toBe(12.6);
  });

  it('doesn’t call a size refused that was fitted before and still is', async () => {
    f.page.forEach((b) => Object.assign(b, { fits: 12.6, needs: 31.2, height: 31.2 }));
    f.page.forEach((b) => (b.font.size = 12.6));
    const read = await access.read('selected');
    const { left, differs } = await access.apply(
      read,
      each((i) => (i % 2 ? { fontSize: 14 } : { height: 15 })),
    );
    expect(left).toEqual([]);
    expect(differs).toHaveLength(COUNT);
    expect(differs.slice(0, 2)).toEqual([
      { slideId: '256#1', shapeId: '2', key: 'height', now: 31.2 },
      { slideId: '256#1', shapeId: '3', key: 'fontSize', now: 12.6 },
    ]);
  });

  it('takes PowerPoint’s own line breaks for the ones asked for', async () => {
    const read = await access.read('selected');
    const result = await access.apply(
      read,
      each((i) => ({ text: `第 ${i + 1} 条\n说明` })),
    );
    expect(box(1).text).toBe('第 1 条\r说明');
    expect(result.differs).toEqual([]);
  });

  it('rewrites only the words that change, in the breaks the box already uses', async () => {
    box(1).text = '目标\r扩大到三个城市\r下月开始';
    const written: string[] = [];
    const text = Object.getOwnPropertyDescriptor(box(1), 'text')!;
    Object.defineProperty(box(1), 'text', {
      configurable: true,
      get: () => text.value,
      set: (value) => {
        written.push(value);
        text.value = value;
      },
    });
    const read = await access.read('selected');
    await access.apply(read, {
      summary: '改城市数量',
      changes: [{ slideId: '256#1', shapeId: '2', text: '目标\n扩大到五个城市\n下月开始' }],
    });
    expect(written).toEqual(['目标\r扩大到五个城市\r下月开始']);
    expect(f.state.replaced).toEqual(['五']);
  });

  it('goes on when something else changed while the model worked', async () => {
    const read = await access.read('selected');
    // Another slide, a box moved by hand, a size PowerPoint fitted, and words nobody rewrites.
    f.slides.splice(1, 0, { id: '258#3', boxes: [] });
    box(5).left = 300;
    box(6).font.size = 12.6;
    box(30).text = '手动补充的话';
    const proposal = each(() => ({ left: 60, fontSize: 14 }));
    const result = await access.apply(read, {
      ...proposal,
      changes: proposal.changes.slice(0, COUNT - 1),
    });
    expect(result.left).toEqual([]);
    expect(f.page.slice(0, COUNT - 1).every((b) => b.left === 60 && b.font.size === 14)).toBe(true);
    expect(box(30)).toMatchObject({ left: 40, text: '手动补充的话' });
  });

  it('keeps words edited since, names them, and makes the other changes', async () => {
    const read = await access.read('selected');
    box(7).text = '我刚改过的话';
    f.page.splice(
      f.page.findIndex((b) => b.name === 'TextBox 8'),
      1,
    );
    const result = await access.apply(
      read,
      each((i) => ({ text: `精简 ${i + 1}`, bold: true })),
    );
    expect(result.left).toEqual([
      { slideId: '256#1', shapeId: '8', why: 'changed' },
      { slideId: '256#1', shapeId: '9', why: 'deleted' },
    ]);
    expect(box(7)).toMatchObject({ text: '我刚改过的话', font: { bold: false } });
    expect(box(6)).toMatchObject({ text: '精简 6', font: { bold: true } });
    expect(box(30).text).toBe('精简 30');
  });

  it('makes the others when PowerPoint refuses one, and writes no text twice', async () => {
    box(10).refuses = ['text', 'width'];
    box(20).refuses = ['width'];
    const read = await access.read('selected');
    const result = await access.apply(
      read,
      each((i) => ({ text: `第 ${i + 1} 条：精简`, width: 380 })),
    );
    expect(result.left).toEqual([{ slideId: '256#1', shapeId: '11', why: 'refused' }]);
    // Its text was taken, its width wasn't.
    expect(result.differs).toEqual([{ slideId: '256#1', shapeId: '21', key: 'width', now: 400 }]);
    expect(f.page.map((b) => b.text)).toEqual(
      f.page.map((_, i) => (i === 9 ? '第 10 条' : `第 ${i + 1} 条：精简`)),
    );
    expect(f.page.filter((b) => b.width === 380)).toHaveLength(COUNT - 2);
  });

  it('names a change PowerPoint took without a word and didn’t make', async () => {
    box(2).ignores = ['left', 'font.size'];
    box(4).ignores = ['left'];
    const read = await access.read('selected');
    const result = await access.apply(
      read,
      each(() => ({ left: 60, fontSize: 14 })),
    );
    // Nothing of the first, and one value of the second.
    expect(result.left).toEqual([{ slideId: '256#1', shapeId: '3', why: 'refused' }]);
    expect(result.differs).toEqual([{ slideId: '256#1', shapeId: '5', key: 'left', now: 40 }]);
  });

  it('counts a change that is there already as made', async () => {
    const read = await access.read('selected');
    const proposal = each((i) => ({ text: `精简 ${i + 1}` }));
    f.page.slice(0, 10).forEach((b, i) => (b.text = `精简 ${i + 1}`));
    const result = await access.apply(read, proposal);
    expect(result.left).toEqual([]);
    expect(f.page.map((b) => b.text)).toEqual(proposal.changes.map((c) => c.text));
  });

  it('writes nothing when every text it would rewrite was edited since', async () => {
    const read = await access.read('selected');
    f.page.forEach((b) => (b.text += '（改）'));
    await expect(
      access.apply(
        read,
        each((i) => ({ text: `精简 ${i + 1}` })),
      ),
    ).rejects.toThrow('页面或内容已变化，尚未应用改动。');
    expect(f.state.sent).toBe(0);
  });

  it('keeps the proposal usable when PowerPoint takes none of it', async () => {
    f.page.forEach((b) => (b.refuses = ['left']));
    const read = await access.read('selected');
    const applying = access.apply(
      read,
      each(() => ({ left: 60 })),
    );
    await expect(applying).rejects.toThrow('PowerPoint 没有接受这些改动，页面没有变化。');
    await expect(applying).rejects.toBeInstanceOf(UnsupportedEditError);
    expect(f.page.every((b) => b.left === 40)).toBe(true);
  });

  it('says it is unsure only when the slide can’t be read afterwards', async () => {
    const read = await access.read('selected');
    const left = Object.getOwnPropertyDescriptor(box(1), 'left')!;
    // The connection goes as soon as the first change is written.
    Object.defineProperty(box(1), 'left', {
      configurable: true,
      get: () => left.value,
      set: (value) => {
        left.value = value;
        f.state.offline = true;
      },
    });
    await expect(
      access.apply(
        read,
        each(() => ({ left: 60 })),
      ),
    ).rejects.toThrow('可能已应用部分改动');
  });

  it('still refuses another page size, and a new order for slides that moved', async () => {
    const read = await access.read('all');
    f.slides.reverse();
    await expect(
      access.apply(read, { summary: '页序', changes: [], slideOrder: ['257#2', '256#1'] }),
    ).rejects.toThrow('页面或内容已变化');
    await expect(
      access.apply(
        { ...read, size: { width: 720, height: 540 } },
        each(() => ({ left: 60 })),
      ),
    ).rejects.toThrow('页面或内容已变化');
    expect(f.state.sent).toBe(0);
  });
});

describe('a whole deck in the task pane', () => {
  beforeEach(() => {
    f.slides.splice(
      0,
      f.slides.length,
      ...Array.from({ length: 90 }, (_, i) => ({ id: `${i + 1}#1`, boxes: boxes() })),
    );
  });

  it('is read whole, a few slides at a time', async () => {
    const { slides, slideIds } = await access.read('all');
    expect(slideIds).toHaveLength(90);
    expect(slides.map(({ id }) => id)).toEqual(slideIds);
    expect(slides.map(({ index }) => index)).toEqual(slideIds.map((_, i) => i));
    expect(slides.every(({ shapes }) => shapes.length === COUNT)).toBe(true);
    expect(f.state.most).toBeLessThanOrEqual(25);
  });

  it('takes a change to every object on it, in one step to undo', async () => {
    const snapshot = await access.read('all');
    const changes = snapshot.slides.flatMap((slide) =>
      slide.shapes.map((shape) => ({ slideId: slide.id, shapeId: shape.id, fontSize: 14 })),
    );
    expect(changes).toHaveLength(2700);
    const made = await access.apply(snapshot, { summary: '统一字号', changes });
    expect(made.left).toEqual([]);
    expect(f.state.sent).toBe(1);
    expect(f.slides[89].boxes[29].font.size).toBe(14);
  });

  it('still has to be one that can be opened: up to 500 slides', async () => {
    f.slides.push(
      ...Array.from({ length: 411 }, (_, i) => ({ id: `${i + 91}#1`, boxes: [] as Box[] })),
    );
    await expect(access.read('all')).rejects.toThrow('演示稿超过 500 页，请拆分后再编辑。');
  });
});

describe('colors and the selection in the task pane', () => {
  const read = async () => (await access.read('selected')).slides[0].shapes;
  const kind = (n: number, type: string, more: Partial<Box> = {}) =>
    Object.assign(box(n), { type, ...more });

  it('reads fills and outlines of what has its own', async () => {
    kind(1, 'GeometricShape', {
      fill: { type: 'Solid', color: '#2447a8' },
      line: { visible: true, color: 'FFA500' },
    });
    kind(2, 'GeometricShape', { fill: { type: 'Gradient', color: '#2447A8' } });
    kind(3, 'Line', { line: { visible: true, color: '#111111' } });
    kind(4, 'Image', { text: '' });
    kind(5, 'Table', { text: '' });
    kind(6, 'TextBox', { line: { visible: null, color: '#111111' } });
    // What is fully transparent can't be seen.
    kind(7, 'GeometricShape', {
      fill: { type: 'Solid', color: '#2447A8', clear: 1 },
      line: { visible: true, color: '#111111', clear: 1 },
    });
    const colors = (await read()).slice(0, 8).map(({ fill, line }) => [fill, line]);
    expect(colors).toEqual([
      ['#2447A8', '#FFA500'],
      [null, 'none'],
      [undefined, '#111111'],
      [undefined, 'none'],
      [undefined, undefined],
      ['none', null],
      ['none', 'none'],
      ['none', 'none'],
    ]);
  });

  it('reads the slides without the colors PowerPoint won’t give', async () => {
    kind(1, 'Placeholder');
    f.state.colorless = ['Placeholder'];
    const shapes = await read();
    // It still gives them for plain shapes and text boxes.
    expect(shapes.slice(0, 2).map(({ fill }) => fill)).toEqual([undefined, 'none']);
    f.state.colorless = ['Placeholder', 'TextBox'];
    const bare = await read();
    expect(bare).toHaveLength(COUNT);
    expect(bare.every((shape) => !('fill' in shape) && !('line' in shape))).toBe(true);
    expect(bare[0].text).toBe('第 1 条');
  });

  it('changes them, and takes them away', async () => {
    kind(3, 'GeometricShape', {
      fill: { type: 'Solid', color: '#2447A8' },
      line: { visible: true, color: '#111111' },
    });
    const paint = (clear: number) => ({
      fill: { type: 'Solid', color: '#F3F6FC', clear },
      line: { visible: true, color: '#111111', clear },
    });
    kind(4, 'GeometricShape', paint(1));
    kind(5, 'GeometricShape', paint(0.5));
    const snapshot = await access.read('selected');
    const at = (n: number) => ({ slideId: '256#1', shapeId: String(n + 1) });
    const { left, differs } = await access.apply(snapshot, {
      summary: '改颜色',
      changes: [
        { ...at(1), fillColor: '#2447A8', fontColor: '#FFFFFF' },
        { ...at(2), lineColor: '#2447A8' },
        { ...at(3), fillColor: 'none', lineColor: 'none' },
        ...[4, 5].map((n) => ({ ...at(n), fillColor: '#2447A8', lineColor: '#2447A8' })),
      ],
    });
    expect([left, differs]).toEqual([[], []]);
    expect(box(1).fill).toMatchObject({ type: 'Solid', color: '#2447A8' });
    expect(box(2).line).toMatchObject({ visible: true, color: '#2447A8' });
    // A color that nobody could see is no color. One that lets the page through still does.
    for (const [n, clear] of [
      [4, 0],
      [5, 0.5],
    ])
      expect([box(n).fill, box(n).line]).toEqual([
        { type: 'Solid', color: '#2447A8', clear },
        { visible: true, color: '#2447A8', clear },
      ]);
    expect([box(3).fill!.type, box(3).line!.visible]).toEqual(['NoFill', false]);
  });

  it('names a color PowerPoint left as it was', async () => {
    box(1).ignores = ['fill'];
    const snapshot = await access.read('selected');
    const { left } = await access.apply(snapshot, {
      summary: '改颜色',
      changes: [1, 2].map((n) => ({
        slideId: '256#1',
        shapeId: String(n + 1),
        fillColor: '#2447A8',
      })),
    });
    expect(left).toEqual([{ slideId: '256#1', shapeId: '2', why: 'refused' }]);
  });

  it('says which objects are selected, and whether someone was typing in one', async () => {
    f.state.selected = ['2', '3', '4'];
    expect(await access.read('selected')).toMatchObject({ selectedShapeIds: ['2', '3', '4'] });
    expect((await access.read('selected')).typing).toBeUndefined();
    f.state.selected = ['2'];
    const typing = async (selectedText: typeof f.state.selectedText) => {
      f.state.selectedText = selectedText;
      const read = await access.read('selected');
      expect([read.selectedShapeIds, read.slides[0].shapes.length]).toEqual([['2'], COUNT]);
      return read.typing;
    };
    // A box selected by its border answers with all of its text, on a Mac at least, and a bare
    // cursor with the word it is in, or with nothing on the web (office-js issue 6839).
    expect(await typing('第 1 条')).toBeUndefined();
    // The same words with other breaks or spaces are still all of them.
    expect(await typing('第 1 条\r')).toBeUndefined();
    expect(await typing('第\u00a01\v条')).toBeUndefined();
    expect(await typing('条')).toBe(true);
    expect(await typing('')).toBe(true);
    // Without an answer the object counts as selected.
    expect(await typing(null)).toBeUndefined();
    expect(await typing({ unknown: true })).toBeUndefined();
  });
});
