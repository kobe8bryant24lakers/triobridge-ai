import { afterEach, describe, expect, it, vi } from 'vitest';
import { createPresentationAccess } from '../src/office/presentation';
import { box, PNG, run, slideFile, slideWith } from './helpers/slide-file';

function office() {
  let boxes = 0;
  const writes: string[] = [];
  const load = () => {};
  function shape(id: string, value: string, top = 40, size = 22.5) {
    const font = new Proxy(
      { name: 'Arial', size, color: '#000000', bold: false, load },
      {
        set(target, key, value) {
          writes.push(`font:${String(key)}`);
          Reflect.set(target, key, value);
          return true;
        },
      },
    );
    const range = {
      text: value,
      font,
      load,
      paragraphFormat: { horizontalAlignment: 'Left', load },
      getSubstring(start: number, length: number) {
        return {
          set text(next: string) {
            writes.push('text');
            range.text = range.text.slice(0, start) + next + range.text.slice(start + length);
          },
        };
      },
    };
    return {
      id,
      load,
      name: `Text ${id}`,
      type: 'TextBox',
      left: 40,
      top,
      width: 600,
      height: 55,
      textFrame: {
        get hasText() {
          return range.text.length > 0;
        },
        load,
        textRange: range,
      },
    };
  }
  const heading = shape('title', '经营概览'),
    footer = shape('source', '来源：经营表', 500, 9);
  const slides = ['a', 'b', 'c'].map((id) => ({
    id,
    slideMaster: { id: 'own' },
    shapes: {
      items: id === 'b' ? [heading, footer] : [shape(`${id}-text`, `页 ${id}`)],
      load,
      getItem(shapeId: string) {
        return this.items.find((s) => s.id === shapeId)!;
      },
      addTextBox(value: string, place: object) {
        const made = Object.assign(shape(`box${++boxes}`, value), place, {
          delete: () => {
            this.items.splice(this.items.indexOf(made), 1);
            writes.push(`delete ${made.id}`);
          },
        });
        writes.push(`text box on ${id}`);
        this.items.push(made);
        return made;
      },
    },
    exportAsBase64() {
      if (id === unexportable) throw new Error('Simulated slide that cannot be exported');
      const value = files.get(id) ?? slideFile(id);
      named.set(value, `file of ${id}`);
      return { value };
    },
    delete() {
      writes.push(`delete ${id}`);
      slides.splice(slides.indexOf(this), 1);
    },
    moveTo(index: number) {
      writes.push('order');
      const at = slides.indexOf(this);
      slides.splice(at, 1);
      slides.splice(index, 0, this);
    },
  }));
  const collection = {
    get items() {
      return slides;
    },
    load,
    getItem: (id: string) => slides.find((s) => s.id === id)!,
  };
  /** The files of slides that have more to them, and which slide each file is of. */
  const files = new Map<string, string>(),
    named = new Map<string, string>();
  let partial = false,
    insertCount = 1,
    unexportable = '',
    inserted = 0;
  const ctx = {
    presentation: {
      slides: collection,
      pageSetup: { slideWidth: 720, slideHeight: 540, load },
      getSelectedSlides: vi.fn(() => ({ items: [slides.find((s) => s.id === 'b')!], load })),
      getSelectedShapes: vi.fn(() => ({ items: [heading], load })),
      insertSlidesFromBase64: (
        bytes: string,
        options: { targetSlideId?: string; formatting?: string },
      ) => {
        writes.push(
          named.has(bytes)
            ? `insert ${named.get(bytes)}${options.formatting === 'UseDestinationTheme' ? ', in the design there' : ''}`
            : 'insert',
        );
        const at = options.targetSlideId
          ? slides.findIndex((s) => s.id === options.targetSlideId) + 1
          : 0;
        slides.splice(
          at,
          0,
          ...Array.from({ length: insertCount }, () => {
            const id = `inserted${inserted++}`;
            const fill = {
              setSolidFill: ({ color }: { color: string }) => writes.push(`${id}: ${color}`),
              setPictureOrTextureFill: (one: { imageBase64: string; transparency: number }) =>
                writes.push(`${id}: picture ${one.imageBase64 === PNG} ${one.transparency}`),
            };
            const background = {
              fill,
              set isMasterBackgroundFollowed(value: boolean) {
                writes.push(`${id}: ${value ? 'its master’s' : 'its own'} background`);
              },
              set areBackgroundGraphicsHidden(value: boolean) {
                writes.push(`${id}: ${value ? 'without' : 'with'} drawings`);
              },
            };
            return { ...slides[0], id, background };
          }),
        );
      },
    },
    sync: async () => {
      if (partial && writes.length) throw new Error('Simulated disconnected host after write');
    },
  };
  vi.stubGlobal('Office', { context: { requirements: { isSetSupported: () => true } } });
  vi.stubGlobal('PowerPoint', {
    run: async (fn: (c: typeof ctx) => unknown) => fn(ctx),
    InsertSlideFormatting: {
      keepSourceFormatting: 'KeepSourceFormatting',
      useDestinationTheme: 'UseDestinationTheme',
    },
  });
  return {
    access: createPresentationAccess(),
    writes,
    heading,
    footer,
    slides,
    presentation: ctx.presentation,
    partial: () => {
      partial = true;
    },
    insertTwo: () => {
      insertCount = 2;
    },
    unexportable: (id: string) => {
      unexportable = id;
    },
    files,
  };
}
afterEach(() => vi.unstubAllGlobals());

function backgroundFixture() {
  const f = office();
  const load = () => {};
  const picture = { isNullObject: true, transparency: 0, load };
  const setPictureOrTextureFill = vi.fn(({ transparency }: { transparency: number }) => {
    picture.isNullObject = false;
    picture.transparency = transparency;
  });
  const background = {
    isMasterBackgroundFollowed: true,
    load,
    fill: {
      load,
      getSolidFillOrNullObject: () => ({ isNullObject: true, load }),
      getPictureOrTextureFillOrNullObject: () => picture,
      setPictureOrTextureFill,
    },
  };
  Object.assign(f.slides[1], { background });
  return { ...f, background, setPictureOrTextureFill };
}

const gradient = {
  summary: '更换页面背景',
  changes: [],
  actions: [
    {
      kind: 'background' as const,
      slideId: 'b',
      fill: { kind: 'gradient' as const, from: '#FAF8F2', to: '#DEEAE3' },
    },
  ],
};

describe('PowerPoint task pane backgrounds', () => {
  it('applies a layout edit, reads again, then writes both gradient colors on the same slide', async () => {
    const f = backgroundFixture();
    await f.access.apply(await f.access.read('selected'), {
      summary: '调整标题位置',
      changes: [{ slideId: 'b', shapeId: 'title', top: 55 }],
    });
    const next = await f.access.read('selected');
    expect(next.slides[0].shapes[0].top).toBe(55);
    const data = new Uint8ClampedArray(256 * 4);
    const putImageData = vi.fn();
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue({
      createImageData: () => ({ data }),
      putImageData,
    } as unknown as CanvasRenderingContext2D);
    vi.spyOn(HTMLCanvasElement.prototype, 'toDataURL').mockReturnValue(
      'data:image/png;base64,cG5n',
    );
    const after = await f.access.apply(next, gradient);
    expect(putImageData).toHaveBeenCalledWith({ data }, 0, 0);
    expect([...data.slice(0, 4)]).toEqual([250, 248, 242, 255]);
    expect([...data.slice(512, 516)]).toEqual([236, 241, 234, 255]);
    expect([...data.slice(-4)]).toEqual([222, 234, 227, 255]);
    expect(f.setPictureOrTextureFill).toHaveBeenCalledWith({
      imageBase64: 'cG5n',
      transparency: 0,
    });
    expect(after.snapshot?.slides[0].background).toEqual({
      kind: 'image',
      imageId: 'office:b',
      transparency: 0,
    });
    expect(after.snapshot?.slides[0].shapes).toEqual(next.slides[0].shapes);
  });

  it('does not write any part of the proposal when a gradient cannot be rendered', async () => {
    const f = backgroundFixture();
    vi.spyOn(HTMLCanvasElement.prototype, 'getContext').mockReturnValue(null);
    await expect(
      f.access.apply(await f.access.read('selected'), {
        ...gradient,
        changes: [{ slideId: 'b', shapeId: 'title', text: '勿写入' }],
      }),
    ).rejects.toThrow('无法生成渐变背景');
    expect(f.writes).toEqual([]);
    expect(f.background.isMasterBackgroundFollowed).toBe(true);
    expect(f.setPictureOrTextureFill).not.toHaveBeenCalled();
  });

  it('preserves a supplied picture and verifies its transparency after writing', async () => {
    const f = backgroundFixture();
    const action = {
      kind: 'background' as const,
      slideId: 'b',
      fill: { kind: 'image' as const, imageId: 'picture', transparency: 35 },
    };
    const snap = await f.access.read('selected');
    const plan = { summary: '设为图片背景', changes: [], actions: [action] };
    const images = { picture: 'data:image/png;base64,dGVzdA==' };
    await expect(f.access.apply(snap, plan)).rejects.toThrow('工作副本');
    expect(f.setPictureOrTextureFill).not.toHaveBeenCalled();
    const result = await f.access.apply(snap, plan, images);
    expect(f.setPictureOrTextureFill).toHaveBeenCalledWith({
      imageBase64: 'dGVzdA==',
      transparency: 0.35,
    });
    expect(result.snapshot?.slides[0].background).toMatchObject({
      kind: 'image',
      transparency: 35,
    });
    f.setPictureOrTextureFill.mockImplementationOnce(() => {});
    action.fill.transparency = 50;
    await expect(f.access.apply(await f.access.read('selected'), plan, images)).rejects.toThrow(
      'PowerPoint 没有接受这些改动，页面没有变化。',
    );
  });
});

describe('native PowerPoint bridge transaction boundaries', () => {
  it('inserts the whole group after the selected second slide and preserves every following slide', async () => {
    const f = office();
    f.slides.push({ ...f.slides[0], id: 'd' }, { ...f.slides[0], id: 'e' });
    f.insertTwo();
    const target = await f.access.prepareInsert('selected');
    expect(target.afterSlideId).toBe('b');
    await f.access.insert('source', 2, target);
    expect(f.slides.map((s) => s.id)).toEqual(['a', 'b', 'inserted0', 'inserted1', 'c', 'd', 'e']);
  });
  it('rejects a changed, missing or ambiguous slide selection without writing', async () => {
    const f = office(),
      target = await f.access.prepareInsert('selected');
    f.presentation.getSelectedSlides.mockReturnValue({ items: [f.slides[0]], load: () => {} });
    await expect(f.access.insert('source', 1, target)).rejects.toThrow('选中页已变化');
    for (const items of [[], f.slides.slice(0, 2)]) {
      f.presentation.getSelectedSlides.mockReturnValue({ items, load: () => {} });
      await expect(f.access.prepareInsert('selected')).rejects.toThrow('只选中一页');
      await expect(f.access.insert('source', 1, target)).rejects.toThrow('只选中一页');
    }
    expect(f.writes).toEqual([]);
  });
  it('reads selected objects, recognizes 4:3 titles and preserves small footers', async () => {
    const f = office(),
      snap = await f.access.read('selected');
    expect(snap.size).toEqual({ width: 720, height: 540 });
    expect(snap.slides.map((s) => s.id)).toEqual(['b']);
    expect(snap.slides[0].shapes.map((s) => s.role)).toEqual(['title', 'footer']);
    expect(snap.selectedShapeIds).toEqual(['title']);
    expect(f.writes).toEqual([]);
  });
  it('changes the words of an object moved by hand since, and leaves it where it is', async () => {
    const f = office(),
      snap = await f.access.read('selected');
    f.heading.left += 1;
    const { left, differs } = await f.access.apply(snap, {
      summary: '改标题',
      changes: [{ slideId: 'b', shapeId: 'title', text: '更新概览' }],
    });
    expect([left, differs]).toEqual([[], []]);
    expect(f.heading.textFrame.textRange.text).toBe('更新概览');
    expect(f.heading.left).toBe(41);
    expect(f.writes).toEqual(['text']);
  });
  it('appends without reading selection or objects, even after unrelated objects change', async () => {
    const f = office();
    f.presentation.getSelectedSlides.mockImplementation(() => {
      throw new Error('Invalid selection');
    });
    f.presentation.getSelectedShapes.mockImplementation(() => {
      throw new Error('Invalid selection');
    });
    for (const slide of f.slides)
      slide.shapes.load = () => {
        throw new Error('Unsupported object');
      };
    const target = await f.access.prepareInsert();
    expect(target).toEqual({ slideIds: ['a', 'b', 'c'], size: { width: 720, height: 540 } });
    f.heading.left += 1;
    await f.access.insert('test', 1, target);
    expect(f.writes).toEqual(['insert']);
    expect(f.presentation.getSelectedSlides).not.toHaveBeenCalled();
    expect(f.presentation.getSelectedShapes).not.toHaveBeenCalled();
  });
  it.each(['order', 'size'] as const)(
    'rejects a changed deck %s before insertion',
    async (change) => {
      const f = office(),
        target = await f.access.prepareInsert();
      if (change === 'order') f.slides.reverse();
      else f.presentation.pageSetup.slideWidth = 960;
      await expect(f.access.insert('test', 1, target)).rejects.toThrow('尚未插入');
      expect(f.writes).toEqual([]);
    },
  );
  it('prepares an empty presentation without requiring a selected slide', async () => {
    const f = office();
    f.slides.length = 0;
    const target = await f.access.prepareInsert();
    expect(target.slideIds).toEqual([]);
    await f.access.insert('test', 1, target);
    expect(f.slides.map((slide) => slide.id)).toEqual(['inserted0']);
    expect(f.presentation.getSelectedSlides).not.toHaveBeenCalled();
  });
  it('writes allowed text/style changes, then verifies data against a fresh read', async () => {
    const f = office(),
      snap = await f.access.read('selected');
    await f.access.apply(snap, {
      summary: '更新标题',
      changes: [
        {
          slideId: 'b',
          shapeId: 'title',
          text: '季度经营概览',
          fontSize: 30,
          fontColor: '#28604A',
        },
      ],
    });
    const after = await f.access.read('all');
    expect(after.slides[1].shapes[0].text).toBe('季度经营概览');
    expect(after.slides[1].shapes[0].font?.size).toBe(30);
    expect(after.slides[1].shapes[1]).toEqual(snap.slides[0].shapes[1]);
    expect(after.slideIds).toEqual(['a', 'b', 'c']);
  });
  it('verifies the original page without binding the next edit to a newly selected page', async () => {
    const f = office();
    const snap = await f.access.read('selected');
    const oldSelection = f.presentation.getSelectedSlides();
    f.presentation.getSelectedSlides.mockImplementation(() => ({
      ...oldSelection,
      items: f.writes.length ? [f.slides[0]] : oldSelection.items,
    }));
    const next = await f.access.apply(snap, {
      summary: '修改已确认的标题',
      changes: [{ slideId: 'b', shapeId: 'title', text: '已应用标题' }],
    });
    expect(next).toEqual({ snapshot: undefined, left: [], differs: [] });
    expect((await f.access.read('all')).slides[1].shapes[0].text).toBe('已应用标题');
  });
  it.each(['getSelectedSlides', 'getSelectedShapes'] as const)(
    'verifies a write even when %s fails after sending, then reads the new selection',
    async (method) => {
      const f = office();
      const snap = await f.access.read('selected');
      f.presentation[method].mockImplementationOnce(() => {
        throw new Error('Selection temporarily unavailable');
      });
      await expect(
        f.access.apply(snap, {
          summary: '更新标题',
          changes: [{ slideId: 'b', shapeId: 'title', text: '第一轮' }],
        }),
      ).resolves.toEqual({ snapshot: undefined, left: [], differs: [] });
      f.presentation.getSelectedSlides.mockReturnValue({ items: [f.slides[2]], load: () => {} });
      f.presentation.getSelectedShapes.mockReturnValue({ items: [], load: () => {} });
      const next = await f.access.read('selected');
      expect(next.slides.map((s) => s.id)).toEqual(['c']);
      await f.access.apply(next, {
        summary: '更换目标页',
        changes: [{ slideId: 'c', shapeId: 'c-text', text: '第二轮' }],
      });
      expect(f.heading.textFrame.textRange.text).toBe('第一轮');
      expect(f.slides[2].shapes.items[0].textFrame.textRange.text).toBe('第二轮');
      expect(f.writes).toEqual(['text', 'text']);
    },
  );
  it('verifies an empty text frame and allows another change on that slide', async () => {
    const f = office();
    const result = await f.access.apply(await f.access.read('selected'), {
      summary: '清空页脚',
      changes: [{ slideId: 'b', shapeId: 'source', text: '' }],
    });
    expect(f.footer.textFrame.hasText).toBe(false);
    expect(result.differs).toEqual([]);
    expect(result.snapshot?.slides[0].shapes[1].text).toBeUndefined();
    await f.access.apply(await f.access.read('selected'), {
      summary: '调整标题',
      changes: [{ slideId: 'b', shapeId: 'title', bold: true }],
    });
    expect(f.writes).toEqual(['text', 'font:bold']);
  });
  it('does not accept a missing write as success when the selection also fails', async () => {
    const f = office();
    const snap = await f.access.read('selected');
    f.presentation.getSelectedSlides.mockImplementation(() => {
      throw new Error('Selection temporarily unavailable');
    });
    vi.spyOn(f.footer.textFrame.textRange, 'getSubstring').mockReturnValue({ text: '' });
    await expect(
      f.access.apply(snap, {
        summary: '清空页脚',
        changes: [{ slideId: 'b', shapeId: 'source', text: '' }],
      }),
    ).rejects.toThrow('PowerPoint 没有接受这些改动，页面没有变化。');
    expect(f.footer.textFrame.hasText).toBe(true);
  });
  it.each(['another slide', 'nothing'] as const)(
    'applies to the slide the proposal was made from when %s is selected by then',
    async (selection) => {
      const f = office();
      const snap = await f.access.read('selected');
      // While the model works, the person clicks elsewhere in PowerPoint.
      f.presentation.getSelectedSlides.mockReturnValue({
        items: selection === 'nothing' ? [] : [f.slides[0]],
        load: () => {},
      });
      f.presentation.getSelectedShapes.mockReturnValue({ items: [], load: () => {} });
      // The next request reads the slides again, so nothing binds to what is selected now.
      await expect(
        f.access.apply(snap, {
          summary: '修改已确认的标题',
          changes: [{ slideId: 'b', shapeId: 'title', text: '已应用标题' }],
        }),
      ).resolves.toEqual({ snapshot: undefined, left: [], differs: [] });
      const after = await f.access.read('all');
      expect(after.slides[1].shapes[0].text).toBe('已应用标题');
      expect(after.slides[0].shapes[0].text).toBe('页 a');
    },
  );
  it('refuses when the slide the proposal was made from was deleted', async () => {
    const f = office();
    const snap = await f.access.read('selected');
    // PowerPoint selects a neighbouring slide when the selected one is deleted.
    f.slides.splice(1, 1);
    f.presentation.getSelectedSlides.mockReturnValue({ items: [f.slides[0]], load: () => {} });
    await expect(
      f.access.apply(snap, {
        summary: '修改已确认的标题',
        changes: [{ slideId: 'b', shapeId: 'title', text: '已应用标题' }],
      }),
    ).rejects.toThrow(new Error('目标页面已经删除，请重新读取。'));
    expect(f.writes).toEqual([]);
  });

  it('reports possible partial application when Office fails after mutations begin', async () => {
    const f = office(),
      snap = await f.access.read('selected');
    f.partial();
    await expect(
      f.access.apply(snap, {
        summary: 'x',
        changes: [{ slideId: 'b', shapeId: 'title', fontSize: 30 }],
      }),
    ).rejects.toThrow('可能已应用部分改动');
    expect(f.writes).toEqual(['font:size']);
  });
  it('verifies appended IDs/count and detects ambiguous insertion results', async () => {
    const f = office();
    await f.access.insert('test', 1, await f.access.prepareInsert());
    expect(f.slides.map((s) => s.id)).toEqual(['a', 'b', 'c', 'inserted0']);
    const bad = office();
    bad.insertTwo();
    await expect(bad.access.insert('test', 1, await bad.access.prepareInsert())).rejects.toThrow(
      '不要直接重复插入',
    );
  });
  it('puts slides at the front when asked to', async () => {
    const host = office();
    await host.access.insert('data', 1, await host.access.prepareInsert(), null);
    expect(host.slides.map((s) => s.id)).toEqual(['inserted0', 'a', 'b', 'c']);
  });
  it('takes slides out, and puts them back where they were under new IDs', async () => {
    const host = office();
    const restore = await host.access.remove!(['a', 'b'], await host.access.read('all'));
    expect(host.writes).toEqual(['delete a', 'delete b']);
    expect(host.slides.map((s) => s.id)).toEqual(['c']);
    expect(await restore()).toEqual({ a: 'inserted0', b: 'inserted1' });
    expect(host.writes.slice(2)).toEqual([
      'insert file of a, in the design there',
      'insert file of b, in the design there',
    ]);
    expect(host.slides.map((s) => s.id)).toEqual(['inserted0', 'inserted1', 'c']);
  });
  it('brings the design of a slide along where the presentation has several', async () => {
    const host = office();
    host.slides[1].slideMaster.id = 'other';
    const restore = await host.access.remove!(['b'], await host.access.read('all'));
    await restore();
    // In the design of the slide before it, it would look different.
    expect(host.writes).toEqual(['delete b', 'insert file of b']);
  });
  it('gives slides what is behind them again, which PowerPoint drops in the design there', async () => {
    const host = office();
    const { files, writes } = host;
    const color = '<a:solidFill><a:srgbClr val="FFF4D6"/></a:solidFill>';
    const picture =
      '<a:blipFill><a:blip r:embed="rId2"><a:alphaModFix amt="70000"/></a:blip><a:stretch><a:fillRect/></a:stretch></a:blipFill>';
    files.set('a', slideFile('a', slideWith(color, ' showMasterSp="0"')));
    files.set('b', slideFile('b', slideWith(picture), PNG));
    const read = await host.access.read('all');
    await host.access.copy!('a', 'a', read);
    expect(writes.splice(0)).toEqual([
      'insert file of a, in the design there',
      ...['inserted0: its own background', 'inserted0: #FFF4D6', 'inserted0: without drawings'],
    ]);
    const restore = await host.access.remove!(['b'], read);
    writes.length = 0;
    await restore();
    expect(writes).toEqual([
      'insert file of b, in the design there',
      ...['inserted1: its own background', 'inserted1: picture true 0.3'],
    ]);
  });
  it('brings the design along where what is behind a slide can’t be set again', async () => {
    const host = office();
    const gradient =
      '<a:gradFill><a:gsLst><a:gs pos="0"/><a:gs pos="100000"/></a:gsLst></a:gradFill>';
    host.files.set('a', slideFile('a', slideWith(gradient)));
    await host.access.copy!('a', 'a', await host.access.read('all'));
    expect(host.writes).toEqual(['insert file of a']);
  });
  it('copies a slide exactly, to a place of its own', async () => {
    const host = office();
    const read = await host.access.read('all');
    await host.access.copy!('b', 'b', read);
    expect(host.writes).toEqual(['insert file of b, in the design there']);
    expect(host.slides.map((s) => s.id)).toEqual(['a', 'b', 'inserted0', 'c']);
    await host.access.copy!('b', null, read);
    expect(host.slides.map((s) => s.id)).toEqual(['inserted1', 'a', 'b', 'inserted0', 'c']);
    // Beside a slide of another design it brings its own along.
    host.slides.find((s) => s.id === 'b')!.slideMaster.id = 'other';
    await host.access.copy!('b', 'c', read);
    expect(host.writes.slice(-1)).toEqual(['insert file of b']);
    await expect(host.access.copy!('gone', 'a', read)).rejects.toThrow();
    expect(host.slides).toHaveLength(6);
  });
  it('puts texts on slides, and deletes only the object that is meant', async () => {
    const host = office();
    const read = await host.access.read('all');
    const box = {
      name: 'TrioBridge x',
      text: '1 / 3',
      left: 640,
      top: 500,
      width: 60,
      height: 24,
      fontSize: 12,
      fontColor: '#333333',
      bold: true,
      alignment: 'Right' as const,
    };
    await host.access.write!([{ slideId: 'a', box }], read);
    expect(host.writes[0]).toBe('text box on a');
    const made = host.slides[0].shapes.items.slice(-1)[0];
    expect(made).toMatchObject({
      name: 'TrioBridge x',
      left: 640,
      top: 500,
      width: 60,
      height: 24,
    });
    expect(made.textFrame).toMatchObject({ wordWrap: true, autoSizeSetting: 'AutoSizeNone' });
    const { font, paragraphFormat } = made.textFrame.textRange;
    expect(font).toMatchObject({ name: 'Arial', size: 12, color: '#333333', bold: true });
    expect(paragraphFormat.horizontalAlignment).toBe('Right');
    // Another object may have its place by now.
    const gone = (name: string) =>
      host.access.erase!([{ slideId: 'a', shapeId: made.id, name }], read);
    await expect(gone('Text a')).rejects.toThrow('对象已经变化');
    expect(host.slides[0].shapes.items).toContain(made);
    await gone('TrioBridge x');
    expect(host.slides[0].shapes.items).not.toContain(made);
  });
  it('takes nothing out that it couldn’t put back', async () => {
    const host = office();
    host.unexportable('b');
    const read = await host.access.read('all');
    await expect(host.access.remove!(['a', 'b'], read)).rejects.toThrow();
    expect(host.slides.map((s) => s.id)).toEqual(['a', 'b', 'c']);
    // What was made here needn't come back.
    await host.access.discard!(['a', 'b'], read);
    expect(host.slides.map((s) => s.id)).toEqual(['c']);
  });
  it('reorders the whole deck and verifies IDs independently of the old indexes', async () => {
    const f = office(),
      snap = await f.access.read('all');
    await f.access.apply(snap, { summary: '页序', changes: [], slideOrder: ['c', 'a', 'b'] });
    expect(f.slides.map((s) => s.id)).toEqual(['c', 'a', 'b']);
  });
});

describe('what the task pane adds for slides made again', () => {
  const rows = [
    ['季度', '营收'],
    ['Q1', '10 万元'],
  ];
  const THEME: Record<string, string> = {
    Accent1: '#4472C4',
    Accent2: '#ED7D31',
    Accent3: '#A5A5A5',
    Accent4: '#FFC000',
    Accent5: '#5B9BD5',
    Accent6: '#70AD47',
    Light1: '#FFFFFF',
    Dark1: '#000000',
  };
  function stub({ broken = '', noTheme = false } = {}) {
    let queue: (() => void)[] = [];
    const table = (id: string) => ({
      id,
      type: 'Table',
      getTable: () => {
        const result = { values: undefined as string[][] | undefined, load: () => {} };
        queue.push(() => {
          if (id === broken) throw new Error('合并单元格无法读取');
          result.values = rows;
        });
        return result;
      },
    });
    const slide = {
      id: 'b',
      shapes: { items: [{ id: 'x', type: 'TextBox' }, table('t1'), table('t2')], load: () => {} },
      themeColorScheme: {
        getThemeColor: (name: string) => {
          const result = { value: '' };
          queue.push(() => {
            if (noTheme) throw new Error('GeneralException');
            result.value = THEME[name];
          });
          return result;
        },
      },
    };
    const getItem = vi.fn((id: string) => ({ ...slide, id }));
    const ctx = {
      presentation: { slides: { getItem } },
      sync: async () => {
        const work = queue;
        queue = [];
        work.forEach((run) => run());
      },
    };
    vi.stubGlobal('Office', {
      context: {
        requirements: {
          isSetSupported: () => true,
        },
      },
    });
    vi.stubGlobal('PowerPoint', {
      run: async (work: (c: typeof ctx) => unknown) => work(ctx),
      InsertSlideFormatting: {},
    });
    return { access: createPresentationAccess(), getItem };
  }
  const read = {} as never;

  it('reads the cells of each table and the colours of the theme', async () => {
    const { access, getItem } = stub();
    expect(await access.details!(read, ['b'])).toEqual({
      tables: [
        { slideId: 'b', shapeId: 't1', rows },
        { slideId: 'b', shapeId: 't2', rows },
      ],
      colors: {
        accents: ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'],
        light: '#FFFFFF',
        dark: '#000000',
      },
    });
    expect(getItem).toHaveBeenCalledWith('b');
  });

  it('leaves out a table it can’t read, and colours it can’t name', async () => {
    const { access } = stub({ broken: 't1', noTheme: true });
    expect(await access.details!(read, ['b'])).toEqual({
      tables: [{ slideId: 'b', shapeId: 't2', rows }],
    });
  });

  it('finds speaker notes in the files of the slides', async () => {
    const files: Record<string, string> = {
      a: slideFile(box('body', `<a:p>${run('停一下。')}</a:p>`)),
      b: slideFile(),
    };
    stub();
    vi.stubGlobal('PowerPoint', {
      run: async (work: (ctx: unknown) => unknown) =>
        work({
          presentation: {
            slides: {
              getItem: (id: string) => ({ exportAsBase64: () => ({ value: files[id] }) }),
            },
          },
          sync: async () => {},
        }),
      InsertSlideFormatting: {},
    });
    const { notes } = createPresentationAccess();
    expect(await notes!(read, ['a', 'b'])).toEqual({ a: '停一下。' });
  });

  it('is not offered by a PowerPoint that can’t read tables', () => {
    vi.stubGlobal('Office', {
      context: {
        requirements: { isSetSupported: (_set: string, wanted: string) => wanted < '1.8' },
      },
    });
    expect(createPresentationAccess().details).toBeUndefined();
  });
});
