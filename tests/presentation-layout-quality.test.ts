import { describe, expect, it, vi } from 'vitest';
import { createElement } from 'react';
import { render, screen, waitFor } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { PresentationEdit } from '../src/components/PresentationEdit';
import { createDemoPresentation } from '../src/office/presentation-demo';
import Pptx from 'pptxgenjs';
import { optimizeLayout, swapPictureColumns } from '../src/presentation/layout-optimization';
import { bytes64, nodes, OfficePackage, P, unpack } from '../src/presentation/package-xml';
import { PptxWorkingCopy } from '../src/presentation/pptx-editor';
import type { PresentationSnapshot, ShapeState } from '../src/presentation/types';

const page = { width: 960, height: 540 };
function snapshot(shapes: ShapeState[]): PresentationSnapshot {
  return {
    slides: [{ id: 's', index: 0, title: '案例', shapes }],
    slideIds: ['s'],
    size: page,
    scope: 'selected',
    selectedShapeIds: [],
    skipped: 0,
  };
}
function text(id: string, left: number, top: number, type = 'TextBox'): ShapeState {
  return { id, name: id, type, left, top, width: 240, height: 40, text: id, role: 'body' };
}
function object(
  id: string,
  type: string,
  left: number,
  top: number,
  width: number,
  height: number,
): ShapeState {
  return { id, name: id, type, left, top, width, height };
}

async function presentationFixture() {
  const deck = new Pptx();
  deck.layout = 'LAYOUT_WIDE';
  const slides = ['作业可靠性', '节约调试时间', '控制页'].map((heading, i) => {
    const slide = deck.addSlide();
    slide.addText(heading, { x: 0.7, y: 0.35, w: 8, h: 0.6, objectName: 'Title', fontSize: 30 });
    slide.addText('资料来源：运行记录', {
      x: 0.7,
      y: 7,
      w: 6,
      h: 0.2,
      objectName: 'Footer',
      fontSize: 9,
    });
    slide.addNotes('保留讲者备注 ' + (i + 1));
    return slide;
  });
  const box = (left: number, top: number, height: number, name: string) => ({
    x: left / 72,
    y: top / 72,
    w: 240 / 72,
    h: height / 72,
    objectName: name,
    fontFace: 'Arial',
    fontSize: 18,
  });
  // The layers are deliberately in a different order from the visual rows.
  slides[0].addText('返回业务侧验证', box(51, 181, 38, 'row3'));
  slides[0].addText('检查失败路径', box(62, 137, 38, 'row2'));
  slides[0].addText(
    [
      { text: '识别风险', options: { color: '0050FF' } },
      { text: '并设计改进', options: { color: '323232' } },
    ],
    box(50, 110, 38, 'row1'),
  );
  slides[0].addChart(
    deck.ChartType.bar,
    [{ name: '成功率', labels: ['修改前', '修改后'], values: [85, 98] }],
    { x: 6, y: 1.2, w: 6, h: 4.5 },
  );
  slides[1].addText('接收任务', box(50, 110, 40, 'step1'));
  slides[1].addText('执行辅助检查', box(62, 162, 40, 'step2'));
  slides[1].addText('验证结果', box(50, 231, 40, 'step3'));
  slides[1].addText('右侧说明', { ...box(785, 150, 40, 'overflow'), w: 210 / 72 });
  slides[2].addText('规则摘要', box(50, 100, 40, 'aligned1'));
  slides[2].addText('适用范围', box(50, 160, 40, 'aligned2'));
  slides[2].addTable(
    [
      [{ text: '域' }, { text: '状态' }],
      [{ text: '调试' }, { text: '完成' }],
    ],
    { x: 6, y: 2, w: 5, h: 1 },
  );
  return bytes64((await deck.write({ outputType: 'base64' })) as string);
}

describe('existing slide layout repair', () => {
  it.each([
    ['PowerPoint JS', 'TextBox', 'Placeholder', 'GeometricShape', 'Image'],
    [
      'Mac JXA',
      'shape type text box',
      'shape type place holder',
      'shape type auto',
      'shape type picture',
    ],
    ['Windows COM', '17', '14', '1', '13'],
    ['PPTX', 'Shape', 'Shape', 'Shape', 'Image'],
  ])(
    'aligns and separates editable text and swaps pictures with attached bullets in %s',
    (_host, t, ph, geom, image) => {
      const first = text('a', 50, 110, t),
        second = text('b', 61, 139, ph);
      const snap = snapshot([second, first, text('overflow', 770, 300, geom)]);
      expect(optimizeLayout(snap).changes).toEqual([
        { slideId: 's', shapeId: 'b', left: 50, top: 156 },
        { slideId: 's', shapeId: 'overflow', left: 720 },
      ]);
      const pic = object('pic', image, 540, 100, 350, 200),
        bullet = object('bullet', geom, 35, 122, 8, 8);
      const pair = snapshot([pic, first, bullet]);
      expect(swapPictureColumns(pair).changes).toEqual([
        { slideId: 's', shapeId: 'pic', left: 70 },
        { slideId: 's', shapeId: 'a', left: 685 },
        { slideId: 's', shapeId: 'bullet', left: 670 },
      ]);
    },
  );

  it('protects captions on photos, footers, logos, separate bullets and established section breaks', () => {
    const shapes = [
      object('photo', 'Image', 0, 80, 350, 190),
      text('caption', 50, 110),
      text('caption2', 61, 141),
      text('bullet1', 52, 300),
      text('bullet2', 62, 332),
      object('mark1', 'GeometricShape', 38, 308, 7, 7),
      object('mark2', 'GeometricShape', 48, 341, 7, 7),
      { ...text('logo', 750, 10), name: '公司徽标' },
      { ...text('f', -4, 470), role: 'footer' as const },
      text('summary', 480, 110),
      text('detail', 480, 154),
      text('new-section', 480, 226),
    ];
    expect(optimizeLayout(snapshot(shapes)).changes).toEqual([]);
  });

  it.each(['Table', 'Chart', 'SmartArt', 'Group', 'shape type table', '19'])(
    'keeps text and pictures out of an existing %s',
    (type) => {
      const barrier = object('barrier', type, 40, 182, 280, 26);
      expect(
        optimizeLayout(snapshot([text('a', 50, 110), text('b', 50, 139), barrier])).changes,
      ).toEqual([{ slideId: 's', shapeId: 'a', top: 93 }]);
      const pinnedAbove = object('top barrier', type, 40, 70, 280, 36);
      expect(
        optimizeLayout(snapshot([text('a', 50, 110), text('b', 50, 139), barrier, pinnedAbove]))
          .changes,
      ).toEqual([]);
      const picture = object('picture', 'Image', 540, 100, 350, 200);
      expect(swapPictureColumns(snapshot([text('a', 50, 110), picture, barrier])).changes).toEqual(
        [],
      );
    },
  );

  it('opens a PPTX, previews the chosen slide, confirms and exports the corrected copy through the editing panel', async () => {
    const user = userEvent.setup();
    const original = await presentationFixture();
    const before = await new PptxWorkingCopy(original).read();
    const host = createDemoPresentation(vi.fn());
    host.capabilities.create = true;
    const create = vi.spyOn(host, 'create').mockResolvedValue(undefined);
    const request = vi.fn(),
      notify = vi.fn();
    render(
      createElement(PresentationEdit, {
        access: host,
        // 工作副本 opens the file; 页面工具 edits the open presentation.
        target: 'copy',
        context: { materials: [], includeImages: false },
        demo: false,
        busy: false,
        notify,
        request,
        modelStamp: '',
        run: async (_label, work) => work(new AbortController().signal),
      }),
    );
    await user.upload(
      screen.getByLabelText('打开 PPTX 工作副本'),
      new File([Uint8Array.from(original).buffer], '案例.pptx'),
    );
    await user.click(await screen.findByRole('button', { name: '优化布局' }));
    await user.selectOptions(screen.getByLabelText('布局范围'), before.slideIds[1]);
    await user.click(screen.getByRole('button', { name: '预览布局改动' }));
    await user.click(await screen.findByRole('button', { name: '应用所选 2 项改动' }));
    await waitFor(() => expect(notify).toHaveBeenCalledWith(expect.stringContaining('改动已应用')));
    await user.click(screen.getByRole('button', { name: '在 PowerPoint 打开副本' }));
    await waitFor(() => expect(create).toHaveBeenCalledTimes(1));
    const after = await new PptxWorkingCopy(bytes64(create.mock.calls[0][0])).read();
    expect(after.slides[0]).toEqual(before.slides[0]);
    expect(after.slides[2]).toEqual(before.slides[2]);
    expect(after.slides[1].shapes.find((s) => s.name === 'step2')).toMatchObject({
      left: 50,
      top: 170.5,
      text: '执行辅助检查',
    });
    expect(after.slides[1].shapes.find((s) => s.name === 'overflow')).toMatchObject({
      left: 750,
      width: 210,
    });
    expect(request).not.toHaveBeenCalled();
  });

  it('preserves notes, charts, formatted text, object dimensions, untouched slides and slide order on save and reopen', async () => {
    const original = await presentationFixture(),
      working = new PptxWorkingCopy(original);
    const before = await working.read(),
      plan = optimizeLayout(before);
    expect(plan.changes).toHaveLength(5);
    await working.apply(before, plan);
    const saved = new Uint8Array(await (await working.backup()).arrayBuffer());
    const after = await new PptxWorkingCopy(saved).read();
    const xy = (slide: number, names: string[]) =>
      names.map((name) => {
        const s = after.slides[slide].shapes.find((shape) => shape.name === name)!;
        return [s.left, s.top];
      });
    expect(xy(0, ['row1', 'row2', 'row3'])).toEqual([
      [51, 99],
      [51, 143],
      [51, 187],
    ]);
    expect(xy(1, ['step1', 'step2', 'step3', 'overflow'])).toEqual([
      [50, 110],
      [50, 170.5],
      [50, 231],
      [750, 150],
    ]);
    expect(after.slideIds).toEqual(before.slideIds);
    expect(after.slides[2]).toEqual(before.slides[2]);
    const withoutPosition = (s: ShapeState) => {
      const { left, top, ...rest } = s;
      return rest;
    };
    for (const [index, s] of after.slides.entries())
      expect(s.shapes.map(withoutPosition)).toEqual(
        before.slides[index].shapes.map(withoutPosition),
      );
    expect(optimizeLayout(after).changes).toEqual([]);
    // The user may accept just one checkbox. No individual move should increase overlap.
    for (const change of plan.changes) {
      const states = before.slides.find((s) => s.id === change.slideId)!.shapes;
      const shape = states.find((s) => s.id === change.shapeId)!;
      const area = (a: ShapeState, b: ShapeState) =>
        Math.max(0, Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left)) *
        Math.max(0, Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top));
      for (const other of states.filter((s) => s.id !== shape.id)) {
        expect(area({ ...shape, ...change }, other)).toBeLessThanOrEqual(area(shape, other) + 1);
      }
    }

    const src = new OfficePackage(unpack(original)),
      dst = new OfficePackage(unpack(saved));
    expect(Object.keys(dst.files).sort()).toEqual(Object.keys(src.files).sort());
    const changedSlides = ['ppt/slides/slide1.xml', 'ppt/slides/slide2.xml'];
    for (const path of Object.keys(src.files)) {
      if (changedSlides.includes(path)) {
        const textBodies = (pkg: OfficePackage) =>
          nodes(pkg.doc(path), P, 'txBody').map((el) => new XMLSerializer().serializeToString(el));
        expect(textBodies(dst)).toEqual(textBodies(src));
      } else expect(dst.files[path], path).toEqual(src.files[path]);
    }
    expect(Object.keys(src.files).some((name) => /^ppt\/charts\/chart\d+\.xml$/.test(name))).toBe(
      true,
    );
    expect(Object.keys(src.files)).toContain('ppt/notesSlides/notesSlide1.xml');
    expect(Object.keys(src.files).some((name) => name.endsWith('.xlsx'))).toBe(true);
  });
});
