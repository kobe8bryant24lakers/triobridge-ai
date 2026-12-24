import { act } from '@testing-library/react';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import {
  chartSource,
  isTextReadError,
  readSlides,
  slideSource,
  slidesLabel,
  slidesText,
  writtenSource,
} from '../src/components/assistant/powerpoint/read';
import { setUiLanguage } from '../src/i18n';
import { NO_SELECTION, NO_TEXT_SELECTION } from '../src/office/bridge';
import { createDemoPresentation } from '../src/office/presentation-demo';
import { DEFAULT_THEME } from '../src/presentation/design-themes';
import type { MaterialContext, PresentationSnapshot } from '../src/presentation/types';

beforeEach(() => act(() => setUiLanguage('zh-CN')));

describe('reading slides for a slide change', () => {
  it('labels what was read in both languages', async () => {
    const access = createDemoPresentation(vi.fn());
    const selected = await access.read('selected');
    const all = await access.read('all');
    expect(slidesLabel(selected)).toBe('选中的 1 页 · 4 个对象');
    expect(slidesLabel(all)).toBe('整份 3 页 · 12 个对象');
    act(() => setUiLanguage('en'));
    expect(slidesLabel(selected)).toBe('1 selected slide · 4 objects');
    expect(slidesLabel(all)).toBe('Whole deck, 3 slides · 12 objects');
  });

  it('reads the scope the words ask for, and fails when no slides come back', async () => {
    const access = createDemoPresentation(vi.fn());
    const read = vi.spyOn(access, 'read');
    expect((await readSlides(access, '第 2 页标题改短')).scope).toBe('all');
    expect(read).toHaveBeenLastCalledWith('all');
    expect((await readSlides(access, '更简洁')).scope).toBe('selected');
    read.mockResolvedValueOnce({ ...(await access.read('selected')), slides: [] });
    await expect(readSlides(access, '更简洁')).rejects.toThrow('请在左侧缩略图中选中至少一页。');
    await expect(
      readSlides({ ...access, capabilities: { ...access.capabilities, read: false } }, '更简洁'),
    ).rejects.toThrow('当前 PowerPoint 版本无法读取页面对象');
    await expect(readSlides(undefined, '更简洁')).rejects.toThrow('当前 PowerPoint 版本');
  });

  it("slidesText lists each slide's number, title and text, skipping the title's repeat", () => {
    const shape = (id: string, text?: string) => ({
      id,
      name: id,
      type: 'GeometricShape',
      left: 0,
      top: 0,
      width: 100,
      height: 40,
      text,
    });
    const read: PresentationSnapshot = {
      scope: 'selected',
      slides: [
        {
          id: 's1',
          index: 0,
          title: '季度回顾',
          shapes: [
            shape('t', '季度回顾'),
            shape('b', '  收入增长 12%  '),
            shape('e', '   '),
            shape('p'),
            shape('c', '客户满意度 92%'),
          ],
        },
        { id: 's3', index: 2, title: '', shapes: [shape('n', '下一步：扩大试点')] },
      ],
      slideIds: ['s1', 's3'],
      selectedShapeIds: [],
      size: null,
      skipped: 0,
    };
    expect(slidesText(read)).toBe(
      '第 1 页：季度回顾\n收入增长 12%\n客户满意度 92%\n\n第 3 页\n下一步：扩大试点',
    );
    act(() => setUiLanguage('en'));
    expect(slidesText(read)).toBe(
      'Slide 1: 季度回顾\n收入增长 12%\n客户满意度 92%\n\nSlide 3\n下一步：扩大试点',
    );
  });

  it('knows a text read that found no text selected', () => {
    expect(isTextReadError(new Error(NO_SELECTION))).toBe(true);
    expect(isTextReadError(new Error(NO_TEXT_SELECTION))).toBe(true);
    expect(isTextReadError(new Error('当前 Office 无法读取选区。可将内容粘贴到输入框。'))).toBe(
      false,
    );
    expect(isTextReadError(NO_SELECTION)).toBe(false);
  });
});

describe('the data a chart is made from', () => {
  const files: MaterialContext = {
    materials: [
      { id: 'm1', name: 'notes.md', kind: 'text', text: '笔记', tables: [] },
      {
        id: 'm2',
        name: 'sales.xlsx',
        kind: 'spreadsheet',
        text: '',
        tables: [
          { id: 'm2-t1', name: 'sales.xlsx · 收入', headers: ['月', '收入'], rows: [['1月', '1']] },
        ],
      },
    ],
    includeImages: false,
  };
  const none: MaterialContext = { materials: [], includeImages: false };

  it('takes pasted data first, labelled with its rows in both languages', () => {
    const found = chartSource('Month,Sales\nJan,120\nFeb,150', files)!;
    expect(found).toMatchObject({ source: 'paste', pasted: 'Month,Sales\nJan,120\nFeb,150' });
    expect(found.label!()).toBe('粘贴的数据 · 2 行');
    act(() => setUiLanguage('en'));
    expect(found.label!()).toBe('Pasted data · 2 rows');
  });

  it("then the files' first table, by its name", () => {
    const found = chartSource('  ', files)!;
    expect(found).toMatchObject({ source: 'm2-t1', pasted: '' });
    expect(found.label!()).toBe('sales.xlsx · 收入');
    // Pasted text that isn't a table gives way to a file's table.
    expect(chartSource('只有一行文字', files)).toMatchObject({ source: 'm2-t1' });
  });

  it('has no table in prose, or without anything', () => {
    expect(chartSource('', none)).toBeUndefined();
    expect(chartSource('一季度 10 万元，二季度 12 万元', none)).toBeUndefined();
  });

  it('else takes the request and what was added to it as text', () => {
    const yes = vi.fn(() => true);
    const typed = writtenSource('Q1 10、Q2 12', ' ', none, yes)!;
    expect(yes).toHaveBeenLastCalledWith('Q1 10、Q2 12');
    expect(typed).toMatchObject({ source: 'paste', pasted: '' });
    // Nothing was read, so the message has nothing to say about it.
    expect(typed.label).toBeUndefined();
    expect(typed.text).toMatchObject({ context: { materials: [] }, citable: false });
    expect(typed.text!.name()).toBe('你的要求');
    const added = writtenSource('画成图', '一季度 10', files, yes)!;
    expect(yes).toHaveBeenLastCalledWith('画成图\n一季度 10\n笔记');
    expect(added.label!()).toBe('粘贴的文字 · notes.md');
    expect(added.text!.name()).toBe('粘贴的文字、notes.md');
    expect(added.text!.citable).toBe(false);
    expect(writtenSource('画成图', '', files, yes)!.text!.citable).toBe(true);
    act(() => setUiLanguage('en'));
    expect(typed.text!.name()).toBe('your request');
    expect(added.text!.name()).toBe('the pasted text, notes.md');
    expect(writtenSource('画成图', '一季度', none, () => false)).toBeUndefined();
  });

  it('gives a chart taken from a slide the look of that slide', async () => {
    const access = createDemoPresentation(vi.fn());
    const read = await access.read('selected');
    const [first] = read.slides;
    const styled: PresentationSnapshot = {
      ...read,
      slides: [
        {
          ...first,
          background: { kind: 'solid', color: '#14202E' },
          shapes: [
            ...first.shapes.map((shape) => ({
              ...shape,
              font: { name: '微软雅黑', size: 18, color: '#F2F5F9', bold: false },
            })),
            {
              ...first.shapes[0],
              id: 'foot',
              name: '页脚占位符 4',
              role: 'footer' as const,
              text: '内部资料 · 2026',
            },
          ],
        },
      ],
    };
    const colors = {
      accents: ['#FF8F5C', '#4ECDC4', '#FFD166'],
      light: '#FFFFFF',
      dark: '#14202E',
    };
    expect(slideSource(styled, { tables: [], colors })!.text!.look).toMatchObject({
      font: '微软雅黑',
      ink: '#F2F5F9',
      background: '#14202E',
      accent: '#FF8F5C',
      secondary: '#4ECDC4',
      palette: ['#FFD166'],
      footer: '内部资料 · 2026',
    });
    // PowerPoint may not tell its colours, and a slide may have no words at the bottom.
    expect(slideSource(read)!.text!.look).toMatchObject({
      accent: DEFAULT_THEME.accent,
      footer: '',
    });
    // Figures in the request come from no slide, so the chart has no look to take.
    expect(writtenSource('Q1 10、Q2 12', '', none, () => true)!.text!.look).toBeUndefined();
  });

  it('or the slides just read, and remembers where they are', async () => {
    const access = createDemoPresentation(vi.fn());
    const one = slideSource(await access.read('selected'))!;
    expect(one.label!()).toBe('选中的第 1 页');
    expect(one.text!.slide).toEqual({ id: 'demo-1', index: 0 });
    expect(one.text!.context.materials[0].text).toContain('24 小时缩短至 8 小时');
    const all = slideSource(await access.read('all'))!;
    expect([all.label!(), all.text!.slide]).toEqual(['整份演示稿', undefined]);
    act(() => setUiLanguage('en'));
    expect([one.label!(), one.text!.name()]).toEqual(['Selected slide 1', 'selected slide 1']);
    expect([all.label!(), all.text!.name()]).toEqual(['Whole deck', 'the whole deck']);
    // A slide of pictures has no text to take figures from.
    const read = await access.read('selected');
    const pictures = {
      ...read,
      slides: read.slides.map((slide) => ({
        ...slide,
        shapes: slide.shapes.map((shape) => ({ ...shape, text: undefined })),
      })),
    };
    expect(slideSource(pictures)).toBeUndefined();
  });
});
