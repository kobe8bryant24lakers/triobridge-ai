import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { setUiLanguage } from '../src/i18n';
import { DEFAULT_THEME, STANDARD, WIDE } from '../src/presentation/render';
import {
  layoutSlide,
  lineCount,
  sectionNumber,
  type SceneElement,
} from '../src/presentation/slide-scene';
import type {
  DeckContent,
  DeckSlide,
  PageSize,
  PresentationTheme,
} from '../src/presentation/types';
import { renderContext, renderDeckFixture } from './render-fixture';
import { stressDecks, stressNewTypes } from './render-stress-fixture';

type TextElement = Extract<SceneElement, { kind: 'text' }>;
const isText = (element: SceneElement): element is TextElement => element.kind === 'text';
type Box = SceneElement['box'];
const overlaps = (a: Box, b: Box) =>
  Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > 1e-6 &&
  Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > 1e-6;
const lay = (page: DeckSlide, size: PageSize = WIDE, theme: PresentationTheme = DEFAULT_THEME) =>
  layoutSlide(page, 1, 8, renderContext, theme, size).elements.filter(isText);
const slide = (layout: DeckSlide['layout'], title: string): DeckSlide => ({
  title,
  layout,
  notes: '',
  sources: [],
});

beforeEach(() => setUiLanguage('zh-CN'));
afterEach(() => setUiLanguage('zh-CN'));

describe('every generated slide', () => {
  // The fixture decks hold every layout; each slide is laid out in all three styles at both sizes.
  it('names exactly one box its title', () => {
    const wrong: string[] = [];
    for (const lang of ['zh', 'en'] as const) {
      setUiLanguage(lang === 'en' ? 'en' : 'zh-CN');
      const decks: Record<string, DeckContent> = {
        ...(lang === 'zh' ? { fixture: renderDeckFixture } : {}),
        [`stress-${lang}`]: stressDecks[lang],
        [`new-${lang}`]: stressNewTypes[lang],
      };
      for (const [deck, content] of Object.entries(decks))
        for (const style of ['classic', 'bold', 'minimal'] as const)
          for (const size of [WIDE, STANDARD])
            content.slides.forEach((page, index) => {
              const { elements } = layoutSlide(
                page,
                index,
                content.slides.length,
                renderContext,
                { ...DEFAULT_THEME, style },
                size,
                sectionNumber(content.slides, index),
              );
              const titles = elements.filter(
                (e) => isText(e) && e.name === 'TrioBridge Title',
              ).length;
              if (titles !== 1)
                wrong.push(
                  `${deck} ${style} ${size.width}×${size.height} slide ${index + 1} (${page.layout}): ${titles} titles`,
                );
            });
    }
    expect(wrong).toEqual([]);
  });
});

describe('big metric values', () => {
  const page: DeckSlide = {
    ...slide('metrics', '三场活动，共 72 人次参与'),
    metrics: [
      { label: '活动场次', value: '3', detail: '每场一次练习' },
      { label: '参与人次', value: '72', detail: '18 + 24 + 30' },
      { label: '回收反馈', value: '50', detail: '12 + 16 + 22' },
    ],
  };

  it('are content, so only the slide title is named a title', () => {
    for (const size of [WIDE, STANDARD]) {
      const texts = lay(page, size);
      expect(texts.filter((e) => e.name === 'TrioBridge Title').map((e) => e.text)).toEqual([
        page.title,
      ]);
      const value = texts.find((e) => e.text === '72')!;
      expect(value.fontSize).toBeGreaterThanOrEqual(28);
      expect(value.name).toBe('TrioBridge Content');
    }
  });

  it('keep the heading font', () => {
    const theme = { ...DEFAULT_THEME, font: 'Arial', headingFont: 'Georgia' };
    const value = lay(page, WIDE, theme).find((e) => e.text === '72')!;
    expect(value.fontFace).toBe('Georgia');
  });
});

describe('two-column headings', () => {
  // 32 characters, the longest a column heading may be, so neither fits on one line.
  const headings = [
    '下次活动延长小组练习时间并调整分组方式，让每位学员都有充分的练习机会',
    '活动结束后统一发送复习材料与练习答案，并在一周后收集学员的反馈意见表',
  ].map((heading) => heading.slice(0, 32));
  const page: DeckSlide = {
    ...slide('twoColumn', '下一次工作坊的两项调整'),
    columns: headings.map((heading) => ({
      heading,
      bullets: ['延长小组练习时间', '活动后发送复习材料'],
    })),
  };

  it('get boxes tall enough for every line, so they never shrink', () => {
    for (const size of [WIDE, STANDARD]) {
      const texts = lay(page, size);
      for (const heading of headings) {
        const box = texts.find((e) => e.text === heading)!;
        const lines = lineCount(heading, box.fontSize, 0.9 * box.box.w * 72);
        expect(lines, `${heading} at ${size.width}`).toBeGreaterThan(1);
        expect(box.box.h * 72, `${heading} at ${size.width}`).toBeGreaterThanOrEqual(
          lines * box.fontSize * 1.2,
        );
      }
    }
  });

  it('keep their lists below them, level across both columns', () => {
    for (const size of [WIDE, STANDARD]) {
      const texts = lay(page, size);
      const boxes = headings.map((heading) => texts.find((e) => e.text === heading)!);
      const lists = texts.filter((e) => e.list);
      expect(lists).toHaveLength(2);
      lists.forEach((list, i) => {
        expect(overlaps(list.box, boxes[i].box), `column ${i + 1} at ${size.width}`).toBe(false);
        expect(list.box.y).toBeGreaterThanOrEqual(boxes[i].box.y + boxes[i].box.h);
      });
      expect(lists[0].box.y).toBeCloseTo(lists[1].box.y, 6);
      expect(boxes[0].box.h).toBeCloseTo(boxes[1].box.h, 6);
    }
  });

  it('keep the one-line layout when the headings fit one line', () => {
    const short: DeckSlide = {
      ...page,
      columns: [
        { heading: '延长练习', bullets: ['每组多 15 分钟'] },
        { heading: '发送材料', bullets: ['活动后当天发送'] },
      ],
    };
    const heading = lay(short).find((e) => e.text === '延长练习')!;
    // 0.09 of the page height, as before.
    expect(heading.box.h).toBeCloseTo((0.09 * WIDE.height) / 72, 6);
    expect(heading.fontSize).toBe(24);
  });
});
