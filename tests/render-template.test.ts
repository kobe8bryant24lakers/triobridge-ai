import { beforeAll, describe, expect, it } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { DEFAULT_THEME, WIDE, renderDeck } from '../src/presentation/render';
import { readTemplateTheme } from '../src/presentation/template-theme';
import { contrast } from '../src/presentation/design-themes';
import { bytes64 } from '../src/presentation/package-xml';
import { setUiLanguage } from '../src/i18n';
import type { DeckContent, PresentationTheme } from '../src/presentation/types';
import { renderContext, renderDeckFixture } from './render-fixture';
import { templateBytes } from './template-fixture';

let theme: PresentationTheme;
const files = async (deck: DeckContent, use = theme) =>
  unzipSync(bytes64(await renderDeck(deck, renderContext, use, WIDE)));

beforeAll(async () => {
  setUiLanguage('zh-CN');
  theme = (await readTemplateTheme(new Blob([await templateBytes()]), '公司模板', DEFAULT_THEME))
    .theme;
});

describe('decks built on a template theme', () => {
  it('write the template fonts and title colour into the slides', async () => {
    const slide = strFromU8((await files(renderDeckFixture))['ppt/slides/slide2.xml']);
    expect(slide).toContain('typeface="思源黑体"');
    expect(slide).toContain('typeface="微软雅黑"');
    expect(slide).toContain('<a:srgbClr val="1F2937"/>');
  });

  it('colour chart points from the palette and label them in the East Asian font', async () => {
    const deck: DeckContent = {
      title: '营收',
      slides: [
        {
          title: '营收构成',
          layout: 'chart',
          chart: { type: 'pie', tableId: 'm1-t1', category: 0, series: [1] },
          notes: '',
          sources: ['m1'],
        },
      ],
    };
    const parts = await files(deck);
    const chart = strFromU8(
      parts[Object.keys(parts).find((p) => /^ppt\/charts\/chart\d+\.xml$/.test(p))!],
    );
    expect(chart).toContain('2E8B57');
    expect(chart).toContain('typeface="微软雅黑"');
  });

  it('keep every text run readable with a light accent and title colour', async () => {
    const light = { ...theme, accent: '#FFE066', titleInk: '#FFE066' };
    const parts = await files(renderDeckFixture, light);
    const unreadable: string[] = [];
    for (const [path, bytes] of Object.entries(parts)) {
      if (!/^ppt\/slides\/slide\d+\.xml$/.test(path)) continue;
      for (const [, value] of strFromU8(bytes).matchAll(
        /<a:rPr[^>]*>\s*<a:solidFill><a:srgbClr val="([0-9A-F]{6})"\/>/g,
      ))
        if (contrast('#' + value, light.background) < 4.5) unreadable.push(`${path} ${value}`);
    }
    expect(unreadable).toEqual([]);
  });

  it('reject a frame outside the page', async () => {
    for (const content of [
      { x: 0, y: 0, w: 0, h: 1 },
      { x: 0.5, y: 0, w: 2, h: 1 },
    ])
      await expect(
        renderDeck(renderDeckFixture, renderContext, { ...theme, frame: { content } }, WIDE),
      ).rejects.toThrow('演示稿主题无效');
  });

  it('reject a cover text colour that is not hex', async () => {
    const content = { x: 0, y: 0, w: 1, h: 1 },
      title = { x: 0.1, y: 0.2, w: 0.8, h: 0.3 };
    for (const cover of [
      { title, titleColor: 'white' },
      { title, subtitleColor: '#FFF' },
    ])
      await expect(
        renderDeck(renderDeckFixture, renderContext, { ...theme, frame: { content, cover } }, WIDE),
      ).rejects.toThrow('演示稿主题无效');
  });

  it('reject a palette colour that is not hex', async () => {
    await expect(
      renderDeck(renderDeckFixture, renderContext, { ...theme, palette: ['red'] }, WIDE),
    ).rejects.toThrow('演示稿主题无效');
  });
});
