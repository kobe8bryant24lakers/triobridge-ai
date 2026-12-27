// Charts and tables from plain text: typed in the request, or on the selected slide, on a card of
// their own and in a deck. Each fits the narrowest pane in both languages and themes.
import { expect, test, type Locator, type Page } from '@playwright/test';
import {
  BUILD,
  lowContrast,
  openPlanSlide,
  pickTool,
  send,
  thumbnail,
  useLanguage,
  useTestModel,
} from './shell-helpers';

type Language = 'zh-CN' | 'en';
const say = (language: Language, zh: string, en: string) => (language === 'en' ? en : zh);
const chart = (change: object = {}) =>
  JSON.stringify({
    type: 'column',
    title: 'Revenue grew every quarter',
    reason: 'Columns compare the quarters',
    unit: '$M',
    headers: ['Quarter', 'Revenue'],
    rows: [
      ['Q1', 10],
      ['Q2', 12],
      ['Q3', 15],
    ],
    ...change,
  });
const REQUEST = 'Chart revenue: Q1 $10M, Q2 $12M, Q3 $15M';

async function open(page: Page, language: Language, width = 360) {
  await page.setViewportSize({ width, height: 720 });
  await useLanguage(page, language);
}
const card = (page: Page) => page.getByRole('region', { name: /^(图表|表格|Chart|Table)$/ });
const noSideways = (page: Page) =>
  page.evaluate(() => document.documentElement.scrollWidth <= document.documentElement.clientWidth);
/** Whether a control is whole between the header and the request box. */
const inReach = (control: Locator) =>
  control.evaluate((element) => {
    const { top, bottom } = element.getBoundingClientRect();
    const header = document.querySelector('.app-header')!.getBoundingClientRect().bottom;
    const box = document.querySelector('.assistant-composer')!.getBoundingClientRect().top;
    return top >= header && bottom <= box + 1;
  });

test('a sentence with figures becomes an editable chart', async ({ page }) => {
  await open(page, 'zh-CN');
  await useTestModel(page, chart({ title: '前三季度营收', unit: '万元' }));
  await page.goto('/?demo-host=powerpoint');
  await pickTool(page, '数据图表|Chart');
  await send(page, '把 Q1–Q3 营收 10、12、15 万元做成柱形图');
  await expect(card(page).getByRole('heading', { name: '前三季度营收' })).toBeVisible();
  await expect(
    card(page).getByText('数据从你的要求中整理，3 个数字都能在原文中找到。'),
  ).toBeVisible();
  // Its labels read in the pane: the drawing is about half as wide as the slide's.
  const label = card(page).locator('.chart-preview text', { hasText: 'Q1' });
  expect((await label.boundingBox())!.height).toBeGreaterThan(11);
  const insert = card(page).getByRole('button', { name: '插入可编辑图表' });
  expect(await inReach(insert)).toBe(true);
  await insert.click();
  await expect(card(page).getByText('已在末尾插入图表')).toBeVisible();
});

test('the selected slide’s figures become a chart right after it', async ({ page }) => {
  await open(page, 'zh-CN');
  await page.goto('/?demo-host=powerpoint');
  await pickTool(page, '数据图表|Chart');
  await send(page, '把这一页的数据做成图表');
  await expect(card(page).getByText('插在第 1 页之后。')).toBeVisible();
  await expect(card(page).getByText('固定演示数据，未调用模型。')).toBeVisible();
  await card(page).getByRole('button', { name: '插入可编辑图表' }).click();
  await expect(card(page).getByText('已在第 1 页后插入图表')).toBeVisible();
});

test('data is put right from the keyboard, and the chart follows', async ({ page }) => {
  await open(page, 'en');
  await useTestModel(
    page,
    chart({
      rows: [
        ['Q1', 10],
        ['Q2', 0.012],
        ['Q3', 15],
      ],
    }),
  );
  await page.goto('/?demo-host=powerpoint');
  await pickTool(page, '数据图表|Chart');
  await send(page, REQUEST);
  await expect(card(page).getByText(/^Check 0\.012: not in the text/)).toBeVisible();
  const edit = card(page).getByRole('button', { name: 'Edit data' });
  await edit.focus();
  await page.keyboard.press('Enter');
  const field = card(page).getByRole('textbox', { name: 'Chart data' });
  await expect(field).toBeFocused();
  expect(await inReach(field)).toBe(true);
  await field.fill('Quarter\tRevenue\nQ1\t10\nQ2\t12\nQ3\t15');
  await expect(card(page).getByText(/^Taken from your request\. All 3/)).toBeVisible();
  await card(page).getByRole('button', { name: 'Done' }).press('Enter');
  await expect(edit).toBeFocused();
  await expect(card(page).getByRole('cell', { name: '12', exact: true })).toBeVisible();
});

for (const language of ['zh-CN', 'en'] as const)
  for (const scheme of ['light', 'dark'] as const)
    test(`fits 320px and reads in ${language}, ${scheme}`, async ({ page }) => {
      await page.emulateMedia({ colorScheme: scheme });
      await open(page, language, 320);
      const wide = [
        'Plan and what it includes',
        'Price each year',
        'Time to deliver',
        'Support',
        'Seats',
      ];
      await useTestModel(
        page,
        chart({
          rows: [
            ['Q1', 0.8],
            ['Q2', 12],
            ['Q3', 37],
          ],
        }),
      );
      await page.goto('/?demo-host=powerpoint');
      const check = async () => {
        expect(await noSideways(page)).toBe(true);
        expect(await lowContrast(page)).toEqual([]);
        const footer = card(page).getByRole('button', { name: /^(插入可编辑|Insert editable)/ });
        expect(await inReach(footer)).toBe(true);
      };
      await pickTool(page, '数据图表|Chart');
      await send(page, say(language, '把 Q1 10、Q2 12、Q3 15 做成柱形图', REQUEST));
      await expect(card(page).locator('.result-check--warning')).toBeVisible();
      await check();
      await card(page)
        .getByRole('button', { name: say(language, '修改数据', 'Edit data') })
        .click();
      await check();
      // A table wider than the pane scrolls in its own box.
      await useTestModel(
        page,
        chart({
          type: 'table',
          unit: '',
          headers: wide,
          rows: [['A', '$10k', '2 weeks', 'Email', 5]],
        }),
      );
      await page.goto('/?demo-host=powerpoint');
      await pickTool(page, '数据图表|Chart');
      await send(
        page,
        say(
          language,
          '把方案 A 10 万、2 周、5 席做成表格',
          'Make a table of plan A: $10k, 2 weeks, 5 seats',
        ),
      );
      await expect(card(page).getByRole('table')).toBeVisible();
      await check();
    });

test('a deck charts the figures in its request', async ({ page }) => {
  await open(page, 'zh-CN');
  const table = {
    id: 'text-1',
    name: '前三季度营收',
    headers: ['季度', '营收（万元）'],
    rows: [
      ['Q1', 10],
      ['Q2', 12],
      ['Q3', 15],
    ],
  };
  const titles = ['营收连续增长', '第三季度最高', '下季度重点'];
  const layouts = ['cover', 'chart', 'closing'];
  const plan = JSON.stringify({
    title: '咖啡店经营汇报',
    tables: [table],
    slides: titles.map((title, i) => ({
      title,
      layout: layouts[i],
      points: [],
      sources: [],
      ...(i === 1 && { tableId: 'text-1' }),
    })),
  });
  const deck = JSON.stringify({
    title: '咖啡店经营汇报',
    slides: titles.map((title, i) => ({
      title,
      layout: layouts[i],
      notes: '讲稿',
      sources: [],
      ...(i === 1
        ? { chart: { type: 'column', tableId: 'text-1', category: 0, series: [1], unit: '万元' } }
        : { subtitle: '副标题' }),
    })),
  });
  await useTestModel(page, plan);
  await page.goto('/?demo-host=powerpoint');
  await pickTool(page, '做一份 PPT');
  await send(page, '做一份 3 页的咖啡店经营汇报，用柱形图展示前三季度营收：10、12、15 万元');
  const planned = page.getByRole('region', { name: '页面规划' });
  await expect(planned.getByText('数据图表 · 文字中的数据 · 前三季度营收')).toBeVisible();
  await openPlanSlide(planned, 2);
  await expect(planned.getByText('3 个数字都能在原文中找到。')).toBeVisible();
  expect(await noSideways(page)).toBe(true);
  await useTestModel(page, deck);
  await planned.getByRole('button', { name: BUILD }).click();
  const built = page.getByRole('region', { name: '演示稿' });
  await thumbnail(built, 2).click();
  await expect(built.locator('.deck-preview .chart-preview')).toBeVisible();
  await expect(built.locator('.deck-preview')).toContainText('第三季度最高');
});
