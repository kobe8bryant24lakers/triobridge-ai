// Slides made again: read on Send, drawn with new layouts and a native chart, and put after their
// originals. The card fits the narrowest pane in both languages and themes.
import { expect, test, type Locator, type Page } from '@playwright/test';
import { lowContrast, pickTool, send, thumbnail, useLanguage, useTestModel } from './shell-helpers';

type Language = 'zh-CN' | 'en';
const say = (language: Language, zh: string, en: string) => (language === 'en' ? en : zh);

/** What a model makes of the demo's first slide: one dashboard, or that and a second slide. */
const answer = (language: Language, pages = 1) =>
  JSON.stringify({
    title: say(language, '季度业务回顾', 'Quarterly business review'),
    slides: [
      {
        title: say(language, '客户响应时间缩短到 8 小时', 'Response time is down to 8 hours'),
        layout: 'dashboard',
        metrics: [
          {
            label: say(language, '客户响应时间', 'Customer response time'),
            value: say(language, '8 小时', '8 hours'),
            detail: say(language, '原来 24 小时', 'It was 24 hours'),
          },
          {
            label: say(language, '新版入门指南', 'New onboarding guide'),
            value: say(language, '已上线', 'Live'),
            detail: '',
          },
        ],
        chart: {
          type: 'column',
          tableId: 'text-1',
          category: 0,
          series: [1],
          unit: say(language, '小时', 'hours'),
        },
        bullets: [say(language, '优化跨团队协作流程', 'Improve cross-team handovers')],
        notes: '',
        sources: [],
      },
      ...(pages > 1
        ? [
            {
              title: say(language, '接下来优化跨团队协作', 'Next: better handovers'),
              layout: 'process',
              steps: [
                { title: say(language, '梳理', 'Map'), detail: say(language, '现有流程', 'Today') },
                {
                  title: say(language, '试点', 'Pilot'),
                  detail: say(language, '一个团队', 'A team'),
                },
              ],
              notes: '',
              sources: [],
            },
          ]
        : []),
    ],
    tables: [
      {
        id: 'text-1',
        name: say(language, '响应时间', 'Response time'),
        headers: [say(language, '时间', 'When'), say(language, '响应时间', 'Response time')],
        rows: [
          [say(language, '之前', 'Before'), 24],
          [say(language, '现在', 'Now'), 8],
        ],
      },
    ],
  });

async function open(page: Page, language: Language, width = 360, pages = 1) {
  await page.setViewportSize({ width, height: 720 });
  await useLanguage(page, language);
  await useTestModel(page, answer(language, pages));
  await page.goto('/?demo-host=powerpoint');
}
const card = (page: Page) =>
  page.getByRole('region', { name: /^(重做的页|Redesigned slides)$/ }).first();
const insert = (page: Page) =>
  card(page).getByRole('button', { name: /^(插入到第 1 页后|Insert after slide 1)$/ });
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

test('a crowded slide becomes a dashboard right after it', async ({ page }) => {
  await open(page, 'zh-CN');
  await pickTool(page, '重做选中的页|Redesign selected slides');
  await send(page, '重做这一页，做成看板');
  const slide = card(page).getByRole('figure', { name: '第 1 页预览' });
  await expect(slide).toBeVisible();
  // Its chart fills the room the slide gives it, and its labels say what the bars are.
  const chart = slide.locator('.slide-canvas-chart svg');
  const [drawn, room] = [await chart.boundingBox(), await slide.boundingBox()];
  expect(drawn!.width).toBeGreaterThan(room!.width * 0.5);
  await expect(chart.locator('.chart-value')).toHaveText(['24', '8']);
  await expect(card(page).getByText('原文中的 2 个数字都已保留')).toBeVisible();
  // The slide, what became of its figures and the button: all in view at once.
  expect(await inReach(insert(page))).toBe(true);
  await insert(page).click();
  await expect(card(page).getByText('已在原第 1 页后插入 1 页')).toBeVisible();
});

test('the tool in "+", the box and the insert work from the keyboard', async ({ page }) => {
  await open(page, 'en', 360, 2);
  await page.getByRole('button', { name: 'Add content' }).focus();
  await page.keyboard.press('Enter');
  const tool = page.getByRole('menuitem', { name: 'Redesign selected slides', exact: true });
  for (let i = 0; i < 8 && !(await tool.evaluate((el) => el === document.activeElement)); i++)
    await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('textbox', { name: 'Your request' })).toBeFocused();
  // It needs no words.
  await page.keyboard.press('Enter');
  await expect(thumbnail(card(page), 2)).toBeVisible();
  await thumbnail(card(page), 2).focus();
  await page.keyboard.press('Enter');
  await expect(card(page).getByRole('figure', { name: 'Slide 2 preview' })).toBeVisible();
  await insert(page).focus();
  await page.keyboard.press('Enter');
  await expect(card(page).getByText('Inserted 2 slides after slide 1')).toBeVisible();
});

test('a slide change offers new layouts for what it can’t do', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto('/?demo-host=powerpoint');
  await pickTool(page, '修改选中的页');
  await send(page, '更好看一些');
  const offer = page.getByRole('button', { name: '用新版式重做' });
  await expect(offer).toBeVisible();
  await offer.click();
  await expect(card(page).getByRole('figure', { name: '第 1 页预览' })).toBeVisible();
  await expect(page.getByRole('group', { name: '幻灯片修改 · 未使用' })).toBeVisible();
  await expect(offer).toBeHidden();
});

for (const language of ['zh-CN', 'en'] as const)
  for (const scheme of ['light', 'dark'] as const)
    test(`fits 320px and reads in ${language}, ${scheme}`, async ({ page }) => {
      await page.emulateMedia({ colorScheme: scheme });
      await open(page, language, 320, 2);
      const check = async () => {
        expect(await noSideways(page)).toBe(true);
        expect(await lowContrast(page)).toEqual([]);
      };
      await check();
      await pickTool(page, '重做选中的页|Redesign selected slides');
      await check();
      await send(page, say(language, '用卡片和柱形图', 'Use cards and a column chart'));
      await expect(thumbnail(card(page), 2)).toBeVisible();
      await check();
      expect(await inReach(insert(page))).toBe(true);
      await card(page)
        .getByRole('button', { name: say(language, '设计', 'Design'), exact: true })
        .click();
      await expect(
        card(page).getByText(
          say(
            language,
            '沿用原页的字体、颜色和页面尺寸。',
            'Uses the original’s fonts, colors and page size.',
          ),
        ),
      ).toBeVisible();
      await check();
    });

test('on the desktop the slides and their fields sit side by side', async ({ page }) => {
  await open(page, 'en', 1280, 2);
  await pickTool(page, '重做选中的页|Redesign selected slides');
  await send(page, 'Redesign this slide');
  const slide = card(page).getByRole('figure', { name: 'Slide 1 preview' });
  await expect(slide).toBeVisible();
  const fields = card(page).getByLabel('Slide title');
  const [left, right] = [await slide.boundingBox(), await fields.boundingBox()];
  expect(right!.x).toBeGreaterThan(left!.x + left!.width);
  await expect(card(page).getByRole('button', { name: 'Download these slides' })).toBeVisible();
  expect(await noSideways(page)).toBe(true);
});
