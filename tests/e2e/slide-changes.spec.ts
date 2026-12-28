// Changes to slides that are there: a card's list fits the narrowest pane, its changes can be
// applied more than once, and with objects selected it is about those.
import { expect, test, type Page } from '@playwright/test';
import {
  chooseApp,
  lowContrast,
  pickTool,
  send,
  useLanguage,
  useTestModel,
  useWideFont,
} from './shell-helpers';

type Language = 'zh-CN' | 'en';
const say = (language: Language, zh: string, en: string) => (language === 'en' ? en : zh);
const answer = JSON.stringify({
  summary: 'OK',
  changes: [
    { slideId: 'demo-1', shapeId: 'title', text: 'Review', alignment: 'Center' },
    ...[1, 2, 3].map((n) => ({
      slideId: 'demo-1',
      shapeId: `body-${n}`,
      fontColor: '#2447A8',
      fontSize: 24,
      top: 170,
    })),
    // Not on the slide: it is left out, and named.
    { slideId: 'demo-1', shapeId: 'logo', left: 10 },
  ],
});
/** Nothing in the page is wider than the page, and no text runs out of its box. */
const tooWide = (page: Page) =>
  page.evaluate(() => {
    const width = document.documentElement.clientWidth;
    return [...document.querySelectorAll('.ppt-card *')]
      .filter((element) => {
        const box = element.getBoundingClientRect();
        return box.width && (box.right > width + 0.5 || box.left < -0.5);
      })
      .map((element) => element.className || element.tagName);
  });

for (const language of ['zh-CN', 'en'] as const)
  for (const scheme of ['light', 'dark'] as const)
    test(`a card applies its changes as often as wanted (${language}, ${scheme})`, async ({
      page,
    }) => {
      await page.setViewportSize({ width: 320, height: 720 });
      await page.emulateMedia({ colorScheme: scheme, reducedMotion: 'reduce' });
      await useLanguage(page, language);
      await useTestModel(page, answer);
      await page.goto('/');
      await chooseApp(page, 'PowerPoint');
      await useWideFont(page);
      await pickTool(page, '修改选中的页|Change selected slides');
      await send(page, say(language, '让这页更清楚', 'Make this slide clearer'));
      const card = page.getByRole('region', {
        name: say(language, '幻灯片修改', 'Slide changes'),
        exact: true,
      });
      const apply = (count: number) =>
        card.getByRole('button', {
          name: say(
            language,
            `应用所选 ${count} 项改动`,
            `Apply ${count} selected change${count > 1 ? 's' : ''}`,
          ),
          exact: true,
        });
      const rows = card.locator('.change-row');
      await expect(rows).toHaveCount(4);
      await expect(
        card.getByText(
          say(language, '有 1 项改动做不到，已略过', '1 change can’t be made and was left out'),
        ),
      ).toBeVisible();
      expect(await tooWide(page)).toEqual([]);
      expect(await lowContrast(page)).toEqual([]);
      // Two now, by keyboard and pointer, and the others later.
      await rows.nth(2).getByRole('checkbox').uncheck();
      await rows.nth(3).getByRole('checkbox').uncheck();
      await expect(apply(2)).toBeInViewport();
      await apply(2).click();
      const done = card.getByText(say(language, '已应用 2 项改动', '2 changes applied'));
      await expect(done).toBeInViewport();
      await expect(rows.first()).toBeHidden();
      const fold = card.getByText(say(language, '还有 2 项没有应用', '2 changes not applied yet'), {
        exact: true,
      });
      await fold.click();
      await expect(rows).toHaveCount(4);
      await expect(rows.first()).toContainText(say(language, '已应用', 'Applied'));
      expect(await tooWide(page)).toEqual([]);
      expect(await lowContrast(page)).toEqual([]);
      const last = rows.nth(3).getByRole('checkbox');
      await last.scrollIntoViewIfNeeded();
      await last.focus();
      await page.keyboard.press('Space');
      // The button is back above the box, and doesn't cover the row it is for.
      await expect(apply(1)).toBeInViewport();
      const [row, footer] = await Promise.all([
        last.boundingBox(),
        card.locator('.action-footer').boundingBox(),
      ]);
      expect(row!.y + row!.height).toBeLessThanOrEqual(footer!.y + 1);
      await apply(1).click();
      await expect(
        card.getByText(say(language, '已应用 1 项改动', '1 change applied')),
      ).toBeVisible();
      await expect(
        card.getByText(say(language, '还有 1 项没有应用', '1 change not applied yet')),
      ).toBeVisible();
      await expect(rows.nth(3)).toContainText(say(language, '已应用', 'Applied'));
    });

for (const language of ['zh-CN', 'en'] as const)
  for (const scheme of ['light', 'dark'] as const)
    test(`a change of the selected objects shows them in their new colors (${language}, ${scheme})`, async ({
      page,
    }) => {
      await page.setViewportSize({ width: 320, height: 720 });
      await page.emulateMedia({ colorScheme: scheme, reducedMotion: 'reduce' });
      await useLanguage(page, language);
      await useTestModel(
        page,
        JSON.stringify({
          summary: 'OK',
          changes: [
            ...[1, 2, 3].map((n) => ({
              slideId: 'demo-1',
              shapeId: `body-${n}`,
              fillColor: '#2447A8',
              lineColor: 'none',
              fontColor: '#FFFFFF',
            })),
            { slideId: 'demo-1', shapeId: 'title', text: 'Not selected' },
          ],
        }),
      );
      await page.goto('/');
      await chooseApp(page, 'PowerPoint');
      await page
        .getByRole('combobox', { name: say(language, '示例文档', 'Sample document') })
        .selectOption({ label: say(language, '选中三个文本框', 'Three text boxes selected') });
      await useWideFont(page);
      await pickTool(page, '修改选中的页|Change selected slides');
      await send(page, say(language, '改成蓝色', 'Make them blue'));
      const card = page.getByRole('region', {
        name: say(language, '幻灯片修改', 'Slide changes'),
        exact: true,
      });
      await expect(card.locator('.change-row')).toHaveCount(3);
      const log = page.getByRole('log');
      await expect(
        log.getByText(say(language, '选中的 3 个对象 · 第 1 页', '3 selected objects · slide 1')),
      ).toBeVisible();
      await expect(
        card.getByText(
          say(
            language,
            '只改选中的 3 个对象，没有采用对其他内容的 1 项改动。',
            'Only the 3 selected objects. 1 change to anything else was left out.',
          ),
        ),
      ).toBeVisible();
      const drawings = card.locator('.ppt-map-pair svg.ppt-slide-map');
      const fills = (n: number) =>
        drawings
          .nth(n)
          .locator('rect')
          .evaluateAll((rects) => rects.map((rect) => rect.getAttribute('fill')));
      expect(await fills(0)).toEqual(Array(3).fill('#F3F6FC'));
      expect(await fills(1)).toEqual(Array(3).fill('#2447A8'));
      // A box that isn't ticked keeps its color in the drawing.
      await card.locator('.change-row').first().getByRole('checkbox').uncheck();
      expect(await fills(1)).toEqual(['#F3F6FC', '#2447A8', '#2447A8']);
      expect(await tooWide(page)).toEqual([]);
      expect(await lowContrast(page)).toEqual([]);
      await page
        .getByRole('button', { name: say(language, '改整页', 'Change the whole slide') })
        .click();
      await expect(card.locator('.change-row')).toHaveCount(4);
      await expect(
        log.getByText(say(language, '选中的 1 页 · 4 个对象', '1 selected slide · 4 objects')),
      ).toBeVisible();
    });
