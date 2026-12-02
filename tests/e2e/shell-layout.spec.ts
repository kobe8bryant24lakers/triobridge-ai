import { expect, test, type Page } from '@playwright/test';

const OFFICE_PANE = '/tests/e2e/fixtures/office-pane.html';

async function useLanguage(page: Page, language: 'zh-CN' | 'en') {
  await page.addInitScript(
    (value) => localStorage.setItem('triobridge.ui-language.v1', value),
    language,
  );
}
const headerBottom = (page: Page) =>
  page.evaluate(() =>
    Math.round(document.querySelector('.sidebar')!.getBoundingClientRect().bottom),
  );
const navRows = (page: Page) =>
  page.evaluate(
    () =>
      new Set(
        [...document.querySelectorAll('.utility-nav button')].map((button) =>
          Math.round(button.getBoundingClientRect().top),
        ),
      ).size,
  );

for (const language of ['zh-CN', 'en'] as const)
  for (const width of [300, 320, 360, 420])
    test(`${language} ${width}px Office pane keeps the header to one row`, async ({ page }) => {
      await useLanguage(page, language);
      await page.setViewportSize({ width, height: 720 });
      await page.goto(OFFICE_PANE + '?host=word');
      await expect(page.getByRole('heading', { level: 1 })).toBeVisible();
      expect(await headerBottom(page)).toBeLessThanOrEqual(64);
      expect(await navRows(page)).toBe(1);
      expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(
        true,
      );
      // From 320px up, every page fits without scrolling the navigation sideways.
      if (width >= 320)
        expect(
          await page.evaluate(() => {
            const nav = document.querySelector('.utility-nav')!;
            return nav.scrollWidth <= nav.clientWidth + 1;
          }),
        ).toBe(true);
      const toggle = page.getByRole('button', { name: /Switch interface language/ });
      await expect(toggle).toBeVisible();
      const box = (await toggle.boundingBox())!;
      expect(box.y + box.height).toBeLessThanOrEqual(64);
    });

test('360px browser demo keeps its app switcher within 160px', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto('/');
  expect(await headerBottom(page)).toBeLessThanOrEqual(160);
  expect(await navRows(page)).toBe(1);
  await expect(page.getByRole('button', { name: 'Excel', exact: true })).toBeVisible();
});
