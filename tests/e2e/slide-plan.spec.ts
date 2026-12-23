// The slide plan in its card: an outline that fits one screen, whose build button never
// leaves the window, and whose rows open to their fields.
import { expect, test, type Page } from '@playwright/test';
import { BUILD, openPlanSlide, planDeck, useLanguage, useOfficeWidths } from './shell-helpers';

const REQUEST = { 'zh-CN': '做一份季度经营汇报，8 页', en: 'Make an 8-slide quarterly review' };

async function plan(page: Page, language: 'zh-CN' | 'en') {
  await useLanguage(page, language);
  await page.goto('/?demo-host=powerpoint');
  return planDeck(page, REQUEST[language]);
}

test('plans, edits and builds a demo deck from the plan', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  const card = await plan(page, 'zh-CN');
  await expect(card.locator('.result-count')).toHaveText('8 页');
  // The plan shows in the thread; the keyboard stays in the box.
  await expect(page.getByRole('textbox', { name: '输入要求' })).toBeFocused();
  await openPlanSlide(card, 2);
  await card.getByLabel('第 2 页结论', { exact: true }).fill('我们用三步把复盘落到行动');
  await card.getByRole('button', { name: BUILD }).click();
  const deck = page.getByRole('region', { name: '演示稿', exact: true });
  await expect(
    deck.getByRole('button', { name: '第 2 页：我们用三步把复盘落到行动' }),
  ).toBeVisible();
  await expect(deck.getByText(/^页面规划（8 页）$/)).toBeVisible();
});

for (const language of ['zh-CN', 'en'] as const)
  for (const [width, height] of [
    [340, 600],
    [360, 720],
  ] as const)
    test(`${language} ${width}×${height}: the build button stays in the window`, async ({
      page,
    }) => {
      await page.setViewportSize({ width, height });
      const card = await plan(page, language);
      if (width === 360) expect((await card.boundingBox())!.height).toBeLessThanOrEqual(580);
      const build = card.getByRole('button', { name: BUILD });
      const reachable = async () => {
        const box = (await build.boundingBox())!;
        const top = (await page.locator('.app-header').boundingBox())!;
        const under = (await page.locator('.assistant-composer').boundingBox())!;
        return box.y >= top.y + top.height && box.y + box.height <= under.y + 0.5;
      };
      await expect.poll(reachable).toBe(true);
      // Longer, with a row open, and at every point of the scroll.
      await openPlanSlide(card, 3);
      for (const part of [0, 0.5, 1]) {
        await card.evaluate((element, at) => {
          const { top, height } = element.getBoundingClientRect();
          window.scrollTo(0, scrollY + top - 48 + at * height);
        }, part);
        await expect.poll(reachable).toBe(true);
      }
    });

for (const language of ['zh-CN', 'en'] as const)
  test(`${language}: an open slide and the plan's buttons fit a 320px pane`, async ({ page }) => {
    await page.setViewportSize({ width: 320, height: 720 });
    const card = await plan(page, language);
    await useOfficeWidths(page);
    await openPlanSlide(card, 2);
    expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(
      true,
    );
    // Rows cut a long takeaway with an ellipsis; every button shows its whole word.
    const cut = await card.evaluate((element) =>
      [...element.querySelectorAll('.action-footer button, .slide-plan-actions button')]
        .filter((button) => button.scrollWidth > button.clientWidth)
        .map((button) => button.textContent),
    );
    expect(cut).toEqual([]);
    const footer = card.locator('.action-footer__row');
    expect((await footer.boundingBox())!.height).toBeLessThanOrEqual(36);
  });

test('every row is 44px, and a long takeaway ends in an ellipsis', async ({ page }) => {
  await page.setViewportSize({ width: 340, height: 720 });
  const card = await plan(page, 'en');
  await openPlanSlide(card, 4);
  const long = 'Every region met its target, and the north grew fastest of all';
  await card.getByLabel('Slide 4 takeaway', { exact: true }).fill(long);
  const rows = card.locator('.slide-plan-row__toggle');
  expect(await rows.evaluateAll((all) => all.map((row) => row.clientHeight))).toEqual(
    Array(8).fill(44),
  );
  const title = rows.nth(3).locator('.slide-plan-row__title');
  expect(await title.evaluate((el) => el.scrollWidth > el.clientWidth)).toBe(true);
  await expect(rows.nth(3)).toHaveAttribute('title', long);
});

test('a slide that stops the build leads to its field', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 640 });
  const card = await plan(page, 'zh-CN');
  await openPlanSlide(card, 8);
  await card.getByLabel('第 8 页结论', { exact: true }).fill('');
  await openPlanSlide(card, 1);
  const build = card.getByRole('button', { name: BUILD });
  await expect(build).toBeDisabled();
  await card.locator('.action-footer').getByText('第 8 页还没有结论标题。').click();
  const field = card.getByLabel('第 8 页结论', { exact: true });
  await expect(field).toBeFocused();
  const box = (await field.boundingBox())!;
  expect(box.y + box.height).toBeLessThanOrEqual(
    (await card.locator('.action-footer').boundingBox())!.y,
  );
  await field.fill('下一步');
  await expect(build).toBeEnabled();
});
