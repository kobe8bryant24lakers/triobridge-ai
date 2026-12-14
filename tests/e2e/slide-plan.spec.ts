import { expect, test } from '@playwright/test';
import { chooseAction, send } from './shell-helpers';

test('plans, edits and builds a demo deck from the plan', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto('/?demo-host=powerpoint');
  await chooseAction(page, '做一份 PPT');
  await send(page, '季度经营复盘');
  const plan = page.getByRole('region', { name: '页面规划', exact: true });
  await expect(plan.getByLabel('第 2 页结论', { exact: true })).toBeVisible();
  await expect(plan.locator('.result-count')).toHaveText('8 页');
  // The plan shows in the thread; the keyboard stays in the box.
  await expect(page.getByRole('textbox', { name: '输入要求' })).toBeFocused();
  await plan.getByLabel('第 2 页结论', { exact: true }).fill('我们用三步把复盘落到行动');
  await plan.getByRole('button', { name: '按规划生成整套 PPT', exact: true }).click();
  const deck = page.getByRole('region', { name: '演示稿', exact: true });
  const picker = deck.getByRole('combobox', { name: '预览页面', exact: true });
  await expect(picker.locator('option').nth(1)).toHaveText(/我们用三步把复盘落到行动/);
  await expect(deck.getByText(/^页面规划（8 页）$/)).toBeVisible();
});

test('the slide plan fits a 320px task pane', async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 720 });
  await page.goto('/?demo-host=powerpoint');
  await chooseAction(page, '做一份 PPT');
  await send(page, '季度经营复盘');
  const plan = page.getByRole('region', { name: '页面规划', exact: true });
  await expect(plan.getByLabel('第 2 页结论', { exact: true })).toBeVisible();
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(true);
});
