import { expect, test } from '@playwright/test';
import { openMoreTools } from './shell-helpers';

test('plans, edits and builds a demo deck from the plan', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 900 });
  await page.goto('/?demo-host=powerpoint');
  await openMoreTools(page, '素材生成');
  await page.getByLabel('演示要求', { exact: true }).fill('季度经营复盘');
  await page.getByRole('button', { name: '规划页面', exact: true }).click();
  await expect(page.getByRole('heading', { name: '页面规划', exact: true })).toBeFocused();
  await page.getByLabel('第 2 页结论', { exact: true }).fill('我们用三步把复盘落到行动');
  await page.getByRole('button', { name: '按规划生成整套 PPT', exact: true }).click();
  const picker = page.getByRole('combobox', { name: '预览页面', exact: true });
  await expect(picker.locator('option').nth(1)).toHaveText(/我们用三步把复盘落到行动/);
  await expect(page.getByText(/^页面规划（8 页）$/)).toBeVisible();
});

test('the slide plan fits a 320px task pane', async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 720 });
  await page.goto('/?demo-host=powerpoint');
  await openMoreTools(page, '素材生成');
  await page.getByLabel('演示要求', { exact: true }).fill('季度经营复盘');
  await page.getByRole('button', { name: '规划页面', exact: true }).click();
  await expect(page.getByRole('heading', { name: '页面规划', exact: true })).toBeVisible();
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(true);
});
