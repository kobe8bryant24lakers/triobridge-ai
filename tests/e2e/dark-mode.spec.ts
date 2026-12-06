// Dark mode: the workbench follows a dark system theme in the browser demo, previews keep
// their output colours, and a theme change while the app is open reaches everything.
import { expect, test, type Locator } from '@playwright/test';

test.use({ colorScheme: 'dark' });

const DARK_BG = 'rgb(15, 21, 36)';
const LIGHT_BG = 'rgb(255, 255, 255)';
const LIGHT_LINE = 'rgb(221, 227, 238)';
const style = (locator: Locator, property: string) =>
  locator.evaluate((element, name) => getComputedStyle(element).getPropertyValue(name), property);

test('the app follows a dark system theme', async ({ page }) => {
  await page.goto('/');
  const root = page.locator('html');
  await expect(root).toHaveAttribute('data-theme', 'dark');
  expect(await style(root, 'background-color')).toBe(DARK_BG);
});

test('previews stay light', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=word');
  await page.getByRole('button', { name: '读取示例选区', exact: true }).click();
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  const result = page.locator('.result-content');
  await expect(result).toBeVisible();
  expect(await style(result, 'background-color')).toBe(LIGHT_BG);
  expect(await style(result, 'color')).toBe('rgb(24, 32, 47)');

  await page.goto('/?demo-host=powerpoint');
  await page.getByRole('textbox', { name: '演示要求', exact: true }).fill('季度经营汇报');
  await page.getByRole('button', { name: '生成整套 PPT', exact: true }).click();
  const slide = page.getByRole('figure', { name: '第 1 页预览' });
  await expect(slide).toBeVisible();
  expect(await style(slide, 'border-top-color')).toBe(LIGHT_LINE);
  expect(await style(slide, 'color-scheme')).toBe('light');
});

test('follows a system theme change at runtime', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=word');
  const models = page.getByRole('button', { name: /^当前模型：/ });
  await models.click();
  const menu = page.getByRole('menu');
  await expect(menu).toBeVisible();
  expect(await style(menu, 'background-color')).toBe(DARK_BG);
  await page.emulateMedia({ colorScheme: 'light' });
  await expect(page.locator('html')).toHaveAttribute('data-theme', 'light');
  expect(await style(menu, 'background-color')).toBe(LIGHT_BG);
});

test('selects draw their chevron in the dark stroke', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=powerpoint');
  await page.getByRole('tab', { name: '数据图表', exact: true }).click();
  const select = page.getByRole('combobox', { name: '数据来源' });
  await expect(select).toBeVisible();
  expect(await style(select, 'background-image')).toContain('%239aa4bc');
});
