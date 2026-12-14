// Dark mode: the app follows a dark system theme in the browser demo, previews keep their
// output colours, and a theme change while the app is open reaches everything.
import { expect, test, type Locator } from '@playwright/test';
import { openMoreTools, startWith } from './shell-helpers';

test.use({ colorScheme: 'dark' });

const DARK_BG = 'rgb(15, 21, 36)';
const LIGHT_BG = 'rgb(255, 255, 255)';
const LIGHT_LINE = 'rgb(221, 227, 238)';
const DARK_SURFACE = 'rgb(24, 33, 58)';
const DARK_LINE = 'rgb(42, 53, 84)';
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
  await startWith(page, '改写润色');
  const result = page.locator('.result-content');
  await expect(result).toBeVisible();
  expect(await style(result, 'background-color')).toBe(LIGHT_BG);
  expect(await style(result, 'color')).toBe('rgb(24, 32, 47)');

  await page.goto('/?demo-host=powerpoint');
  await openMoreTools(page, '素材生成');
  await page.getByRole('textbox', { name: '演示要求', exact: true }).fill('季度经营汇报');
  await page.getByRole('button', { name: '生成整套 PPT', exact: true }).click();
  const slide = page.getByRole('figure', { name: '第 1 页预览' });
  await expect(slide).toBeVisible();
  expect(await style(slide, 'border-top-color')).toBe(LIGHT_LINE);
  expect(await style(slide, 'color-scheme')).toBe('light');
});

for (const width of [360, 1280])
  test(`${width}px: the assistant draws in the dark tokens`, async ({ page }) => {
    await page.setViewportSize({ width, height: 800 });
    await page.goto('/?demo-host=word');
    const starter = page.locator('.assistant-starter').first();
    await expect(starter).toBeVisible();
    expect(await style(starter, 'background-color')).toBe(DARK_SURFACE);
    await startWith(page, '改写润色');
    const card = page.locator('.assistant-run .result-area');
    await expect(card.getByRole('group', { name: '写入' })).toBeVisible();
    expect(await style(page.locator('.assistant-message').first(), 'background-color')).toBe(
      DARK_SURFACE,
    );
    expect(await style(card, 'background-color')).toBe(DARK_BG);
    expect(await style(card, 'border-top-color')).toBe(DARK_LINE);
    expect(await style(page.locator('.assistant-composer'), 'background-color')).toBe(DARK_BG);
    expect(await style(page.locator('.assistant-composer-box'), 'background-color')).toBe(DARK_BG);
    await page.screenshot({
      path: `test-results/assistant-dark-${width}-${test.info().project.name}.png`,
    });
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
  await openMoreTools(page, '数据图表');
  const select = page.getByRole('combobox', { name: '数据来源' });
  await expect(select).toBeVisible();
  expect(await style(select, 'background-image')).toContain('%239aa4bc');
});
