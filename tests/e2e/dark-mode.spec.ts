// Dark mode: the app and its text results follow a dark system theme in the browser demo,
// slides keep their output colours, and a theme change while the app is open reaches everything.
import { expect, test, type Locator } from '@playwright/test';
import { buildDeck, openMoreTools, startWith } from './shell-helpers';

test.use({ colorScheme: 'dark' });

// The ground lies behind everything; cards, the request box and menus sit on it.
const DARK_GROUND = 'rgb(19, 24, 37)';
const DARK_BG = 'rgb(27, 34, 51)';
const LIGHT_BG = 'rgb(255, 255, 255)';
const LIGHT_LINE = 'rgb(225, 230, 240)';
const DARK_TINT = 'rgb(41, 52, 90)';
const DARK_LINE = 'rgb(43, 53, 80)';
const DARK_INK = 'rgb(232, 236, 245)';
const style = (locator: Locator, property: string) =>
  locator.evaluate((element, name) => getComputedStyle(element).getPropertyValue(name), property);

test('the app follows a dark system theme', async ({ page }) => {
  await page.goto('/');
  const root = page.locator('html');
  await expect(root).toHaveAttribute('data-theme', 'dark');
  expect(await style(root, 'background-color')).toBe(DARK_GROUND);
});

test('text results follow the theme, and slides keep their own colours', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=word');
  await startWith(page, '改写润色');
  const result = page.locator('.result-content');
  await expect(result).toBeVisible();
  expect(await style(result, 'color')).toBe(DARK_INK);
  expect(await style(result, 'color-scheme')).toBe('dark');

  await page.goto('/?demo-host=powerpoint');
  const deck = await buildDeck(page, '做一份季度经营汇报');
  const slide = deck.getByRole('figure', { name: '第 1 页预览' });
  await expect(slide).toBeVisible();
  expect(await style(slide, 'border-top-color')).toBe(LIGHT_LINE);
  expect(await style(slide, 'color-scheme')).toBe('light');
});

for (const width of [360, 1280])
  test(`${width}px: the assistant draws in the dark tokens`, async ({ page }) => {
    await page.setViewportSize({ width, height: 800 });
    await page.goto('/?demo-host=word');
    const starters = page.locator('.assistant-starters ul');
    await expect(starters).toBeVisible();
    expect(await style(starters, 'background-color')).toBe(DARK_BG);
    await startWith(page, '改写润色');
    const card = page.locator('.assistant-run .result-area');
    await expect(card.getByRole('group', { name: '写入' })).toBeVisible();
    expect(await style(page.locator('.assistant-message-text').first(), 'background-color')).toBe(
      DARK_TINT,
    );
    expect(await style(card, 'background-color')).toBe(DARK_BG);
    expect(await style(card, 'border-top-color')).toBe(DARK_LINE);
    expect(await style(page.locator('.assistant-composer'), 'background-color')).toBe(DARK_GROUND);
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
  await openMoreTools(page, '图表工具');
  const select = page.getByRole('combobox', { name: '数据来源' });
  await expect(select).toBeVisible();
  expect(await style(select, 'background-image')).toContain('%23a3adc4');
});
