// Setting up a model from the list of services: the rows fit, open in place and take the
// keyboard, and the first model leads straight to an answer.
import { expect, test, type Locator, type Page } from '@playwright/test';
import {
  chooseAction,
  chooseService,
  lowContrast,
  openAdvanced,
  openPage,
  send,
  useLanguage,
  useTestModel,
  useWideFont,
} from './shell-helpers';

const WORDS = {
  'zh-CN': {
    page: '模型设置',
    services: [
      'DeepSeek',
      '通义千问（北京）',
      'OpenAI',
      'Claude',
      'OpenRouter',
      '本机模型',
      '其他兼容服务',
    ],
    connect: '连接并开始',
    change: '换一家',
  },
  en: {
    page: 'Model settings',
    services: [
      'DeepSeek',
      'Qwen (Beijing)',
      'OpenAI',
      'Claude',
      'OpenRouter',
      'Local model',
      'Another service',
    ],
    connect: 'Connect and start',
    change: 'Change service',
  },
} as const;
const LANGUAGES = ['zh-CN', 'en'] as const;

const row = (page: Page, name: string) =>
  page.getByRole('radio', { name, exact: true }).locator('xpath=ancestor::label');
const box = (locator: Locator) => locator.boundingBox().then((found) => found!);
const noSideways = (page: Page) =>
  page.evaluate(() => document.documentElement.scrollWidth <= document.documentElement.clientWidth);

/** Text and buttons in the page that are cut off, or that leave their card. */
const cutOff = (page: Page) =>
  page.locator('.settings-page').evaluate((root) => {
    const card = root.querySelector('.service-list')!.closest('section')!.getBoundingClientRect();
    return [...root.querySelectorAll<HTMLElement>('.service-panel *')]
      .filter((element) => {
        if (!element.offsetParent) return false;
        const { left, right } = element.getBoundingClientRect();
        const clipped =
          !['INPUT', 'SELECT'].includes(element.tagName) &&
          element.scrollWidth > element.clientWidth + 1 &&
          getComputedStyle(element).overflowX !== 'visible';
        return clipped || left < card.left - 1 || right > card.right + 1;
      })
      .map((element) => element.outerHTML.slice(0, 120));
  });

for (const language of LANGUAGES)
  for (const width of [320, 360])
    test(`${language} ${width}px: every service fits, closed and open`, async ({ page }) => {
      const words = WORDS[language];
      await useLanguage(page, language);
      await page.setViewportSize({ width, height: 720 });
      await page.goto('/');
      await useWideFont(page);
      await openPage(page, words.page);
      for (const name of words.services) {
        expect((await box(row(page, name))).height).toBe(44);
        // The name is whole, and a note that doesn't fit beside it has gone, not been cut.
        const parts = await row(page, name).evaluate((label) =>
          [...label.children].slice(1).map((part) => {
            const { left, right, top } = part.getBoundingClientRect();
            const edge = label.getBoundingClientRect();
            return {
              shown: top < edge.bottom - 4,
              whole: left >= edge.left && right <= edge.right,
            };
          }),
        );
        expect(parts[0]).toEqual({ shown: true, whole: true });
        if (parts[1].shown) expect(parts[1].whole).toBe(true);
      }
      for (const name of words.services) {
        await chooseService(page, name);
        await openAdvanced(page);
        await expect(page.getByRole('button', { name: words.connect })).toBeVisible();
        expect(await noSideways(page), name).toBe(true);
        expect(await cutOff(page), name).toEqual([]);
      }
    });

test('a click opens a service in place and goes on to its first field', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 640 });
  await page.goto('/');
  await openPage(page, '模型设置');
  await chooseService(page, 'DeepSeek');
  await expect(page.getByLabel('API Key', { exact: true })).toBeFocused();
  await openAdvanced(page);
  // What closes is above this row, and the row stays under the pointer.
  const openRouter = row(page, 'OpenRouter');
  await openRouter.scrollIntoViewIfNeeded();
  const before = (await box(openRouter)).y;
  await page.mouse.click(120, before + 22);
  await expect(page.getByRole('radio', { name: 'OpenRouter' })).toBeChecked();
  await expect(page.getByLabel('API Key', { exact: true })).toBeFocused();
  await expect(page.getByLabel('API Key', { exact: true })).toBeInViewport({ ratio: 1 });
  const after = (await box(openRouter)).y;
  // It moves only as far as its field has to come up from the window's end.
  expect(after).toBeLessThanOrEqual(before + 1);
  expect(after).toBeGreaterThan(48);
  await chooseService(page, '本机模型');
  await expect(page.getByLabel('模型 ID')).toBeFocused();
  await chooseService(page, '其他兼容服务');
  await expect(page.getByLabel('API Base URL')).toBeFocused();
});

test('the arrow keys move through the services, and Tab goes into the open one', async ({
  page,
}) => {
  await page.setViewportSize({ width: 360, height: 760 });
  await page.goto('/');
  await openPage(page, '模型设置');
  await page.getByRole('radio', { name: 'DeepSeek' }).focus();
  await page.keyboard.press('Space');
  for (const name of ['通义千问（北京）', 'OpenAI', 'Claude']) {
    await page.keyboard.press('ArrowDown');
    await expect(page.getByRole('radio', { name })).toBeChecked();
    await expect(page.getByRole('radio', { name })).toBeFocused();
  }
  await page.keyboard.press('Tab');
  await expect(page.getByLabel('API Key', { exact: true })).toBeFocused();
});

test("a saved model's page keeps the keyboard's place as its services open", async ({ page }) => {
  await useTestModel(page, 'OK');
  await page.setViewportSize({ width: 360, height: 760 });
  await page.goto('/');
  await openPage(page, '模型设置');
  await expect(page.getByRole('radio')).toHaveCount(0);
  await page.getByRole('button', { name: '换一家' }).press('Enter');
  await expect(page.getByRole('radio', { name: '其他兼容服务' })).toBeFocused();
  // Saved again, the list folds to its row and the button pressed stays under the finger.
  await page.getByRole('button', { name: '连接并保存' }).press('Enter');
  await expect(page.getByText('连接成功，配置已保存。返回工作台即可使用。')).toBeVisible();
  await expect(page.getByRole('radio')).toHaveCount(0);
  await expect(page.getByRole('button', { name: '连接并保存' })).toBeFocused();
});

for (const colorScheme of ['light', 'dark'] as const)
  test.describe(`${colorScheme} theme`, () => {
    test.use({ colorScheme });
    test('text meets AA contrast in every service', async ({ page }) => {
      await page.setViewportSize({ width: 360, height: 760 });
      await page.goto('/');
      await openPage(page, '模型设置');
      const failures: Record<string, string[]> = { closed: await lowContrast(page) };
      for (const name of ['DeepSeek', '本机模型']) {
        await chooseService(page, name);
        await openAdvanced(page);
        await page.getByRole('button', { name: '连接并开始' }).click();
        await expect(page.getByRole('alert')).toBeVisible();
        failures[name] = await lowContrast(page);
      }
      expect(failures).toEqual({ closed: [], DeepSeek: [], 本机模型: [] });
    });
  });

test('the first model leads straight to an answer', async ({ page }) => {
  const asked: { url: string; body: { model: string }; key?: string }[] = [];
  await page.route('https://api.deepseek.com/**', async (route) => {
    asked.push({
      url: route.request().url(),
      body: route.request().postDataJSON(),
      key: route.request().headers().authorization,
    });
    await route.fulfill({ json: { choices: [{ message: { content: '可以，直接问我。' } }] } });
  });
  await page.setViewportSize({ width: 360, height: 760 });
  await page.goto('/');
  await openPage(page, '模型设置');
  await chooseService(page, 'DeepSeek');
  await page.keyboard.type('synthetic-key');
  await page.keyboard.press('Enter');
  const request = page.getByRole('textbox', { name: '输入要求' });
  await expect(request).toBeFocused();
  await chooseAction(page, '对话');
  await send(page, '你能做什么？');
  await expect(page.getByRole('region', { name: '回答' })).toContainText('可以，直接问我。');
  expect(asked.map(({ url, key }) => [url, key])).toEqual([
    ['https://api.deepseek.com/chat/completions', 'Bearer synthetic-key'],
    ['https://api.deepseek.com/chat/completions', 'Bearer synthetic-key'],
  ]);
  // Kept for this session only, as the page says.
  expect(await page.evaluate(() => JSON.stringify(localStorage))).not.toContain('synthetic-key');
});
