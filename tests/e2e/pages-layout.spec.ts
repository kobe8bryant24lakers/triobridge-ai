// The pages beside the workbench (Settings, Guide), answers in the box, and the rules shared
// by every screen: fields read in regular weight, pages fit narrow panes, focus and scroll behave.
import { expect, test, type Locator, type Page } from '@playwright/test';
import {
  buildDeck,
  chooseAction,
  openPage,
  send,
  startWith,
  useLanguage,
  useTestModel,
} from './shell-helpers';

const weight = (locator: Locator) =>
  locator.evaluate((element) => getComputedStyle(element).fontWeight);

const ANSWER = { 'zh-CN': '回答', en: 'Answer' } as const;

/** The live answer's card. */
const answerCard = (page: Page, language: 'zh-CN' | 'en') =>
  page.getByRole('region', { name: ANSWER[language], exact: true });

/**
 * Asks each question in the box with 对话, waiting for each answer: the first is asked, the
 * rest follow up, and each earlier answer stays open above the live one.
 */
async function chat(page: Page, language: 'zh-CN' | 'en', questions: string[]) {
  await chooseAction(page, language === 'en' ? 'Chat' : '对话');
  for (const [index, question] of questions.entries()) {
    await send(page, question);
    await expect(page.locator('.assistant-answer')).toHaveCount(index);
    await expect(answerCard(page, language)).toBeVisible();
    await expect(page.getByRole('button', { name: /^(停止|Stop)$/ })).toHaveCount(0);
  }
}

test('buttons on every page are Office-sized', async ({ page }) => {
  await useTestModel(page, '回答。');
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/');
  await openPage(page, '模型设置');
  const height = (locator: Locator) =>
    locator.evaluate((element) => (element as HTMLElement).offsetHeight);
  expect(await height(page.getByRole('button', { name: '连接并保存' }))).toBe(36);
  await page.getByRole('button', { name: '返回工作台', exact: true }).click();
  // The box's buttons are compact, as in Office's own panes.
  expect(await height(page.getByRole('button', { name: '发送', exact: true }))).toBe(32);
});

test('labelled fields read in regular weight', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=word');
  // A field wrapped in its (bold) label on the work page.
  expect(await weight(page.getByLabel('示例文档'))).toBe('400');
  await page.getByRole('button', { name: '模型设置', exact: true }).click();
  await page.getByRole('combobox', { name: '模型服务' }).selectOption('custom');
  expect(await weight(page.getByRole('textbox', { name: 'API Base URL' }))).toBe('400');
});

for (const language of ['zh-CN', 'en'] as const)
  test(`${language} 320px: the newest answer clears the pinned input`, async ({ page }) => {
    await useLanguage(page, language);
    await useTestModel(page, '这是一段简短的回答，用于检查输入框不会遮住它。'.repeat(3));
    await page.setViewportSize({ width: 320, height: 640 });
    await page.goto('/');
    await chat(page, language, ['第一个问题', '第二个问题']);
    const answer = answerCard(page, language);
    const composer = page.locator('.assistant-composer');
    await expect
      .poll(async () => {
        const reply = (await answer.boundingBox())!;
        const input = (await composer.boundingBox())!;
        return reply.y + reply.height - input.y;
      })
      .toBeLessThanOrEqual(0);
    // The input stays pinned to the bottom of the view.
    const input = (await composer.boundingBox())!;
    expect(Math.abs(input.y + input.height - 640)).toBeLessThanOrEqual(2);
  });

/** The box of a field's label text and of the field itself. */
async function labelAndField(field: Locator) {
  return field.evaluate((input) => {
    const label = input.closest('label')!;
    const range = document.createRange();
    range.selectNodeContents(label.firstChild!);
    const text = range.getBoundingClientRect();
    const box = input.getBoundingClientRect();
    return {
      text: { right: text.right, bottom: text.bottom },
      field: { left: box.left, top: box.top },
    };
  });
}

for (const [width, layout] of [
  [1280, 'puts labels beside fields on desktop'],
  [360, 'stacks labels over fields in the pane'],
] as const)
  test(`settings ${layout}`, async ({ page }) => {
    await page.setViewportSize({ width, height: 800 });
    await page.goto('/');
    await openPage(page, '模型设置');
    await page.getByRole('combobox', { name: '模型服务' }).selectOption('custom');
    const { text, field } = await labelAndField(
      page.getByRole('textbox', { name: 'API Base URL' }),
    );
    if (width >= 960) expect(text.right).toBeLessThanOrEqual(field.left);
    else expect(text.bottom).toBeLessThanOrEqual(field.top);
  });

const PAGES = {
  'zh-CN': { settings: '模型设置', guide: '使用指南' },
  en: { settings: 'Model settings', guide: 'User guide' },
} as const;

for (const language of ['zh-CN', 'en'] as const)
  for (const width of [320, 420])
    for (const screen of ['settings', 'answers', 'guide'] as const)
      test(`${language} ${width}px ${screen}: fits`, async ({ page }) => {
        await useLanguage(page, language);
        if (screen === 'answers')
          await useTestModel(
            page,
            '这是一段回答，带一个很长的地址 https://example.test/' + 'a'.repeat(80),
          );
        await page.setViewportSize({ width, height: 700 });
        await page.goto('/');
        // Two questions: the first answer stays open above the live one.
        if (screen === 'answers') {
          await chat(page, language, ['一个问题', '第二个问题']);
          const earlier = page.locator('.assistant-answer-text');
          expect(await earlier.evaluate((text) => text.scrollWidth <= text.clientWidth)).toBe(true);
        } else await openPage(page, PAGES[language][screen]);
        if (screen === 'settings')
          await page
            .getByRole('combobox', { name: /模型服务|Model service/ })
            .selectOption('custom');
        expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
          width,
        );
      });

test('an earlier answer shows in full, with no scroll box of its own', async ({ page }) => {
  await useTestModel(page, '第一行\n\n' + '一段较长的回答，用于检查高度。\n\n'.repeat(40));
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/');
  await chat(page, 'zh-CN', ['一个问题', '第二个问题']);
  const earlier = page.locator('.assistant-answer-text');
  await expect(earlier).toContainText('第一行');
  expect(await earlier.evaluate((text) => text.scrollHeight <= text.clientHeight)).toBe(true);
});

for (const width of [1280, 360])
  test(`${width}px: focuses the page heading after navigating`, async ({ page }) => {
    await page.setViewportSize({ width, height: 760 });
    await page.goto('/');
    for (const [name, heading] of [
      ['模型设置', '模型设置'],
      ['使用指南', '使用指南'],
    ]) {
      await openPage(page, name);
      await expect(page.getByRole('heading', { level: 1, name: heading })).toBeFocused();
    }
    await page.getByRole('button', { name: '返回工作台' }).click();
    await expect(page.getByRole('heading', { level: 1, name: 'Word 工作台' })).toBeFocused();
  });

/** Visible text whose contrast against its nearest opaque background is below AA. */
function lowContrast(page: Page) {
  return page.evaluate(() => {
    const parse = (value: string) => {
      const match = /rgba?\(([^)]+)\)/.exec(value);
      if (!match) return null;
      const [r, g, b, a = 1] = match[1]
        .split(/[\s,/]+/)
        .filter(Boolean)
        .map(Number);
      return { r, g, b, a };
    };
    const luminance = ({ r, g, b }: { r: number; g: number; b: number }) => {
      const f = (v: number) => {
        const c = v / 255;
        return c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4;
      };
      return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b);
    };
    const background = (element: Element) => {
      for (let node: Element | null = element; node; node = node.parentElement) {
        const colour = parse(getComputedStyle(node).backgroundColor);
        if (colour && colour.a > 0.9) return colour;
      }
      return { r: 255, g: 255, b: 255, a: 1 };
    };
    const skipped =
      '[aria-hidden="true"], .sr-only, .visually-hidden, .slide-canvas, .ppt-slide-map, svg, :disabled, [aria-disabled="true"], fieldset:disabled';
    const failures: string[] = [];
    for (const element of document.querySelectorAll('body *')) {
      const text = [...element.childNodes]
        .filter((node) => node.nodeType === Node.TEXT_NODE)
        .map((node) => node.textContent!.trim())
        .join('');
      if (!text || element.closest(skipped)) continue;
      const style = getComputedStyle(element);
      const box = element.getBoundingClientRect();
      if (!box.width || !box.height || style.visibility === 'hidden' || Number(style.opacity) < 1)
        continue;
      const fg = parse(style.color);
      if (!fg) continue;
      const [hi, lo] = [luminance(fg), luminance(background(element))].sort((x, y) => y - x);
      const ratio = (hi + 0.05) / (lo + 0.05);
      const size = parseFloat(style.fontSize);
      const large = size >= 24 || (size >= 18.66 && Number(style.fontWeight) >= 600);
      if (ratio < (large ? 3 : 4.5))
        failures.push(
          `${ratio.toFixed(2)} "${text.slice(0, 24)}" ${style.color} <${element.tagName}>`,
        );
    }
    return failures;
  });
}

for (const colorScheme of ['light', 'dark'] as const)
  test.describe(`${colorScheme} theme`, () => {
    test.use({ colorScheme });
    test('text meets AA contrast on the main screens', async ({ page }) => {
      await useTestModel(page, '这是回答。\n\n- 第一点\n- 第二点');
      await page.setViewportSize({ width: 1280, height: 860 });
      await page.goto('/?demo-host=word');
      await startWith(page, '改写润色');
      await expect(page.locator('.result-content')).toBeVisible();
      const failures: Record<string, string[]> = { work: await lowContrast(page) };
      await openPage(page, '模型设置');
      await page.getByRole('combobox', { name: '模型服务' }).selectOption('custom');
      failures.settings = await lowContrast(page);
      await page.getByRole('button', { name: '返回工作台', exact: true }).click();
      // An earlier answer, open, and the live one.
      await chat(page, 'zh-CN', ['一个问题', '第二个问题']);
      failures.answers = await lowContrast(page);
      await openPage(page, '使用指南');
      failures.guide = await lowContrast(page);
      expect(failures).toEqual({ work: [], settings: [], answers: [], guide: [] });
    });

    test('text meets AA contrast on the deck preview', async ({ page }) => {
      // The demo model draws the sample deck.
      await page.setViewportSize({ width: 1280, height: 860 });
      await page.goto('/?demo-host=powerpoint');
      const deck = await buildDeck(page, '做一份季度经营汇报');
      await expect(deck.getByRole('figure', { name: '第 1 页预览' })).toBeVisible();
      expect(await lowContrast(page)).toEqual([]);
    });
  });
