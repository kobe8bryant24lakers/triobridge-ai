// The pages beside the workbench (Settings, Chat, Guide) and the rules shared by every
// screen: fields read in regular weight, pages fit narrow panes, focus and scroll behave.
import { expect, test, type Locator, type Page } from '@playwright/test';
import { openPage, useLanguage, useTestModel } from './shell-helpers';

const weight = (locator: Locator) =>
  locator.evaluate((element) => getComputedStyle(element).fontWeight);

const CHAT = {
  'zh-CN': { page: '对话模式', input: '你的问题', send: '发送' },
  en: { page: 'Chat', input: 'Your message', send: 'Send' },
} as const;

/** Opens Chat and sends each question, waiting for its answer. */
async function chat(page: Page, language: 'zh-CN' | 'en', questions: string[]) {
  const copy = CHAT[language];
  await openPage(page, copy.page);
  const input = page.getByLabel(copy.input);
  for (const [index, question] of questions.entries()) {
    await input.fill(question);
    await page.getByRole('button', { name: copy.send, exact: true }).click();
    await expect(page.locator('.conversation-answer')).toHaveCount(index + 1);
    // Wait for the answer itself, not the pending 正在回答… line.
    await expect(page.locator('.conversation-pending')).toHaveCount(0);
    await expect(page.locator('.conversation-answer').last()).toContainText('回答');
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
  await openPage(page, '对话模式');
  expect(await height(page.getByRole('button', { name: '发送', exact: true }))).toBe(36);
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
    const answer = page.locator('.conversation-answer').last();
    const composer = page.locator('.conversation-composer');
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

test('chat keeps no bubbles', async ({ page }) => {
  await useTestModel(page, '回答。');
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/');
  await chat(page, 'zh-CN', ['一个问题']);
  const transcript = (await page.getByRole('log', { name: '对话记录' }).boundingBox())!;
  const question = page.locator('.conversation-question').first();
  // Your message spans the list on the surface colour; the answer sits on the page.
  expect((await question.boundingBox())!.width).toBeGreaterThanOrEqual(transcript.width - 16);
  expect(await question.evaluate((element) => getComputedStyle(element).backgroundColor)).toBe(
    'rgb(243, 245, 250)',
  );
  const answer = page.locator('.conversation-answer').first();
  expect(await answer.evaluate((element) => getComputedStyle(element).backgroundColor)).toBe(
    'rgba(0, 0, 0, 0)',
  );
});

const PAGES = {
  'zh-CN': { settings: '模型设置', chat: '对话模式', guide: '使用指南' },
  en: { settings: 'Model settings', chat: 'Chat', guide: 'User guide' },
} as const;

for (const language of ['zh-CN', 'en'] as const)
  for (const width of [320, 420])
    for (const screen of ['settings', 'chat', 'chat with an answer', 'guide'] as const)
      test(`${language} ${width}px ${screen}: fits`, async ({ page }) => {
        await useLanguage(page, language);
        if (screen === 'chat with an answer')
          await useTestModel(
            page,
            '这是一段回答，带一个很长的地址 https://example.test/' + 'a'.repeat(80),
          );
        await page.setViewportSize({ width, height: 700 });
        await page.goto('/');
        if (screen === 'chat with an answer') await chat(page, language, ['一个问题']);
        else await openPage(page, PAGES[language][screen]);
        if (screen === 'settings')
          await page
            .getByRole('combobox', { name: /模型服务|Model service/ })
            .selectOption('custom');
        expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
          width,
        );
      });

for (const width of [1280, 360])
  test(`${width}px: focuses the page heading after navigating`, async ({ page }) => {
    await page.setViewportSize({ width, height: 760 });
    await page.goto('/');
    for (const [name, heading] of [
      ['模型设置', '模型设置'],
      ['对话模式', '对话模式'],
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
      await page.getByRole('button', { name: '读取示例选区', exact: true }).click();
      await page.getByRole('button', { name: '生成预览', exact: true }).click();
      await expect(page.locator('.result-content')).toBeVisible();
      const failures: Record<string, string[]> = { work: await lowContrast(page) };
      await openPage(page, '模型设置');
      await page.getByRole('combobox', { name: '模型服务' }).selectOption('custom');
      failures.settings = await lowContrast(page);
      await chat(page, 'zh-CN', ['一个问题']);
      failures.chat = await lowContrast(page);
      await openPage(page, '使用指南');
      failures.guide = await lowContrast(page);
      expect(failures).toEqual({ work: [], settings: [], chat: [], guide: [] });
    });

    test('text meets AA contrast on the deck preview', async ({ page }) => {
      // The demo model draws the sample deck.
      await page.setViewportSize({ width: 1280, height: 860 });
      await page.goto('/?demo-host=powerpoint');
      await page.getByRole('textbox', { name: '演示要求', exact: true }).fill('季度经营汇报');
      await page.getByRole('button', { name: '生成整套 PPT', exact: true }).click();
      await expect(page.getByRole('figure', { name: '第 1 页预览' })).toBeVisible();
      expect(await lowContrast(page)).toEqual([]);
    });
  });
