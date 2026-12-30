// The pages beside the workbench (Settings, Guide), answers in the box, and the rules shared
// by every screen: fields read in regular weight, pages fit narrow panes, focus and scroll behave.
import { expect, test, type Locator, type Page } from '@playwright/test';
import {
  OLDER_WORD,
  buildDeck,
  chooseAction,
  chooseService,
  lowContrast,
  openAdvanced,
  openMoreTools,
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

/** The heights and type sizes of the visible text fields and selects in `root`. */
const fieldSizes = (root: Locator) =>
  root.locator('input, select, textarea').evaluateAll((fields) => {
    const boxless = ['checkbox', 'radio', 'color', 'file'];
    const shown = fields.filter(
      (field) =>
        (field as HTMLElement).offsetParent !== null &&
        !boxless.includes((field as HTMLInputElement).type),
    );
    const of = (values: (string | number)[]) => [...new Set(values)].sort();
    return {
      count: shown.length > 3,
      heights: of(
        shown
          .filter((field) => field.tagName !== 'TEXTAREA')
          .map((field) => (field as HTMLElement).offsetHeight),
      ),
      type: of(shown.map((field) => getComputedStyle(field).fontSize)),
    };
  });

for (const width of [360, 1280])
  test(`${width}px: fields are as tall as the buttons beside them, in one type size`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height: 860 });
    await page.goto('/?demo-host=powerpoint');
    // A deck's card with everything open: the shown slide's fields and the design's.
    const deck = await buildDeck(page, '做一份季度经营汇报');
    if (width < 960) await deck.getByRole('heading', { name: '修改第 1 页' }).click();
    await deck.getByRole('button', { name: '设计', exact: true }).click();
    expect(await fieldSizes(deck)).toEqual({ count: true, heights: [36], type: ['14px'] });
    await openPage(page, '模型设置');
    await chooseService(page, '其他兼容服务');
    await openAdvanced(page);
    expect(await fieldSizes(page.locator('.settings-page'))).toEqual({
      count: true,
      heights: [36],
      type: ['14px'],
    });
  });

test('a primary button that cannot be used yet is quiet, not a faded indigo', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 760 });
  await page.goto('/?demo-host=powerpoint');
  const look = (button: Locator) =>
    button.evaluate((element) => {
      const { opacity, backgroundColor } = getComputedStyle(element);
      return { opacity, backgroundColor };
    });
  const quiet = { opacity: '1', backgroundColor: 'rgb(225, 230, 241)' };
  await openMoreTools(page, '页面工具');
  await page.getByRole('button', { name: '读取页面与对象' }).click();
  const propose = page.getByRole('button', { name: '生成局部修改方案' });
  await expect(propose).toBeDisabled();
  // The fill changes over 120ms.
  await expect.poll(() => look(propose)).toEqual(quiet);
  // A result that can't be written as it stands: its button and its arrow both step back.
  await page.goto(OLDER_WORD);
  await startWith(page, '改写润色');
  const write = page.getByRole('button', { name: '替换选区' });
  await page.getByRole('button', { name: '编辑', exact: true }).click();
  await page.getByLabel('编辑结果').fill('');
  await expect(write).toBeDisabled();
  await expect.poll(() => look(write)).toEqual(quiet);
  await expect(page.getByRole('button', { name: '更多写入方式' })).toHaveClass(
    /ui-button--secondary/,
  );
});

test('labelled fields read in regular weight', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=word');
  // A field wrapped in its (bold) label on the work page.
  expect(await weight(page.getByRole('combobox', { name: '示例文档' }))).toBe('400');
  await page.getByRole('button', { name: '模型设置', exact: true }).click();
  await chooseService(page, '其他兼容服务');
  expect(await weight(page.getByRole('textbox', { name: 'API Base URL' }))).toBe('400');
});

for (const language of ['zh-CN', 'en'] as const)
  test(`${language} 320px: the newest answer clears the pinned input`, async ({ page }) => {
    await useLanguage(page, language);
    await useTestModel(page, '这是一段简短的回答，用于检查输入框不会遮住它。'.repeat(3));
    await page.setViewportSize({ width: 320, height: 640 });
    await page.goto(OLDER_WORD);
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
    await chooseService(page, '其他兼容服务');
    const { text, field } = await labelAndField(
      page.getByRole('textbox', { name: 'API Base URL' }),
    );
    if (width >= 960) expect(text.right).toBeLessThanOrEqual(field.left);
    else expect(text.bottom).toBeLessThanOrEqual(field.top);
  });

for (const width of [1280, 360])
  test(`${width}px: every card in Settings has the same edges`, async ({ page }) => {
    await page.setViewportSize({ width, height: 800 });
    await page.goto('/');
    await openPage(page, '模型设置');
    const edges = await page.locator('.settings-section').evaluateAll((cards) =>
      cards.map((card) => {
        const { left, right } = card.getBoundingClientRect();
        return [left, right].map(Math.round).join('–');
      }),
    );
    expect(edges.length).toBeGreaterThan(2);
    expect(new Set(edges).size).toBe(1);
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
        await page.goto(screen === 'answers' ? OLDER_WORD : '/');
        // Two questions: the first answer stays open above the live one.
        if (screen === 'answers') {
          await chat(page, language, ['一个问题', '第二个问题']);
          const earlier = page.locator('.assistant-answer-text');
          expect(await earlier.evaluate((text) => text.scrollWidth <= text.clientWidth)).toBe(true);
        } else await openPage(page, PAGES[language][screen]);
        if (screen === 'settings') {
          await chooseService(page, /^(其他兼容服务|Another service)$/);
          await openAdvanced(page);
        }
        expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
          width,
        );
      });

test('an earlier answer shows in full, with no scroll box of its own', async ({ page }) => {
  await useTestModel(page, '第一行\n\n' + '一段较长的回答，用于检查高度。\n\n'.repeat(40));
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto(OLDER_WORD);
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

for (const colorScheme of ['light', 'dark'] as const)
  test.describe(`${colorScheme} theme`, () => {
    test.use({ colorScheme });
    test('text meets AA contrast on the main screens', async ({ page }) => {
      await useTestModel(page, '这是回答。\n\n- 第一点\n- 第二点');
      await page.setViewportSize({ width: 1280, height: 860 });
      await page.goto(OLDER_WORD);
      await startWith(page, '改写润色');
      await expect(page.locator('.result-content')).toBeVisible();
      const failures: Record<string, string[]> = { work: await lowContrast(page) };
      await openPage(page, '模型设置');
      await page.getByRole('button', { name: '换一家' }).click();
      await openAdvanced(page);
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
