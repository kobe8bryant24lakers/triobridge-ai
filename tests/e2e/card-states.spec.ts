// A card's states: stuck, waiting and written. Each fits the narrowest pane in both languages,
// keeps its buttons in reach, and stays readable in both themes.
import { expect, test, type Locator, type Page } from '@playwright/test';
import {
  lowContrast,
  openPlus,
  send,
  startWith,
  useLanguage,
  useOfficeWidths,
  useTestModel,
} from './shell-helpers';

const LANGUAGES = ['zh-CN', 'en'] as const;
type Language = (typeof LANGUAGES)[number];
const say = (language: Language, zh: string, en: string) => (language === 'en' ? en : zh);
const MODEL_URL = 'https://example.test/v1/chat/completions';

const card = (page: Page, name: RegExp) => page.getByRole('region', { name });
const RESULT = /^(结果|Result)$/;
const DRAFT = /^(草稿|Draft)$/;
const OUTLINE = JSON.stringify({
  title: 'Quarterly report',
  sections: ['Revenue', 'Costs', 'Risks', 'Next steps'].map((heading) => ({
    heading,
    points: ['First point', 'Second point'],
    sources: [],
  })),
});

/** Answers each request in turn: a reply, or an HTTP status. The last one repeats. */
async function answers(page: Page, ...replies: (string | number)[]) {
  let next = 0;
  await page.unroute(MODEL_URL);
  await page.route(MODEL_URL, (route) => {
    const answer = replies[Math.min(next++, replies.length - 1)];
    return typeof answer === 'number'
      ? route.fulfill({ status: answer, json: {} })
      : route.fulfill({ json: { choices: [{ message: { content: answer } }] } });
  });
}

const noSideways = (page: Page) =>
  page.evaluate(() => document.documentElement.scrollWidth <= document.documentElement.clientWidth);

/** What leaves the card, or is cut off inside it. */
const cutOff = (root: Locator) =>
  root.evaluate((element) => {
    const edge = element.getBoundingClientRect();
    return [...element.querySelectorAll<HTMLElement>('*')]
      .filter((part) => {
        // The result itself scrolls or wraps in its own box, and some words are for the ear only.
        if (!part.offsetParent || part.closest('[role="region"] [role="region"], .sr-only'))
          return false;
        const { left, right } = part.getBoundingClientRect();
        const cut =
          part.scrollWidth > part.clientWidth + 1 && getComputedStyle(part).overflowX === 'hidden';
        return cut || left < edge.left - 1 || right > edge.right + 1;
      })
      .map((part) => part.outerHTML.slice(0, 140));
  });

/** Whether a control is whole in the window, between the header and the request box. */
const inReach = (control: Locator) =>
  control.evaluate((element) => {
    const { top, bottom } = element.getBoundingClientRect();
    const header = document.querySelector('.app-header')!.getBoundingClientRect().bottom;
    const box = document.querySelector('.assistant-composer')!.getBoundingClientRect().top;
    return top >= header && bottom <= box + 1;
  });

test.describe('stuck', () => {
  for (const language of LANGUAGES)
    for (const width of [320, 360])
      test(`${language} ${width}px: a stuck card fits, alone and on a result`, async ({ page }) => {
        await useLanguage(page, language);
        await useTestModel(page, 'unused');
        await answers(page, 401, 'A clearer version of the text.', 401);
        await page.setViewportSize({ width, height: 640 });
        await page.goto('/?demo-host=word');
        await useOfficeWidths(page);
        await startWith(page, say(language, '改写润色', 'Rewrite'));
        const alone = card(page, RESULT);
        await expect(alone.getByRole('alert')).toBeVisible();
        expect(await cutOff(alone)).toEqual([]);
        expect(await noSideways(page)).toBe(true);
        await alone.getByRole('button', { name: /^(重试|Try again)$/ }).click();
        const draft = card(page, DRAFT);
        await expect(draft.locator('.action-footer')).toBeVisible();
        await send(page, say(language, '再短一点', 'Shorter'));
        await expect(draft.getByRole('alert')).toBeVisible();
        expect(await cutOff(draft)).toEqual([]);
        expect(await noSideways(page)).toBe(true);
        for (const name of [/^(更新密钥|Update the key)$/, /^(替换选区|Replace selection)$/])
          expect(await inReach(draft.getByRole('button', { name }))).toBe(true);
      });

  for (const colorScheme of ['light', 'dark'] as const)
    test.describe(`${colorScheme} theme`, () => {
      test.use({ colorScheme });
      test('passes AA contrast, alone, on a result and once the model has changed', async ({
        page,
      }) => {
        await useTestModel(page, 'unused');
        await answers(page, 401, '更清楚的正文。', 401, '更清楚的正文。');
        await page.setViewportSize({ width: 360, height: 700 });
        await page.goto('/?demo-host=word');
        await startWith(page, '改写润色');
        const alone = card(page, RESULT);
        await expect(alone.getByRole('alert')).toBeVisible();
        const failures: Record<string, string[]> = { alone: await lowContrast(page) };
        await alone.getByRole('button', { name: '重试' }).click();
        const draft = card(page, DRAFT);
        await expect(draft.locator('.action-footer')).toBeVisible();
        await send(page, '再短一点');
        await expect(draft.getByRole('alert')).toBeVisible();
        failures.onResult = await lowContrast(page);
        await draft.getByRole('button', { name: '更新密钥' }).click();
        await page.keyboard.type('new-synthetic-key');
        await page.keyboard.press('Enter');
        await expect(draft.getByText('模型设置已更新')).toBeVisible();
        failures.settled = await lowContrast(page);
        expect(failures).toEqual({ alone: [], onResult: [], settled: [] });
      });
    });

  for (const language of LANGUAGES)
    for (const width of [320, 360])
      test(`${language} ${width}px: a report outline's buttons fit one row`, async ({ page }) => {
        await useLanguage(page, language);
        await useTestModel(page, OUTLINE);
        await page.setViewportSize({ width, height: 700 });
        await page.goto('/?demo-host=word');
        await useOfficeWidths(page);
        await startWith(page, say(language, '写报告…', 'Report…'));
        await page
          .getByRole('button', { name: say(language, '先列提纲', 'Outline first') })
          .click();
        await send(page, say(language, '写三季度经营报告', 'Write the quarterly report'));
        const outlined = card(page, RESULT);
        const row = outlined.locator('.action-footer__row');
        await expect(row.getByRole('button')).toHaveCount(3);
        expect((await row.boundingBox())!.height).toBe(36);
        expect(await cutOff(outlined)).toEqual([]);
        expect(await noSideways(page)).toBe(true);
      });

  test("a report outline's build button stays in the window, and a failure beside it", async ({
    page,
  }) => {
    await useTestModel(page, 'unused');
    await answers(page, OUTLINE, 401);
    await page.setViewportSize({ width: 360, height: 640 });
    await page.goto('/?demo-host=word');
    await openPlus(page, '粘贴文字');
    await page.getByRole('textbox', { name: '参考内容' }).fill('九月收入 1840 万。');
    await startWith(page, '写报告…');
    await page.getByRole('button', { name: '先列提纲' }).click();
    await send(page, '写三季度经营报告');
    const outlined = card(page, RESULT);
    const build = outlined.getByRole('button', { name: '按提纲生成报告' });
    await expect(build).toBeEnabled();
    const height = await outlined.evaluate((element) => element.getBoundingClientRect().height);
    expect(height).toBeGreaterThan(640);
    for (const share of [0, 0.5, 0.9]) {
      await page.evaluate((part) => {
        scrollTo(0, (document.documentElement.scrollHeight - innerHeight) * part);
      }, share);
      expect(await inReach(build), `at ${share}`).toBe(true);
    }
    await build.click();
    await expect(outlined.getByRole('alert')).toBeVisible();
    expect(await inReach(outlined.getByRole('button', { name: '更新密钥' }))).toBe(true);
    expect(await cutOff(outlined)).toEqual([]);
  });
});
