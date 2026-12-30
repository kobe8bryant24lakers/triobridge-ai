// A result card in a narrow pane: its text gets the pane's width, its header and buttons stay
// whole in both languages, and in dark mode it is dark.
import { expect, test, type Locator, type Page } from '@playwright/test';
import {
  askFormula,
  askTable,
  chooseAction,
  lowContrast,
  send,
  startWith,
  useLanguage,
  useOfficeWidths,
  useTestModel,
  useWideFont,
} from './shell-helpers';

const rewritten = async (page: Page, language: 'zh-CN' | 'en') => {
  await startWith(page, language === 'en' ? 'Rewrite' : '改写润色');
  const card = page.getByRole('region', {
    name: language === 'en' ? 'Draft' : '草稿',
    exact: true,
  });
  await expect(card.getByRole('group', { name: /^(写入|Write)$/ })).toBeVisible();
  return card;
};
const content = (card: Locator) =>
  card.getByRole('region', { name: /^(结果内容|Result content)$/ });

test('a request that fits on one line stays on one line', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto('/?demo-host=word&demo-office=older');
  await send(page, '把这段话改得更正式一些');
  const words = page.locator('.assistant-message-text').first();
  await expect(words).toHaveText('把这段话改得更正式一些');
  const { height, line } = await words.evaluate((bubble) => {
    const style = getComputedStyle(bubble);
    return {
      height: bubble.clientHeight - parseFloat(style.paddingTop) - parseFloat(style.paddingBottom),
      line: parseFloat(style.lineHeight),
    };
  });
  expect(height).toBeLessThan(line * 1.5);
});

test('a rewrite gets at least 84% of a 360px pane', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto('/?demo-host=word&demo-office=older');
  const card = await rewritten(page, 'zh-CN');
  const width = await content(card).evaluate((element) => {
    const { paddingLeft, paddingRight } = getComputedStyle(element);
    return element.clientWidth - parseFloat(paddingLeft) - parseFloat(paddingRight);
  });
  expect(width / 360).toBeGreaterThanOrEqual(0.84);
});

for (const language of ['zh-CN', 'en'] as const)
  test(`${language}: the header is one row at 360px, before and after writing`, async ({
    page,
  }) => {
    await useLanguage(page, language);
    await page.setViewportSize({ width: 360, height: 720 });
    await page.goto('/?demo-host=word&demo-office=older');
    await useWideFont(page);
    const card = await rewritten(page, language);
    const height = () =>
      card.locator('.result-header').evaluate((header) => (header as HTMLElement).offsetHeight);
    expect(await height()).toBeLessThanOrEqual(36);
    await card.getByRole('button', { name: /^(替换选区|Replace selection)$/ }).click();
    await expect(card.getByText(/^(已替换选区|Selection replaced)$/)).toBeVisible();
    expect(await height()).toBeLessThanOrEqual(36);
  });

test('the space around a result is even', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto('/?demo-host=word&demo-office=older');
  const card = await rewritten(page, 'zh-CN');
  const gaps = await card.evaluate((element) => {
    const at = (selector: string) => element.querySelector(selector)!.getBoundingClientRect();
    return {
      above: at('.result-content').top - at('.result-header').bottom,
      below: at('.result-check').top - at('.result-content').bottom,
      footer: at('.action-footer__row').top - at('.result-model').bottom,
    };
  });
  for (const [name, gap] of Object.entries(gaps)) {
    expect(gap, name).toBeGreaterThanOrEqual(4);
    expect(gap, name).toBeLessThanOrEqual(16);
  }
});

for (const width of [320, 360])
  for (const [language, starter, label] of [
    ['en', 'Rewrite', 'Replace selection'],
    ['zh-CN', '改写润色', '替换选区'],
  ] as const)
    test(`${width}px ${language}: the main write shows its whole name`, async ({ page }) => {
      await useLanguage(page, language);
      await page.setViewportSize({ width, height: 720 });
      await page.goto('/?demo-host=word&demo-office=older');
      await useOfficeWidths(page);
      await startWith(page, starter);
      const words = page.getByRole('button', { name: label, exact: true }).locator('span');
      await expect(words).toBeVisible();
      expect(await words.evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true);
    });

test('a long target shortens the write button, never Copy or Discard', async ({ page }) => {
  await useLanguage(page, 'en');
  await page.setViewportSize({ width: 320, height: 720 });
  await page.goto('/?demo-host=excel');
  await useWideFont(page);
  await askFormula(page, 'Sum B2:B4');
  const card = page.getByRole('region', { name: 'Formula', exact: true });
  const footer = card.getByRole('group', { name: 'Write', exact: true });
  const write = footer.getByRole('button', { name: 'Write to Sales Summary!B6' });
  await expect(write).toBeVisible();
  // 放弃 lines its word up with the text above, so its button may reach into the card's padding.
  const edge = (await card.boundingBox())!;
  for (const name of ['More ways to write', 'Copy', 'Discard']) {
    const button = footer.getByRole('button', { name, exact: true });
    const box = (await button.boundingBox())!;
    expect(box.x + box.width, name).toBeLessThanOrEqual(edge.x + edge.width + 0.5);
    expect(await button.evaluate((el) => el.scrollWidth <= el.clientWidth), name).toBe(true);
  }
  // One row: the buttons share a middle.
  const middle = async (button: Locator) => {
    const box = (await button.boundingBox())!;
    return box.y + box.height / 2;
  };
  expect(
    Math.abs(
      (await middle(write)) - (await middle(footer.getByRole('button', { name: 'Discard' }))),
    ),
  ).toBeLessThanOrEqual(1);
});

test('a long formula wraps inside its bar', async ({ page }) => {
  await page.setViewportSize({ width: 320, height: 720 });
  await page.goto('/?demo-host=excel');
  await page.getByLabel('示例文档').selectOption('complex');
  await askFormula(page, '计算华东的差额率');
  const card = page.getByRole('region', { name: '公式', exact: true });
  const bar = card.locator('.formula-bar');
  await expect(bar).toContainText('IFERROR');
  expect(await bar.evaluate((el) => el.scrollWidth <= el.clientWidth)).toBe(true);
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(320);
});

test.describe('in dark mode', () => {
  test.use({ colorScheme: 'dark' });
  const DARK_CARD = 'rgb(27, 34, 51)';

  test('text, answers and formulas are dark, and formatted answers stay readable', async ({
    page,
  }) => {
    await useTestModel(
      page,
      '## 结论\n\n**华东**最高，见[说明](https://example.test/a)。\n\n| 区域 | 合计 |\n| --- | --- |\n| 华东 | 468 |\n\n`=SUM(B2:B4)`\n\n> 引用一行',
    );
    await page.setViewportSize({ width: 360, height: 720 });
    await page.goto('/?demo-host=word&demo-office=older');
    await chooseAction(page, '提问');
    await send(page, '重点是什么？');
    const answer = page.getByRole('region', { name: '回答', exact: true });
    await expect(content(answer).getByRole('table')).toBeVisible();
    // No box of its own: the card's colour shows through.
    const ground = (card: Locator) =>
      content(card).evaluate((element) => {
        for (let node: Element | null = element; node; node = node.parentElement) {
          const colour = getComputedStyle(node).backgroundColor;
          if (colour !== 'rgba(0, 0, 0, 0)') return colour;
        }
        return '';
      });
    expect(await ground(answer)).toBe(DARK_CARD);
    expect(await lowContrast(page)).toEqual([]);
  });

  test('a report and a new sheet follow the theme too', async ({ page }) => {
    await page.setViewportSize({ width: 1280, height: 860 });
    await page.goto('/?demo-host=word&demo-office=older');
    await chooseAction(page, '写报告');
    await send(page, '项目验收报告');
    await expect(page.locator('.report-preview')).toBeVisible();
    expect(await lowContrast(page)).toEqual([]);
    await page.goto('/?demo-host=excel');
    await askTable(page, '项目进度表');
    await expect(page.locator('.table-preview')).toBeVisible();
    expect(await lowContrast(page)).toEqual([]);
  });
});

test("a message's action and what was read sit on one line", async ({ page }) => {
  await page.setViewportSize({ width: 460, height: 640 });
  await page.goto('/?demo-host=excel');
  await askFormula(page, '求和 B2:B4');
  const meta = page.locator('.assistant-message-meta');
  await expect(meta.getByRole('button', { name: /^目标 / })).toBeVisible();
  const bottoms = await meta.evaluate((line) =>
    [line.querySelector('.assistant-message-tag')!, line.querySelector('.assistant-chip')!].map(
      (part) => {
        const text = document.createRange();
        text.selectNodeContents(part.firstChild!);
        return text.getBoundingClientRect().bottom;
      },
    ),
  );
  expect(Math.abs(bottoms[0] - bottoms[1])).toBeLessThan(0.3);
});
