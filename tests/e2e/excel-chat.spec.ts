// Excel's conversation: what a change to the workbook looks like before and after it is made, in
// both modes, languages and themes, in the narrowest pane and in a wide window.
import { expect, test, type Page } from '@playwright/test';
import {
  lowContrast,
  openPlus,
  send,
  startWith,
  useLanguage,
  useTestModel,
  useWideFont,
} from './shell-helpers';

type Language = 'zh-CN' | 'en';
const say = (language: Language, zh: string, en: string) => (language === 'en' ? en : zh);
const answer = (page: Page) => page.getByRole('region', { name: /^(回答|Answer)$/ }).last();
const noOverflow = async (page: Page) =>
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
    page.viewportSize()!.width,
  );
/** Whether a button shows whole between the header and the pinned box. */
const inView = (page: Page, name: string | RegExp) =>
  answer(page)
    .getByRole('button', { name })
    .evaluate((element) => {
      const { top, bottom } = element.getBoundingClientRect();
      const header = document.querySelector('.app-header')!.getBoundingClientRect().bottom;
      const box = document.querySelector('.assistant-composer')!.getBoundingClientRect().top;
      return top >= header && bottom <= box + 1;
    });
const auto = (page: Page) =>
  page.addInitScript(() => localStorage.setItem('triobridge.edit-mode.v1', 'auto'));

for (const language of ['zh-CN', 'en'] as const)
  for (const theme of ['light', 'dark'] as const)
    test(`Ask first: a list to apply, fit for 320px (${language}, ${theme})`, async ({ page }) => {
      await useLanguage(page, language);
      await page.emulateMedia({ colorScheme: theme });
      await page.setViewportSize({ width: 320, height: 640 });
      await page.goto('/?demo-host=excel');
      await useWideFont(page);
      await send(page, say(language, '加一列合计，并画一张图', 'Add a total and a chart'));
      const apply = say(language, '应用 2 项改动', 'Apply 2 changes');
      await expect(answer(page).getByRole('button', { name: apply })).toBeEnabled();
      await expect.poll(() => inView(page, apply)).toBe(true);
      expect(await lowContrast(page)).toEqual([]);
      // What it does to the first cells is one click away.
      await answer(page)
        .getByText(say(language, '查看改动', 'Show changes'))
        .first()
        .click();
      await expect(answer(page).locator('.chat-answer__cells ins').first()).toBeVisible();
      await noOverflow(page);
      expect(await lowContrast(page)).toEqual([]);
      await answer(page).getByRole('button', { name: apply }).click();
      const undo = say(language, '撤销', 'Undo');
      await expect(answer(page).getByRole('button', { name: undo })).toBeEnabled();
      await noOverflow(page);
      expect(await lowContrast(page)).toEqual([]);
      const go = answer(page).getByRole('button', {
        name: say(language, '去看单元格', 'Go to cells'),
      });
      await go.first().click();
      await answer(page).getByRole('button', { name: undo }).click();
      await expect(
        answer(page).getByText(
          say(language, '已撤销，工作簿和之前一样。', 'Undone. The workbook is as it was.'),
        ),
      ).toBeVisible();
      await noOverflow(page);
    });

for (const width of [320, 1280])
  test(`Auto-edit: a new sheet shows its first rows (${width}px)`, async ({ page }) => {
    await auto(page);
    await useTestModel(
      page,
      JSON.stringify({
        think: '没有现成的数据，所以先搭好表格。',
        say: '建好了月度预算，金额是示例。',
        changes: [
          {
            op: 'sheet',
            name: '月度预算',
            headers: ['类别', '计划', '实际', '剩余', '备注', '负责人'],
            rows: Array.from({ length: 12 }, (_, i) => [
              `很长的类别名称，写了不止一行 ${i + 1}`,
              ...[1000 + i, 900 + i, `=B${i + 2}-C${i + 2}`, '无', '王'],
            ]),
            formats: [null, 'currency', 'currency', 'currency', null, null],
            total: true,
          },
          { op: 'chart', type: 'column', data: '月度预算', values: ['计划', '实际'] },
        ],
      }),
    );
    await page.setViewportSize({ width, height: 760 });
    await page.goto('/?demo-host=excel');
    await startWith(page, '新建一张表…');
    await send(page, '做一张月度预算表');
    await expect(answer(page).getByText('建好了月度预算，金额是示例。')).toBeVisible();
    const table = answer(page).getByRole('table').first();
    await expect(table.getByRole('columnheader', { name: '类别' })).toBeVisible();
    // A wide table scrolls in its own place.
    const room = (await answer(page).boundingBox())!;
    const place = (await answer(page).locator('.chat-answer__sheet').first().boundingBox())!;
    expect(place.x + place.width).toBeLessThanOrEqual(room.x + room.width + 1);
    await noOverflow(page);
    await expect(answer(page).getByRole('button', { name: '撤销' })).toBeEnabled();
    await expect(page.locator('.demo-document')).toContainText('月度预算');
  });

test('cells that an answer names are pressed, in either theme', async ({ page }) => {
  await useTestModel(
    page,
    JSON.stringify({ say: '华东最高，**468**（销售汇总!B5）。', changes: [] }),
  );
  await page.setViewportSize({ width: 360, height: 640 });
  await page.goto('/?demo-host=excel');
  await send(page, '哪个区域最高？');
  const cell = answer(page).getByRole('button', { name: '销售汇总!B5' });
  for (const colorScheme of ['light', 'dark'] as const) {
    await page.emulateMedia({ colorScheme });
    await expect(cell).toBeVisible();
    expect(await lowContrast(page)).toEqual([]);
  }
  // It sits in its line of text and doesn't push it apart.
  const { lines, height, line } = await cell.evaluate((element) => ({
    lines: element.getClientRects().length,
    height: element.getBoundingClientRect().height,
    line: parseFloat(getComputedStyle(element.parentElement!).lineHeight),
  }));
  expect(lines).toBe(1);
  expect(height).toBeLessThanOrEqual(line + 1);
  await cell.click();
  await expect(page.locator('.demo-workbook [data-selected]')).toHaveText('468');
});

for (const language of ['zh-CN', 'en'] as const)
  test(`only the selected cells: said above the box, and let go of (${language})`, async ({
    page,
  }) => {
    await useLanguage(page, language);
    await page.setViewportSize({ width: 320, height: 640 });
    await page.goto('/?demo-host=excel');
    await useWideFont(page);
    await page.getByRole('button', { name: /^(添加内容|Add content)$/ }).click();
    await page
      .getByRole('menuitemcheckbox', {
        name: say(language, '只看选中的单元格', 'Selected cells only'),
      })
      .click();
    const back = page.getByRole('button', {
      name: say(language, '看整个工作簿', 'Use the whole workbook'),
    });
    await expect(back).toBeVisible();
    await noOverflow(page);
    expect(await lowContrast(page)).toEqual([]);
    await back.click();
    await expect(back).toBeHidden();
  });

test('files go with a request in Excel, too', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 640 });
  await page.goto('/?demo-host=excel');
  await openPlus(page, '参考文件…');
  await expect(page.locator('.assistant-panel')).toBeVisible();
  await noOverflow(page);
});
