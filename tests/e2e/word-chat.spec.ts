// Word's conversation: what a change to the document looks like before and after it is made, in
// both modes, languages and themes, in the narrowest pane and in a wide window.
import { expect, test, type Page } from '@playwright/test';
import {
  chooseService,
  lowContrast,
  openPage,
  openPlus,
  pickTool,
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
    test(`Ask first: marked words to apply, fit for 320px (${language}, ${theme})`, async ({
      page,
    }) => {
      await useLanguage(page, language);
      await page.emulateMedia({ colorScheme: theme });
      await page.setViewportSize({ width: 320, height: 640 });
      await page.goto('/?demo-host=word');
      await useWideFont(page);
      await startWith(page, say(language, '校对全文', 'Proofread the document'));
      const apply = say(language, '应用 3 项改动', 'Apply 3 changes');
      await expect(answer(page).getByRole('button', { name: apply })).toBeEnabled();
      await expect.poll(() => inView(page, apply)).toBe(true);
      // What goes is struck through in its sentence, and what comes is underlined.
      const [gone, added] = [
        answer(page).locator('.chat-answer__marked del').last(),
        answer(page).locator('.chat-answer__marked ins').last(),
      ];
      await expect(gone).toHaveText(say(language, '戶', 'costumer'));
      await expect(added).toHaveText(say(language, '户', 'customer'));
      const line = (locator: typeof gone) =>
        locator.evaluate((element) => getComputedStyle(element).textDecorationLine);
      expect([await line(gone), await line(added)]).toEqual(['line-through', 'underline']);
      await noOverflow(page);
      expect(await lowContrast(page)).toEqual([]);
      await answer(page).getByRole('button', { name: apply }).click();
      const undo = say(language, '撤销', 'Undo');
      await expect(answer(page).getByRole('button', { name: undo })).toBeEnabled();
      await noOverflow(page);
      expect(await lowContrast(page)).toEqual([]);
      // The sample document shows them as Word would, and where one is.
      const page1 = page.locator('.demo-page');
      await expect(page1.locator('ins').first()).toBeVisible();
      await answer(page)
        .getByRole('button', { name: say(language, '在文档中显示', 'Show in Word') })
        .first()
        .click();
      await expect(page1.locator('[data-selected]')).toHaveCount(1);
      await answer(page)
        .getByRole('button', { name: say(language, '接受修订', 'Accept changes') })
        .click();
      await expect(
        answer(page).getByText(say(language, '已接受这些修订。', 'Accepted.')),
      ).toBeVisible();
      await expect(page1.locator('ins')).toHaveCount(0);
      await answer(page).getByRole('button', { name: undo }).click();
      await expect(
        answer(page).getByText(
          say(language, '已撤销，文档和之前一样。', 'Undone. The document is as it was.'),
        ),
      ).toBeVisible();
      await noOverflow(page);
    });

for (const width of [320, 1280])
  test(`a new section shows as it will look (${width}px)`, async ({ page }) => {
    await useTestModel(
      page,
      JSON.stringify({
        think: '计划放在最后，用表格写清负责人和日期。',
        say: '加了一节计划。',
        changes: [
          {
            ...{ op: 'insert', at: 'end' },
            text: '# 计划\n\n分**两步**走，先选址再招聘。\n\n1. 选址\n2. 招聘\n\n| 事项 | 负责人 | 截止 | 说明 |\n| --- | --- | --- | --- |\n| 北区选址并签约 | 王敏 | 三月底 | 预算以外的支出要先报批 |\n| 招聘 | 李强 | 五月 | 分两批 |',
          },
        ],
      }),
    );
    await page.setViewportSize({ width, height: 760 });
    await page.goto('/?demo-host=word');
    await startWith(page, '写一篇新内容…');
    await send(page, '在最后写一节计划');
    await expect(answer(page).getByText('加了一节计划。')).toBeVisible();
    const added = answer(page).locator('.chat-answer__change');
    await expect(added.getByText('计划', { exact: true })).toBeVisible();
    await expect(added.locator('strong')).toHaveText('两步');
    await expect(added).toContainText('2. 招聘');
    // Its heading is none of this page, and a wide table scrolls in its own place.
    await expect(answer(page).getByRole('heading', { name: '计划', exact: true })).toHaveCount(0);
    const room = (await answer(page).boundingBox())!;
    const place = (await added.locator('.chat-answer__sheet').boundingBox())!;
    expect(place.x + place.width).toBeLessThanOrEqual(room.x + room.width + 1);
    await noOverflow(page);
    await answer(page).getByRole('button', { name: '应用 1 项改动' }).click();
    await expect(page.locator('.demo-page')).toContainText('北区选址并签约');
    // Once it is there, it is folded away.
    await expect(answer(page).locator('details')).not.toHaveAttribute('open');
  });

test('paragraphs that an answer names are pressed, in either theme', async ({ page }) => {
  await useTestModel(
    page,
    JSON.stringify({ say: '还没完成的有两件：指南（¶5）和旧表单（**¶6**）。', changes: [] }),
  );
  await page.setViewportSize({ width: 360, height: 640 });
  await page.goto('/?demo-host=word');
  await send(page, '还有什么没完成？');
  const place = answer(page).getByRole('button', { name: '¶5' });
  for (const colorScheme of ['light', 'dark'] as const) {
    await page.emulateMedia({ colorScheme });
    await expect(place).toBeVisible();
    expect(await lowContrast(page)).toEqual([]);
  }
  const { height, line } = await place.evaluate((element) => ({
    height: element.getBoundingClientRect().height,
    line: parseFloat(getComputedStyle(element.parentElement!).lineHeight),
  }));
  expect(height).toBeLessThanOrEqual(line + 1);
  await place.click();
  await expect(page.locator('.demo-page [data-selected]')).toContainText('入门指南');
});

test('many changes are made at once, and the list stays short', async ({ page }) => {
  await auto(page);
  const names = [...'甲乙丙丁戊己庚辛壬癸子丑'];
  await useTestModel(
    page,
    JSON.stringify({
      say: '加好了。',
      changes: names.map((name) => ({ op: 'insert', at: 'end', text: `${name}项说明。` })),
    }),
  );
  await page.setViewportSize({ width: 360, height: 640 });
  await page.goto('/?demo-host=word');
  await send(page, '在最后加十二条说明');
  await expect(answer(page).getByRole('button', { name: '撤销' })).toBeEnabled();
  await expect(answer(page).getByRole('listitem')).toHaveCount(8);
  await answer(page).getByRole('button', { name: '显示其余 4 项改动' }).click();
  await expect(answer(page).getByRole('listitem')).toHaveCount(12);
  await noOverflow(page);
});

for (const language of ['zh-CN', 'en'] as const)
  test(`only the selected text, and tracking: said and kept (${language})`, async ({ page }) => {
    await useLanguage(page, language);
    await page.setViewportSize({ width: 320, height: 640 });
    await page.goto('/?demo-host=word');
    await useWideFont(page);
    const plus = page.getByRole('button', { name: /^(添加内容|Add content)$/ });
    const item = (zh: string, en: string) =>
      page.getByRole('menuitemcheckbox', { name: say(language, zh, en) });
    await plus.click();
    await item('只看选中的文字', 'Selected text only').click();
    const back = page.getByRole('button', {
      name: say(language, '看整篇文档', 'Use the whole document'),
    });
    await expect(back).toBeVisible();
    await noOverflow(page);
    expect(await lowContrast(page)).toEqual([]);
    await back.click();
    await expect(back).toBeHidden();
    await plus.click();
    await expect(item('用修订标出改动', 'Track changes')).toBeChecked();
    await item('用修订标出改动', 'Track changes').click();
    await page.reload();
    await plus.click();
    await expect(item('用修订标出改动', 'Track changes')).not.toBeChecked();
  });

test('files go with a request in Word, and a report has a card of its own', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 640 });
  await page.goto('/?demo-host=word');
  await openPlus(page, '参考文件…');
  await page.getByLabel('选择素材文件', { exact: true }).setInputFiles({
    name: 'notes.md',
    mimeType: 'text/markdown',
    buffer: Buffer.from('九月收入 1840 万。'),
  });
  await expect(page.getByRole('button', { name: '参考文件 · 1', exact: true })).toBeVisible();
  await noOverflow(page);
  await pickTool(page, '写报告|Report');
  await send(page, '写三季度经营报告');
  const report = page.getByRole('region', { name: '报告', exact: true });
  await report.getByRole('button', { name: '插入报告' }).click();
  await expect(report.getByText('已插入报告', { exact: true })).toBeVisible();
  // It is in the document that the conversation goes on with.
  await expect(page.locator('.demo-page')).toContainText('核心结论');
});

test('the conversation survives Settings, and a request that was refused goes on from there', async ({
  page,
}) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/?demo-host=word');
  await openPage(page, '模型设置');
  await chooseService(page, 'DeepSeek');
  await page.route('https://api.deepseek.com/**', (route) =>
    route.fulfill({ json: { choices: [{ message: { content: '可以。' } }] } }),
  );
  await page.keyboard.type('synthetic-key');
  await page.keyboard.press('Enter');
  await expect(page.getByRole('textbox', { name: '输入要求' })).toBeFocused();
  await page.unroute('https://api.deepseek.com/**');
  await page.route('https://api.deepseek.com/**', (route) =>
    route.fulfill({ status: 401, json: { error: 'invalid' } }),
  );
  await send(page, '改正错别字');
  await expect(answer(page).getByRole('alert')).toContainText('API Key 无效');
  await openPage(page, '模型设置');
  await page.getByRole('button', { name: '返回工作台', exact: true }).click();
  await page.unroute('https://api.deepseek.com/**');
  await page.route('https://api.deepseek.com/**', (route) =>
    route.fulfill({
      json: {
        choices: [
          {
            message: {
              content: JSON.stringify({
                say: '改好了。',
                changes: [{ op: 'edit', p: 5, find: '的的', with: '的' }],
              }),
            },
          },
        ],
      },
    }),
  );
  await answer(page).getByRole('button', { name: '重试' }).click();
  await expect(answer(page).getByText('改好了。')).toBeVisible();
  await expect(answer(page).getByRole('button', { name: '应用 1 项改动' })).toBeEnabled();
});
