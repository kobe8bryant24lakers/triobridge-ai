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
    await expect(page.locator('.conversation-answer').last()).toContainText('回答');
  }
}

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
async function labelAndField(page: Page, field: Locator) {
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
      page,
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
