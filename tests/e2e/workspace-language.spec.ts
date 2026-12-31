import { expect, test } from '@playwright/test';
import { OLDER_WORD, askFormula, send, startWith } from './shell-helpers';

// Word and Excel: a request in English, then back to Chinese. The thread and the result stay,
// and the labels on the messages and the card follow the language.
for (const host of ['word', 'excel'] as const)
  test(`${host} runs its English demo and keeps the thread when switching back to Chinese`, async ({
    page,
  }) => {
    await page.goto(host === 'word' ? OLDER_WORD : '/?demo-host=excel');
    const language = page.getByRole('button', { name: /Switch interface language/ });
    await language.click();
    if (host === 'word') await startWith(page, 'Rewrite');
    else await askFormula(page, 'Sum B2:B4');
    const card = page.getByRole('region', {
      name: host === 'word' ? 'Draft' : 'Formula',
      exact: true,
    });
    const content = card.getByRole('region', { name: 'Result content' });
    await expect(content).toContainText(host === 'word' ? 'This quarter' : '=SUM(B2:B4)');
    await expect(
      card.getByRole('button', {
        name: host === 'word' ? 'Replace selection' : 'Write to Sales Summary!B6',
        exact: true,
      }),
    ).toBeVisible();
    // The markup view names its changes in the interface language; compare the final text.
    if (host === 'word') await card.getByRole('radio', { name: 'Final', exact: true }).click();
    const draft = await content.innerText();
    await language.click();
    const after = page.getByRole('region', {
      name: host === 'word' ? '草稿' : '公式',
      exact: true,
    });
    await expect(after.getByRole('region', { name: '结果内容' })).toHaveText(draft, {
      useInnerText: true,
    });
    await expect(
      after.getByRole('button', {
        // The target is the cell as read, in the English demo's sheet.
        name: host === 'word' ? '替换选区' : '写入 Sales Summary!B6',
        exact: true,
      }),
    ).toBeVisible();
    // The sent message's labels follow the language; its words stay as typed.
    const first = page.getByRole('log', { name: '对话记录' }).getByRole('article').first();
    await expect(first.locator('.assistant-message-tag')).toHaveText(
      host === 'word' ? '改写润色' : '写公式',
    );
    if (host === 'word')
      await expect(first.getByRole('button', { name: /^选区 · .+ 字$/ })).toBeVisible();
    else await expect(first).toContainText('Sum B2:B4');
  });

// Excel: the same with a change to the workbook.
test('excel keeps its proposal when switching back to Chinese', async ({ page }) => {
  await page.goto('/?demo-host=excel');
  const language = page.getByRole('button', { name: /Switch interface language/ });
  await language.click();
  await send(page, 'Add a total');
  const answer = page.getByRole('region', { name: 'Answer', exact: true });
  await expect(answer).toContainText('I added a column with the total of each month');
  await expect(answer.getByRole('button', { name: 'Apply 2 changes' })).toBeVisible();
  await expect(answer.getByRole('checkbox').first()).toBeChecked();
  await language.click();
  const after = page.getByRole('region', { name: '回答', exact: true });
  await expect(after).toContainText('I added a column with the total of each month');
  await expect(after.getByRole('checkbox', { name: /新增一列“All regions”/ })).toBeChecked();
  await expect(after.getByRole('button', { name: '应用 2 项改动' })).toBeVisible();
  const first = page.getByRole('log', { name: '对话记录' }).getByRole('article').first();
  await expect(first).toContainText('Add a total');
  await expect(first).toContainText('2 个工作表 · 选中 A1:D5');
});

// PowerPoint: a change asked for in English, then back to Chinese. What the assistant said stays
// as it is, and everything around it follows the language.
test('powerpoint runs its English demo and keeps the answer when switching back to Chinese', async ({
  page,
}) => {
  await page.goto('/?demo-host=powerpoint');
  const language = page.getByRole('button', { name: /Switch interface language/ });
  await language.click();
  await send(page, 'A shorter title');
  const answer = page.getByRole('region', { name: 'Answer', exact: true });
  await expect(answer).toContainText('I turned the title of slide 1 into its message');
  await expect(answer.getByRole('button', { name: 'Apply 1 change' })).toBeVisible();
  await expect(answer.getByRole('checkbox', { name: 'Slide 1: text of 2 objects' })).toBeChecked();
  await language.click();
  const after = page.getByRole('region', { name: '回答', exact: true });
  await expect(after).toContainText('I turned the title of slide 1 into its message');
  await expect(after.getByRole('checkbox', { name: '第 1 页：2 个对象的文字' })).toBeChecked();
  await expect(after.getByRole('button', { name: '应用 1 项改动' })).toBeVisible();
  const first = page.getByRole('log', { name: '对话记录' }).getByRole('article').first();
  await expect(first).toContainText('A shorter title');
  await expect(first).toContainText('3 页 · 选中第 1 页');
});
