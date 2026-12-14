import { expect, test } from '@playwright/test';
import { chooseTask, send, startWith } from './shell-helpers';

// Word and Excel: a request in English, then back to Chinese. The thread and the result stay,
// and the labels on the messages and the card follow the language.
for (const host of ['word', 'excel'] as const)
  test(`${host} runs its English demo and keeps the thread when switching back to Chinese`, async ({
    page,
  }) => {
    await page.goto('/?demo-host=' + host);
    const language = page.getByRole('button', { name: /Switch interface language/ });
    await language.click();
    if (host === 'word') await startWith(page, 'Rewrite');
    else await send(page, 'Sum B2:B4');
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
      host === 'word' ? '改写润色' : '生成公式',
    );
    if (host === 'word')
      await expect(first.getByRole('button', { name: /^选区 · .+ 字$/ })).toBeVisible();
    else await expect(first).toContainText('Sum B2:B4');
  });

// PowerPoint's workbench keeps the source and the draft across the switch.
test('powerpoint runs its English demo and keeps the draft when switching back to Chinese', async ({
  page,
}) => {
  await page.goto('/?demo-host=powerpoint');
  const language = page.getByRole('button', { name: /Switch interface language/ });
  await language.click();
  await chooseTask(page, 'Text');
  await page.getByRole('button', { name: 'Read sample selection', exact: true }).click();
  const source = page.getByLabel('Source text', { exact: true });
  expect(await source.inputValue()).toMatch(/Quarterly review/);
  const originalSource = await source.inputValue();
  await page
    .getByLabel(/Requirements/)
    .first()
    .fill('Create a quarterly review outline');
  await page.getByRole('button', { name: 'Generate', exact: true }).click();
  const result = page.getByRole('region', { name: 'Result content' });
  await expect(result).toContainText('Quarterly review');
  const draft = await result.innerText();
  await page.getByRole('button', { name: 'Create slides', exact: true }).click();
  const confirm = page.getByRole('dialog', { name: 'Create the slides?' });
  await expect(confirm).toBeVisible();
  await confirm.getByRole('button', { name: 'Back to review', exact: true }).click();
  await language.click();
  await expect(page.getByLabel('参考内容', { exact: true })).toHaveValue(originalSource);
  await expect(page.getByRole('region', { name: '结果内容' })).toHaveText(draft, {
    useInnerText: true,
  });
});
