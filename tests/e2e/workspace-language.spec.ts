import { expect, test } from '@playwright/test';
import { chooseTask } from './shell-helpers';

for (const host of ['word', 'excel', 'powerpoint'] as const) {
  test(`${host} runs its English demo and keeps the draft when switching back to Chinese`, async ({
    page,
  }) => {
    await page.goto('/?demo-host=' + host);
    const language = page.getByRole('button', { name: /Switch interface language/ });
    await language.click();
    if (host === 'powerpoint') await chooseTask(page, 'Text');
    await page.getByRole('button', { name: 'Read sample selection', exact: true }).click();
    const source = page.getByLabel('Source text', { exact: true });
    expect(await source.inputValue()).toMatch(
      host === 'word'
        ? /This quarter/
        : host === 'excel'
          ? /Sales Summary!A1:D5/
          : /Quarterly review/,
    );
    const originalSource = await source.inputValue();
    if (host !== 'word')
      await page
        .getByLabel(/Requirements/)
        .first()
        .fill(host === 'excel' ? 'Sum B2:B4' : 'Create a quarterly review outline');
    await page.getByRole('button', { name: 'Generate', exact: true }).click();
    const result = page.getByRole('region', { name: 'Result content' });
    await expect(result).toContainText(
      host === 'word' ? 'This quarter' : host === 'excel' ? '=SUM(B2:B4)' : 'Quarterly review',
    );
    // The markup view names its changes in the interface language; compare the final text.
    if (host === 'word') await page.getByRole('radio', { name: 'Final', exact: true }).click();
    const draft = await result.innerText();
    await page
      .getByRole('button', {
        name:
          host === 'word'
            ? 'Replace selection'
            : host === 'excel'
              ? 'Write to Sales Summary!B6'
              : 'Create slides',
        exact: true,
      })
      .click();
    const confirm = page.getByRole('dialog', {
      name:
        host === 'word'
          ? 'Replace the selection?'
          : host === 'excel'
            ? 'Write the formula?'
            : 'Create the slides?',
    });
    await expect(confirm).toBeVisible();
    await confirm.getByRole('button', { name: 'Back to review', exact: true }).click();
    await language.click();
    await expect(page.getByLabel('参考内容', { exact: true })).toHaveValue(originalSource);
    await expect(page.getByRole('region', { name: '结果内容' })).toHaveText(draft, {
      useInnerText: true,
    });
  });
}
