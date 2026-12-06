import { expect, test } from '@playwright/test';
import { chooseApp, chooseTask } from './shell-helpers';

test('a file picker styled as a button centres its text', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 760 });
  await page.goto('/');
  await chooseApp(page, 'PowerPoint');
  await chooseTask(page, '编辑现有');
  // The picker is a label around a hidden file input; its text must sit mid-button.
  const offset = await page.getByLabel('打开 PPTX 工作副本').evaluate((input) => {
    const label = input.closest('label')!;
    const range = document.createRange();
    range.selectNodeContents(label.firstChild!);
    const text = range.getBoundingClientRect();
    const box = label.getBoundingClientRect();
    return text.top + text.height / 2 - (box.top + box.height / 2);
  });
  expect(Math.abs(offset)).toBeLessThanOrEqual(2);
});
