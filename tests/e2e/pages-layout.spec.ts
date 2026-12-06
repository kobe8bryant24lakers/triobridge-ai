// The pages beside the workbench (Settings, Chat, Guide) and the rules shared by every
// screen: fields read in regular weight, pages fit narrow panes, focus and scroll behave.
import { expect, test, type Locator } from '@playwright/test';

const weight = (locator: Locator) =>
  locator.evaluate((element) => getComputedStyle(element).fontWeight);

test('labelled fields read in regular weight', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=word');
  // A field wrapped in its (bold) label on the work page.
  expect(await weight(page.getByLabel('示例文档'))).toBe('400');
  await page.getByRole('button', { name: '模型设置', exact: true }).click();
  await page.getByRole('combobox', { name: '模型服务' }).selectOption('custom');
  expect(await weight(page.getByRole('textbox', { name: 'API Base URL' }))).toBe('400');
});
