import { test, expect, type Page } from '@playwright/test';
import {
  chooseAction,
  chooseService,
  openAdvanced,
  openPage,
  send,
  startWith,
} from './shell-helpers';

// The box: a starter or a typed request, the result card, and a write that happens on the
// click unless it would overwrite a filled cell or fills a column.

const draft = (page: Page) => page.getByRole('region', { name: '草稿', exact: true });
const noSideways = (page: Page) =>
  page.evaluate(() => document.documentElement.scrollWidth <= innerWidth);

test('Word: 改写润色 and 替换选区 write the draft in two clicks', async ({ page }) => {
  await page.goto('/');
  await startWith(page, '改写润色');
  const card = draft(page);
  await expect(card.getByText('固定演示样例 · 未调用 AI')).toBeVisible();
  await expect(page.getByText('查看模拟文档 · 已应用的内容')).not.toBeVisible();
  await card.getByRole('button', { name: '替换选区' }).click();
  await expect(card.getByText('已替换选区', { exact: true })).toBeVisible();
  await expect(page.getByRole('dialog')).toHaveCount(0);
  await page.getByText('查看模拟文档 · 已应用的内容').click();
  await expect(page.locator('.demo-document pre')).toContainText('本季度，团队');
});

test("Word previews an edited draft's Markdown as headings and lists, and writes them", async ({
  page,
}) => {
  await page.goto('/');
  await startWith(page, '改写润色');
  const card = draft(page);
  await card.getByRole('button', { name: '编辑', exact: true }).click();
  await card.getByLabel('编辑结果').fill('## 本周进展\n\n- **文档**已完成');
  await card.getByRole('button', { name: '完成编辑' }).click();
  const preview = card.getByRole('region', { name: '结果内容', exact: true });
  await expect(preview.getByRole('heading', { name: '本周进展', level: 2 })).toBeVisible();
  await expect(preview.getByRole('listitem').locator('strong')).toHaveText('文档');
  await card.getByRole('button', { name: '替换选区' }).click();
  await page.getByText('查看模拟文档 · 已应用的内容').click();
  await expect(
    page.locator('.demo-document').getByRole('heading', { name: '本周进展' }),
  ).toBeVisible();
});

test('Word: pasted text is the source, so inserting at the cursor is the main write', async ({
  page,
}) => {
  await page.goto('/');
  await page.getByRole('button', { name: '添加内容' }).click();
  await page.getByRole('menuitem', { name: '粘贴文字' }).click();
  await page.getByLabel('参考内容').fill('手动粘贴的文本');
  await startWith(page, '改写润色');
  const message = page.getByRole('log', { name: '对话记录' }).getByRole('article');
  await expect(message.getByRole('button', { name: '粘贴的文字 · 7 字' })).toBeVisible();
  await expect(draft(page).getByRole('button', { name: '插入到光标处' })).toBeVisible();
  await expect(page.getByRole('button', { name: '替换选区' })).toHaveCount(0);
});

test('Excel: a typed question gets an answer; a formula writes to its empty cell at once', async ({
  page,
}) => {
  await page.goto('/?demo-host=excel');
  await send(page, '哪个区域增长最快？');
  await expect(page.getByRole('region', { name: '回答', exact: true })).toContainText(
    '华东季度合计 468',
  );
  // Typing after an answer asks a follow-up; 写公式 makes it a new request.
  await chooseAction(page, '写公式');
  await send(page, '计算 B2:B4 合计');
  const formula = page.getByRole('region', { name: '公式', exact: true });
  await expect(formula.locator('.formula-text')).toHaveText('=SUM(B2:B4)');
  await formula.getByRole('button', { name: '写入 销售汇总!B6' }).click();
  await expect(formula.getByText('已写入 销售汇总!B6', { exact: true })).toBeVisible();
  await expect(page.getByRole('dialog')).toHaveCount(0);
  // The earlier answer stays open in the thread.
  await expect(page.getByRole('group', { name: '回答', exact: true })).toContainText(
    '华东季度合计 468',
  );
});

test('PowerPoint: an outline card, edit validation, and slide creation', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'PowerPoint', exact: true }).click();
  await chooseAction(page, '演示大纲');
  await send(page, '季度工作回顾');
  const card = page.getByRole('region', { name: '大纲', exact: true });
  await expect(card.locator('.slide-outline > li')).toHaveCount(4);
  await card.getByRole('button', { name: '编辑', exact: true }).click();
  await card.getByRole('button', { name: '编辑 JSON', exact: true }).click();
  const original = await card.getByLabel('编辑结果').inputValue();
  await card.getByLabel('编辑结果').fill('{"slides":[]}');
  await expect(card.getByRole('button', { name: '创建幻灯片' })).toBeDisabled();
  await card.getByLabel('编辑结果').fill(original);
  await card.getByRole('button', { name: '完成编辑' }).click();
  // Creating slides happens on the click, as every write from the box does.
  await card.getByRole('button', { name: '创建幻灯片' }).click();
  await expect(card.getByText(/^已在末尾添加 \d+ 页$/)).toBeVisible();
  await expect(page.getByRole('dialog')).toHaveCount(0);
});

test('a stopped request and a model HTTP error both stay recoverable', async ({ page }) => {
  await page.goto('/');
  await startWith(page, '改写润色');
  await page.getByRole('button', { name: '停止', exact: true }).click();
  await expect(page.getByText('已停止。', { exact: true })).toBeVisible();
  await openPage(page, '模型设置');
  await chooseService(page, '其他兼容服务');
  await page.getByLabel('API Base URL').fill('https://example.test/v1');
  await page.getByLabel('模型 ID').fill('example-model');
  await page.getByLabel('API Key', { exact: true }).fill('test-only-key');
  await openAdvanced(page);
  await page.getByLabel('服务名称').fill('Test model');
  await page.getByRole('button', { name: '仅保存配置' }).click();
  await expect(page.getByText('模型配置已保存，可返回工作台开始使用。')).toBeVisible();
  await page.route('https://example.test/v1/chat/completions', (route) =>
    route.fulfill({
      status: 401,
      contentType: 'application/json',
      body: '{"error":"invalid"}',
    }),
  );
  await page.getByRole('button', { name: '连接并保存' }).click();
  await expect(page.getByRole('alert')).toContainText('API Key 无效');
  await page.getByRole('button', { name: '返回工作台' }).click();
  const card = page.getByRole('region', { name: '结果', exact: true });
  await card.getByRole('button', { name: '重试' }).click();
  await expect(card.getByRole('alert')).toContainText('API Key 无效');
  await expect(card.getByRole('button', { name: '重试' })).toBeEnabled();
  // The key's own field is one click away, and a key that works leads back to 重试.
  await card.getByRole('button', { name: '更新密钥' }).click();
  await expect(page.getByLabel('API Key', { exact: true })).toBeFocused();
  await page.unroute('https://example.test/v1/chat/completions');
  await page.route('https://example.test/v1/chat/completions', (route) =>
    route.fulfill({ json: { choices: [{ message: { content: '更清楚的正文。' } }] } }),
  );
  await page.keyboard.type('working-key');
  await page.keyboard.press('Enter');
  await expect(card.getByRole('button', { name: '重试' })).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(draft(page).getByRole('region', { name: '结果内容' })).toContainText(
    '更清楚的正文。',
  );
});

test('360px Office pane has no horizontal overflow on the work page or in settings', async ({
  page,
}) => {
  await page.setViewportSize({ width: 360, height: 800 });
  await page.goto('/');
  expect(await noSideways(page)).toBe(true);
  await startWith(page, '改写润色');
  await expect(draft(page).getByRole('button', { name: '替换选区' })).toBeVisible();
  expect(await noSideways(page)).toBe(true);
  await openPage(page, '模型设置');
  expect(await noSideways(page)).toBe(true);
  await chooseService(page, 'DeepSeek');
  await expect(page.getByRole('button', { name: '连接并开始' })).toBeInViewport({ ratio: 1 });
  expect(await noSideways(page)).toBe(true);
});

test('Word: a report from a file, outlined first, inserts with its sources', async ({ page }) => {
  await page.goto('/?demo-host=word');
  await startWith(page, '写报告…');
  await page.getByRole('button', { name: '添加内容' }).click();
  await page.getByRole('menuitem', { name: '参考文件…' }).click();
  await page.getByLabel('选择素材文件', { exact: true }).setInputFiles({
    name: 'notes.md',
    mimeType: 'text/markdown',
    buffer: Buffer.from('九月收入 1840 万。'),
  });
  await expect(page.getByRole('button', { name: '参考文件 · 1', exact: true })).toBeVisible();
  await page.getByRole('button', { name: '先列提纲' }).click();
  await send(page, '写三季度经营报告');
  await expect(page.getByLabel('第 1 节标题', { exact: true })).toHaveValue('核心结论');
  await page.getByRole('button', { name: '按提纲生成报告' }).click();
  const card = page.getByRole('region', { name: '报告', exact: true });
  await expect(card.getByRole('region', { name: '结果内容', exact: true })).toContainText(
    '来源：notes.md',
  );
  await card.getByRole('button', { name: '插入报告' }).click();
  await expect(card.getByText('已插入报告', { exact: true })).toBeVisible();
  await page.getByText('查看模拟文档 · 已应用的内容').click();
  await expect(page.locator('.demo-document')).toContainText('来源：notes.md');
});
