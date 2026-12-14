import { test, expect, type Page } from '@playwright/test';
import { chooseAction, chooseTask, openPage, send, startWith } from './shell-helpers';

// Word and Excel's box: a starter or a typed request, the result card, and a write that
// happens on the click unless it would overwrite a filled cell or fills a column.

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
  await expect(card.getByText('已写入', { exact: true })).toBeVisible();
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
  // A typed follow-up refines the answer; 生成公式 makes it a new request.
  await chooseAction(page, '生成公式');
  await send(page, '计算 B2:B4 合计');
  const formula = page.getByRole('region', { name: '公式', exact: true });
  await expect(formula.locator('.formula-text')).toHaveText('=SUM(B2:B4)');
  await formula.getByRole('button', { name: '写入 销售汇总!B6' }).click();
  await expect(formula.getByText('已写入', { exact: true })).toBeVisible();
  await expect(page.getByRole('dialog')).toHaveCount(0);
  await expect(page.getByRole('group', { name: '回答 · 未使用' })).toBeVisible();
});

test('PowerPoint: structured outline, edit validation, and slide creation', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'PowerPoint', exact: true }).click();
  await chooseTask(page, '文案与大纲');
  await page.getByLabel('具体要求').fill('季度工作回顾');
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  await expect(page.locator('.slide-outline > li')).toHaveCount(4);
  await page.getByRole('button', { name: '编辑', exact: true }).click();
  await page.getByRole('button', { name: '编辑 JSON', exact: true }).click();
  const original = await page.getByLabel('编辑结果').inputValue();
  await page.getByLabel('编辑结果').fill('{"slides":[]}');
  await expect(page.getByRole('button', { name: '创建幻灯片' })).toBeDisabled();
  await page.getByLabel('编辑结果').fill(original);
  await page.getByRole('button', { name: '完成编辑' }).click();
  await page.getByRole('button', { name: '创建幻灯片' }).click();
  await page.getByRole('button', { name: '确认写入', exact: true }).click();
  await expect(page.getByText('已写入', { exact: true })).toBeVisible();
});

// PowerPoint's text tasks still confirm a write, in the same dialog an overwritten Excel cell uses.
test('keyboard users can inspect both overflowing confirmation previews', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 800 });
  await page.goto('/?demo-host=powerpoint');
  await chooseTask(page, '文案与大纲');
  await page.getByRole('radio', { name: '改写文案', exact: true }).click();
  await page.getByRole('button', { name: '读取示例选区' }).click();
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  await page.getByRole('button', { name: '编辑', exact: true }).click();
  await page
    .getByLabel('编辑结果')
    .fill(
      Array.from({ length: 30 }, (_, i) => `第 ${i + 1} 行：用于检查键盘滚动的长段落。`).join('\n'),
    );
  await page.getByRole('button', { name: '完成编辑' }).click();
  // Write once and read it back, so the current text overflows too.
  await page.getByRole('button', { name: '替换选区' }).click();
  await page.getByRole('button', { name: '确认写入', exact: true }).click();
  await page.getByRole('button', { name: '重新读取' }).click();
  await page.getByRole('button', { name: '重新生成', exact: true }).click();
  await page.getByRole('button', { name: '替换选区' }).click();
  await expect(page.getByRole('button', { name: '返回检查' })).toBeFocused();
  await page.keyboard.press('Tab');
  await expect(page.getByRole('button', { name: '确认写入', exact: true })).toBeFocused();
  await page.keyboard.press('Tab');
  const before = page.getByRole('region', { name: '目标当前内容' });
  const after = page.getByRole('region', { name: '即将写入的结果' });
  for (const region of [before, after]) {
    await expect(region).toBeFocused();
    await page.keyboard.press('End');
    await expect
      .poll(() =>
        region.evaluate(
          (el) => el.scrollTop > 0 && el.scrollTop + el.clientHeight >= el.scrollHeight - 1,
        ),
      )
      .toBe(true);
    await expect
      .poll(() => region.evaluate((el) => getComputedStyle(el).outlineStyle))
      .toBe('solid');
    await page.keyboard.press('Tab');
  }
  await page.keyboard.press('Escape');
  await expect(page.getByRole('dialog')).not.toBeVisible();
});

test('a stopped request and a model HTTP error both stay recoverable', async ({ page }) => {
  await page.goto('/');
  await startWith(page, '改写润色');
  await page.getByRole('button', { name: '停止', exact: true }).click();
  await expect(page.getByText('已取消生成。', { exact: true })).toBeVisible();
  await openPage(page, '模型设置');
  await page.getByLabel('模型服务').selectOption('custom');
  await page.getByLabel('服务名称').fill('Test model');
  await page.getByLabel('API Base URL').fill('https://example.test/v1');
  await page.getByLabel('模型 ID').fill('example-model');
  await page.getByLabel(/API Key 本地/).fill('test-only-key');
  await page.getByRole('button', { name: '仅保存配置' }).click();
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
  await expect(page.getByRole('button', { name: '连接并保存' })).toBeAttached();
});

test('Word: a report from a file, outlined first, inserts with its sources', async ({ page }) => {
  await page.goto('/?demo-host=word');
  await startWith(page, '写一份报告…');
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
  await expect(card.getByText('已写入', { exact: true })).toBeVisible();
  await page.getByText('查看模拟文档 · 已应用的内容').click();
  await expect(page.locator('.demo-document')).toContainText('来源：notes.md');
});
