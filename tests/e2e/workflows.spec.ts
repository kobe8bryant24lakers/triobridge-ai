import { test, expect } from '@playwright/test';
import { chooseTask, openPage } from './shell-helpers';

test('Word previews the edited Markdown as headings and lists through confirmation', async ({
  page,
}) => {
  await page.goto('/');
  await page.getByRole('button', { name: '读取示例选区' }).click();
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  await page.getByRole('button', { name: '编辑', exact: true }).click();
  await page.getByLabel('编辑结果').fill('## 本周进展\n\n- **文档**已完成');
  await page.getByRole('button', { name: '完成编辑' }).click();
  for (const name of ['结果内容', '即将写入的结果']) {
    if (name === '即将写入的结果') await page.getByRole('button', { name: '替换选区' }).click();
    const preview = page.getByRole('region', { name, exact: true });
    await expect(preview.getByRole('heading', { name: '本周进展', level: 2 })).toBeVisible();
    await expect(preview.getByRole('listitem').locator('strong')).toHaveText('文档');
  }
  await page.getByRole('button', { name: '确认写入', exact: true }).click();
  await page.getByText('查看模拟文档 · 已应用的内容').click();
  await expect(
    page.locator('.demo-document').getByRole('heading', { name: '本周进展' }),
  ).toBeVisible();
});

test('Word: preview, cancel write, then confirm; manual edits invalidate source binding', async ({
  page,
}) => {
  await page.goto('/');
  await page.getByRole('button', { name: '读取示例选区' }).click();
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  await expect(page.getByText('固定演示样例 · 未调用 AI')).toBeVisible();
  await expect(page.getByText('查看模拟文档 · 已应用的内容')).not.toBeVisible();
  await page.getByRole('button', { name: '替换选区' }).click();
  await expect(page.getByRole('dialog')).toBeVisible();
  await page.getByRole('button', { name: '返回检查' }).click();
  await expect(page.getByText('查看模拟文档 · 已应用的内容')).not.toBeVisible();
  await page.getByRole('button', { name: '替换选区' }).click();
  await page.getByRole('button', { name: '确认写入', exact: true }).click();
  await expect(page.getByText('已写入', { exact: true })).toBeVisible();
  await page.getByText('查看模拟文档 · 已应用的内容').click();
  await expect(page.locator('.demo-document pre')).toContainText('本季度，团队');
  await page.getByRole('button', { name: '显示原文' }).click();
  await page.getByLabel('参考内容').fill('手动粘贴的文本');
  await page.getByRole('button', { name: '重新生成', exact: true }).click();
  await expect(page.getByText('固定演示样例 · 未调用 AI')).toBeVisible();
  // Typed text has no selection to replace, so inserting becomes the main write.
  await expect(page.getByRole('button', { name: '插入到光标处' })).toBeVisible();
  await expect(page.getByRole('button', { name: '替换选区' })).not.toBeVisible();
});

test('Excel: generate formula and write to the reviewed cell', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'Excel', exact: true }).click();
  await page.getByLabel('具体要求').fill('计算 B2:B4 合计');
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  await expect(page.locator('.formula-text')).toHaveText('=SUM(B2:B4)');
  await page.getByRole('button', { name: '写入 销售汇总!B6' }).click();
  await expect(page.getByRole('dialog')).toContainText('B6');
  await page.getByRole('button', { name: '确认写入', exact: true }).click();
  await expect(page.getByText('已写入', { exact: true })).toBeVisible();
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

test('cancellation and model HTTP errors remain recoverable', async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: '读取示例选区' }).click();
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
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
  await page.getByRole('button', { name: '重新读取' }).click();
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  await expect(page.getByRole('alert')).toContainText('API Key 无效');
  await expect(page.getByRole('button', { name: '生成预览', exact: true })).toBeEnabled();
});

test('360px Office pane has no horizontal overflow in workbench or settings', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 800 });
  await page.goto('/');
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(true);
  await openPage(page, '模型设置');
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(true);
  await expect(page.getByRole('button', { name: '连接并保存' })).toBeAttached();
});

test('keyboard users can inspect both overflowing confirmation previews', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 800 });
  await page.goto('/');
  await page.getByRole('button', { name: '读取示例选区' }).click();
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  await page.getByRole('button', { name: '编辑', exact: true }).click();
  await page
    .getByLabel('编辑结果')
    .fill(
      Array.from({ length: 30 }, (_, i) => `第 ${i + 1} 行：用于检查键盘滚动的长段落。`).join('\n'),
    );
  await page.getByRole('button', { name: '完成编辑' }).click();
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

test('Word: a report from a file, outlined first, inserts with its sources', async ({ page }) => {
  await page.goto('/?demo-host=word');
  await chooseTask(page, '结构化报告');
  await page.getByLabel('选择素材文件', { exact: true }).setInputFiles({
    name: 'notes.md',
    mimeType: 'text/markdown',
    buffer: Buffer.from('九月收入 1840 万。'),
  });
  await expect(page.getByRole('button', { name: '参考文件 · 1 份已选' })).toBeVisible();
  await page.getByLabel('具体要求').fill('写三季度经营报告');
  await page.getByRole('button', { name: '先列提纲' }).click();
  await expect(page.getByLabel('第 1 节标题', { exact: true })).toHaveValue('核心结论');
  await page.getByRole('button', { name: '按提纲生成报告' }).click();
  await expect(page.getByRole('region', { name: '结果内容', exact: true })).toContainText(
    '来源：notes.md',
  );
  await page.getByRole('button', { name: '插入报告' }).click();
  await expect(page.getByRole('dialog')).toContainText('来源：notes.md');
  await page.getByRole('button', { name: '确认写入', exact: true }).click();
  await page.getByText('查看模拟文档 · 已应用的内容').click();
  await expect(page.locator('.demo-document')).toContainText('来源：notes.md');
});
