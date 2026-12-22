import { test, expect } from '@playwright/test';
import { chooseAction, chooseApp, send, startWith } from './shell-helpers';

test('Word structured report: inspect, edit paragraphs and tables, and write it as reviewed', async ({
  page,
}) => {
  await page.goto('/');
  await page.getByLabel('示例文档').selectOption('complex');
  await startWith(page, '写报告…');
  await send(page, '生成分节验收报告，保留所有指标和待办表格');
  const card = page.getByRole('region', { name: '报告', exact: true });
  await expect(card.locator('.report-preview section')).toHaveCount(6);
  await expect(card.locator('.report-preview table')).toHaveCount(2);
  await card.getByRole('button', { name: '编辑', exact: true }).click();
  await card.getByLabel('文档标题', { exact: true }).fill('验收报告修订版');
  await card
    .getByLabel('第 2 节表格第 1 行第 4 列', { exact: true })
    .fill('按相同口径复核，保留原始记录');
  await card.getByRole('button', { name: '完成编辑' }).click();
  await card.getByRole('button', { name: '插入报告' }).click();
  await expect(card.getByText('已写入', { exact: true })).toBeVisible();
  // The pressed button is now disabled; focus stays in the card.
  await expect
    .poll(() => card.evaluate((element) => element.contains(document.activeElement)))
    .toBe(true);
  await page.getByText('查看模拟文档 · 已应用的内容').click();
  const written = page.locator('.demo-document');
  await expect(written).toContainText('验收报告修订版');
  await expect(written).toContainText('按相同口径复核，保留原始记录');
  await expect(written).not.toContainText('"sections"');
});

test('Excel complex table: typed cell editing cannot silently lose an unapplied change', async ({
  page,
}) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'Excel', exact: true }).click();
  await startWith(page, '新建表格…');
  await send(page, '48 行运营数据，差额与差额率用公式');
  const card = page.getByRole('region', { name: '新工作表', exact: true });
  await expect(card.locator('.result-count')).toHaveText('48 行 · 8 列 · 96 个公式');
  await card.getByRole('button', { name: '编辑', exact: true }).click();
  await card.getByRole('button', { name: 'D2 1200', exact: true }).click();
  await card.getByRole('button', { name: 'D2 1200', exact: true }).focus();
  await page.keyboard.press('ArrowRight');
  await expect(card.getByRole('button', { name: 'E2 800', exact: true })).toBeFocused();
  await page.keyboard.press('ArrowLeft');
  await expect(card.getByRole('button', { name: 'D2 1200', exact: true })).toBeFocused();
  await card.getByLabel('单元格内容').fill('1500.25');
  await expect(card.getByRole('button', { name: '创建新工作表' })).toBeDisabled();
  await expect(card.getByRole('button', { name: '完成编辑' })).toBeDisabled();
  await card.getByRole('button', { name: '应用单元格修改' }).click();
  await card.getByRole('button', { name: '完成编辑' }).click();
  await expect(card.locator('.table-preview')).toContainText('1500.25');
  await card.getByRole('button', { name: '编辑', exact: true }).click();
  await card.getByLabel('新工作表名称').fill('不保留的修改');
  await card.getByLabel('单元格内容').fill('尚未应用的修改');
  await card.getByRole('button', { name: '取消本轮编辑' }).click();
  await expect(card.locator('.table-preview h3')).toHaveText('区域运营演示');
  await expect(card.locator('.table-preview')).toContainText('1500.25');
  await card.getByRole('button', { name: '创建新工作表' }).click();
  await expect(card.getByText('已写入', { exact: true })).toBeVisible();
  await expect(page.getByRole('dialog')).toHaveCount(0);
  await page.getByText('查看模拟文档 · 已应用的内容').click();
  await expect(page.locator('.demo-document')).toContainText('1500.25');
});

test('PowerPoint twelve-page outline can be reordered and repaired without JSON', async ({
  page,
}) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'PowerPoint', exact: true }).click();
  // The sample choice starts a fresh assistant, so it comes before the request.
  await page.getByLabel('示例文档').selectOption('complex');
  await chooseAction(page, '演示大纲');
  await send(page, '12 页验收汇报');
  const card = page.getByRole('region', { name: '大纲', exact: true });
  await expect(card.locator('.slide-outline > li')).toHaveCount(12);
  await card.getByRole('button', { name: '编辑', exact: true }).click();
  await expect(card.getByRole('button', { name: '添加一页（12 / 12）' })).toBeDisabled();
  await card.getByRole('button', { name: '下移第 1 页', exact: true }).click();
  await expect(card.getByLabel('第 1 页标题', { exact: true })).toHaveValue('验收范围');
  await card.getByLabel('第 1 页标题', { exact: true }).fill('');
  await expect(card.getByRole('button', { name: '创建幻灯片' })).toBeDisabled();
  await expect(card.getByLabel('第 1 页标题', { exact: true })).toBeVisible();
  await card.getByLabel('第 1 页标题', { exact: true }).fill('验收范围修订');
  await card.getByRole('button', { name: '完成编辑' }).click();
  await expect(card.locator('.slide-outline > li').first()).toContainText('验收范围修订');
  // Creating slides happens on the click, as every write from the box does.
  await card.getByRole('button', { name: '创建幻灯片' }).click();
  await expect(card.getByText('已写入', { exact: true })).toBeVisible();
  await expect(page.getByRole('dialog')).toHaveCount(0);
  await expect(page.locator('.demo-document pre')).toContainText('验收范围修订');
  await expect(page.locator('.demo-document pre')).toContainText('验收确认与行动清单');
});

test('the conversation survives Settings and the Guide, and a stopped request keeps the last result', async ({
  page,
}) => {
  await page.goto('/');
  await startWith(page, '改写润色');
  const card = page.getByRole('region', { name: '草稿', exact: true });
  await expect(card.getByText('固定演示样例 · 未调用 AI')).toBeVisible();
  const preview = card.getByRole('region', { name: '结果内容' });
  const result = await preview.innerText();
  await page.getByRole('button', { name: '模型设置', exact: true }).click();
  await page.getByRole('button', { name: '返回工作台' }).click();
  await expect(preview).toHaveText(result, { useInnerText: true });
  await page.getByRole('button', { name: '使用指南', exact: true }).click();
  await page.getByRole('button', { name: '返回工作台', exact: true }).click();
  await expect(preview).toHaveText(result, { useInnerText: true });
  // A new request freezes the draft in the thread; stopping it leaves that summary.
  await chooseAction(page, '自动');
  await send(page, '更正式一些');
  await page.getByRole('button', { name: '停止', exact: true }).click();
  await expect(page.getByText('已停止。', { exact: true })).toBeVisible();
  const summary = page.getByRole('group', { name: '草稿 · 未使用' });
  await summary.getByRole('button', { name: '展开' }).click();
  await expect(summary.getByRole('region', { name: '草稿 · 未使用' })).toContainText(
    '本季度，团队',
  );
});

test('oversized paste is retained and clearing the result never removes its editor', async ({
  page,
}) => {
  // Filling 4,000 lines through the browser's native insertText path can exceed
  // 30s on CI even in a plain textarea. Keep assertion deadlines unchanged.
  test.setTimeout(90_000);
  await page.goto('/');
  await page.getByRole('button', { name: '添加内容' }).click();
  await page.getByRole('menuitem', { name: '粘贴文字' }).click();
  const large = '多语言文本🙂\n'.repeat(4000);
  await page.getByLabel('参考内容').fill(large);
  await expect(page.getByLabel('参考内容')).toHaveValue(large);
  await expect(page.getByRole('alert')).toContainText('内容已完整保留');
  await page.getByRole('textbox', { name: '输入要求' }).fill('更正式一些');
  await expect(page.getByRole('button', { name: '发送', exact: true })).toBeDisabled();
  await page.getByRole('button', { name: '移除粘贴的文字' }).click();
  await startWith(page, '改写润色');
  const card = page.getByRole('region', { name: '草稿', exact: true });
  await card.getByRole('button', { name: '编辑', exact: true }).click();
  await card.getByLabel('编辑结果').fill('');
  await expect(card.getByLabel('编辑结果')).toBeVisible();
  await expect(card.getByRole('button', { name: '替换选区' })).toBeDisabled();
  await card.getByLabel('编辑结果').fill('修订后的正文');
  await card.getByRole('button', { name: '完成编辑' }).click();
  await expect(card.getByRole('button', { name: '替换选区' })).toBeEnabled();
});

test('a failed mocked remote-model refinement keeps the last successful result and sends only visible input', async ({
  page,
}) => {
  await page.addInitScript(() => {
    localStorage.setItem(
      'triobridge.profiles.v1',
      JSON.stringify({
        version: 1,
        activeId: 'test',
        profiles: [
          {
            id: 'test',
            name: '合成测试模型',
            baseUrl: 'https://example.test/v1',
            model: 'test',
            apiKey: '',
            rememberKey: false,
            timeoutSeconds: 5,
          },
        ],
      }),
    );
  });
  let calls = 0;
  await page.route('https://example.test/v1/chat/completions', async (route) => {
    const request = route.request().postDataJSON();
    const input = JSON.parse(request.messages[1].content);
    expect(input.documentContent).toBe('仅此内容可以发送');
    await route.fulfill({
      status: ++calls === 1 ? 200 : 503,
      contentType: 'application/json',
      body: JSON.stringify({ choices: [{ message: { content: '第一次成功结果' } }] }),
    });
  });
  await page.goto('/');
  await page.getByRole('button', { name: '添加内容' }).click();
  await page.getByRole('menuitem', { name: '粘贴文字' }).click();
  await page.getByLabel('参考内容').fill('仅此内容可以发送');
  await startWith(page, '改写润色');
  const card = page.getByRole('region', { name: '草稿', exact: true });
  // A rewrite opens as tracked changes; the final version shows the model's text as is.
  await card.getByRole('radio', { name: '最终稿' }).click();
  await expect(card.locator('.result-text')).toHaveText('第一次成功结果');
  await page.getByRole('button', { name: '更简短', exact: true }).click();
  await expect(card.getByRole('alert')).toContainText('HTTP 503');
  await expect(card.locator('.result-text')).toHaveText('第一次成功结果');
  expect(calls).toBe(2);
  expect(await page.evaluate(() => localStorage.getItem('triobridge.profiles.v1'))).not.toContain(
    '仅此内容',
  );
});

for (const width of [320, 360, 768, 1280]) {
  test(`${width}px: a complex table stays inside the pane`, async ({ page }) => {
    await page.setViewportSize({ width, height: 900 });
    await page.goto('/');
    await chooseApp(page, 'Excel');
    await startWith(page, '新建表格…');
    await send(page, '创建复杂数据表');
    const card = page.getByRole('region', { name: '新工作表', exact: true });
    // Every data row; the demo table also has a totals row.
    await expect(card.locator('.table-preview tbody tr:not(.table-totals)')).toHaveCount(48);
    expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(
      true,
    );
    expect(await card.evaluate((element) => element.scrollWidth <= element.clientWidth)).toBe(true);
    await page.screenshot({
      path: `test-results/complex-table-${width}-${test.info().project.name}.png`,
      fullPage: true,
    });
  });
}

test("Excel: a new sheet's preview shows its totals row and dropdown column", async ({ page }) => {
  await page.goto('/');
  await page.getByRole('button', { name: 'Excel', exact: true }).click();
  await startWith(page, '新建表格…');
  await send(page, '48 行运营数据，汇总收入、成本与差额');
  const preview = page
    .getByRole('region', { name: '新工作表', exact: true })
    .locator('.table-preview');
  await expect(preview.locator('.table-totals td').first()).toHaveText('合计');
  await expect(preview.locator('.table-totals td').nth(3)).toHaveText('求和');
  await expect(preview.getByRole('columnheader', { name: /区域.*▾/ })).toBeVisible();
  await expect(preview).toContainText('区域：华东、华南、华北、西南');
});
