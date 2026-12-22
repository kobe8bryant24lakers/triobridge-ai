import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { strFromU8, unzipSync } from 'fflate';
import { buildDeck, openMoreTools } from './shell-helpers';

test('compares individual slide suggestions, accepts a subset and exports the edited slides in preview order', async ({
  page,
}) => {
  await page.setViewportSize({ width: 370, height: 840 });
  await page.addInitScript(() => {
    const profile = {
      id: 'slides',
      name: 'Test slides',
      model: 'fixture',
      apiFormat: 'anthropic',
      baseUrl: location.origin + '/fixture-model/v1',
      timeoutSeconds: 60,
    };
    localStorage.setItem(
      'triobridge.profiles.v1',
      JSON.stringify({ version: 1, profiles: [profile], activeId: profile.id }),
    );
  });
  const titles = ['开始', '现场实践', '结果'];
  // A deck from the box: the plan first, then the deck, then the slide's suggestions.
  const plan = {
    title: '实践初稿',
    slides: titles.map((title) => ({ title, layout: 'bullets', points: ['事实'], sources: [] })),
  };
  const draft = {
    title: '实践初稿',
    slides: titles.map((title, i) => ({
      title,
      layout: 'bullets',
      bullets: ['事实一', '事实二', '事实三'],
      notes: '原始备注' + i,
      sources: [],
    })),
  };
  const edits = {
    edits: [
      { id: 'title', value: '已验证的结论' },
      { id: 'notes', value: '尚未确认的备注' },
    ],
  };
  let requests = 0;
  await page.route('**/fixture-model/v1/messages', (route) => {
    const result = [plan, draft][requests++] ?? edits;
    return route.fulfill({
      json: { stop_reason: 'end_turn', content: [{ type: 'text', text: JSON.stringify(result) }] },
    });
  });
  await page.goto('/?demo-host=powerpoint');
  const deck = await buildDeck(page, '做一份 3 页的展示：怎样使用 Codex 解决需求');
  const preview = deck.getByRole('region', { name: '整稿预览' });
  const current = preview.getByLabel('预览页面');
  await expect(preview.getByRole('button', { name: '上一页' })).toBeDisabled();
  await preview.getByRole('button', { name: '下一页' }).click();
  await preview.getByRole('button', { name: '优化本页内容' }).click();
  await preview.getByLabel('第 2 页的修改要求').fill('先讲结论，保留验证口径。');
  await preview.getByRole('button', { name: '生成本页建议' }).click();
  const noteChange = preview.getByRole('checkbox', { name: /演讲备注/ });
  await noteChange.uncheck();
  await preview.getByRole('button', { name: '下一页' }).click();
  await expect(preview.getByText('已验证的结论')).toHaveCount(0);
  await expect(preview.getByLabel('第 3 页的修改要求')).toHaveValue('');
  // More tools and back: the deck card keeps its state.
  await openMoreTools(page, '页面工具');
  await openMoreTools(page, '图表工具');
  await page.getByRole('button', { name: '返回对话', exact: true }).click();
  await preview.getByRole('button', { name: '上一页' }).click();
  await expect(preview.getByLabel('第 2 页的修改要求')).toHaveValue('先讲结论，保留验证口径。');
  await expect(noteChange).not.toBeChecked();
  await preview.getByRole('button', { name: '采用所选 1 处修改' }).click();
  await expect(preview.getByRole('heading', { name: '已验证的结论' })).toBeVisible();
  // The slide's fields show directly in its inspector.
  await expect(preview.getByLabel('演讲备注')).toHaveValue('原始备注1');
  await preview.getByLabel('演讲备注').fill('最终审阅的讲稿');
  await preview.getByText('调整页序或移除本页', { exact: true }).click();
  await preview.getByRole('button', { name: '页面后移' }).click();
  await expect(current).toHaveValue('2');
  await expect(current.locator('option')).toHaveText(['1. 开始', '2. 结果', '3. 已验证的结论']);
  expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(true);
  // Delivery ends the deck in its card's footer, after the slide's inspector.
  await expect(deck.getByRole('group', { name: '使用这份草稿' })).toBeVisible();
  const delivery = await deck.getByRole('group', { name: '使用这份草稿' }).elementHandle();
  expect(
    await preview
      .getByRole('heading', { name: /^修改第 \d+ 页$/ })
      .evaluate(
        (inspector, bar) =>
          Boolean(inspector.compareDocumentPosition(bar!) & Node.DOCUMENT_POSITION_FOLLOWING),
        delivery,
      ),
  ).toBe(true);
  const downloadPromise = page.waitForEvent('download');
  await deck.getByRole('button', { name: '更多使用方式', exact: true }).click();
  await page.getByRole('menuitem', { name: '下载完整 PPT', exact: true }).click();
  const download = await downloadPromise;
  const pkg = unzipSync(new Uint8Array(await readFile((await download.path())!)));
  ['开始', '结果', '已验证的结论'].forEach((title, index) => {
    expect(strFromU8(pkg['ppt/slides/slide' + (index + 1) + '.xml'])).toContain(title);
  });
  expect(strFromU8(pkg['ppt/notesSlides/notesSlide3.xml'])).toContain('最终审阅的讲稿');
  expect(strFromU8(pkg['ppt/notesSlides/notesSlide2.xml'])).toContain('原始备注2');
  expect(requests).toBe(3);
});
