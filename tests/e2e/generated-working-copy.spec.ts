import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { strFromU8, unzipSync } from 'fflate';
import { buildDeck, chooseApp, expectMoreTools, openMoreTools } from './shell-helpers';

test('edit a generated working copy twice, keep other sessions, and download the reviewed slides', async ({
  page,
}) => {
  await page.setViewportSize({ width: 375, height: 820 });
  await page.goto('/');
  const button = (name: string) => page.getByRole('button', { name, exact: true });
  await chooseApp(page, 'PowerPoint');
  // The open presentation can already have a pending edit on 页面工具 when a copy opens.
  await openMoreTools(page, '页面工具');
  await button('读取页面与对象').click();
  await button('直接改文字').click();
  await page.getByLabel('修改后的文字').fill('宿主中等待预览的文字');
  await button('返回对话').click();
  const deck = await buildDeck(page, '做一份 3 页的季度项目复盘');
  await deck.getByRole('button', { name: '下一页', exact: true }).click();
  // Editing a working copy sits behind the deck's split button.
  const editWorkingCopy = async () => {
    await deck.getByRole('button', { name: '更多使用方式', exact: true }).click();
    await page.getByRole('menuitem', { name: '在工作副本中继续编辑' }).click();
  };
  await editWorkingCopy();
  await expectMoreTools(page, '工作副本');
  const editor = page.getByRole('region', { name: '已有页面编辑' });
  // The slide tools sit in the toolbar above the inputs, and show when the copy opens.
  const tools = page.getByRole('group', { name: '页面工具' });
  await expect(editor.getByRole('heading', { name: '编辑生成稿工作副本' })).toBeVisible();
  await expect(tools).toBeInViewport({ ratio: 1 });
  // ...and not under the sticky header.
  const header = (await page.getByRole('banner').boundingBox())!;
  expect((await tools.boundingBox())!.y).toBeGreaterThanOrEqual(header.y + header.height);
  await expect(tools.getByRole('button', { name: '直接改文字' })).toHaveAttribute(
    'aria-expanded',
    'true',
  );
  await expect(tools.getByLabel('要修改的页面').locator('option:checked')).toHaveText(/^2\./);
  const input = tools.getByLabel('修改后的文字');
  const before = await input.inputValue();
  expect(before.length).toBeGreaterThan(0);
  await input.fill('复盘后的新标题');
  await tools.getByRole('button', { name: '预览文字改动' }).click();
  const review = page.getByRole('region', { name: '改动预览' });
  await expect(review.getByText(before, { exact: true })).toBeVisible();
  await expect(review.getByText(/应用到工作副本.*第 2 页/)).toBeVisible();
  await review.getByRole('button', { name: '应用所选 1 项改动' }).click();
  await expect(review).toBeHidden();
  await expect(input).toHaveValue('复盘后的新标题');
  await input.fill('已验收的最终标题');
  await tools.getByRole('button', { name: '预览文字改动' }).click();
  await review.getByRole('button', { name: '应用所选 1 项改动' }).click();
  await expect(review).toBeHidden();
  // 其他演示稿 holds a PPTX of its own; the open presentation's edit waits on 页面工具.
  await button('其他演示稿').click();
  await expect(page.getByLabel('打开 PPTX 工作副本')).toBeVisible();
  await openMoreTools(page, '页面工具');
  await expect(page.getByRole('textbox', { name: '修改后的文字' })).toHaveValue(
    '宿主中等待预览的文字',
  );
  await button('返回对话').click();
  await editWorkingCopy();
  await button('继续编辑已有副本').click();
  await expect(input).toHaveValue('已验收的最终标题');
  const download = page.waitForEvent('download');
  await button('下载工作副本').click();
  const pptx = unzipSync(await readFile((await (await download).path())!));
  expect(
    Object.keys(pptx).filter((name) => /^ppt\/slides\/slide\d+\.xml$/.test(name)),
  ).toHaveLength(3);
  expect(strFromU8(pptx['ppt/slides/slide2.xml'])).toContain('已验收的最终标题');
  expect(strFromU8(pptx['ppt/slides/slide1.xml'])).not.toContain('已验收的最终标题');
  expect(strFromU8(pptx['ppt/notesSlides/notesSlide2.xml'])).toContain('<a:t>');
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBe(375);
});
