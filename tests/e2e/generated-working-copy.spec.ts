import { expect, test } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { strFromU8, unzipSync } from 'fflate';
import { chooseApp, expectMoreTools, openMoreTools } from './shell-helpers';

test('edit a generated working copy twice, keep other sessions, and download the reviewed slides', async ({
  page,
}) => {
  await page.setViewportSize({ width: 375, height: 820 });
  await page.goto('/');
  const button = (name: string) => page.getByRole('button', { name, exact: true });
  // Editing a working copy sits behind the insert bar's split button.
  const editWorkingCopy = async () => {
    await button('更多使用方式').click();
    await page.getByRole('menuitem', { name: '在工作副本中继续编辑' }).click();
  };
  await chooseApp(page, 'PowerPoint');
  // An open presentation can already have a pending edit when a generated copy is opened.
  await openMoreTools(page, '编辑现有');
  await button('读取页面与对象').click();
  await button('直接改文字').click();
  await page.getByLabel('修改后的文字').fill('宿主中等待预览的文字');
  await openMoreTools(page, '素材生成');
  await page.getByLabel('演示要求', { exact: true }).fill('季度项目复盘');
  await page.getByLabel('生成页数', { exact: true }).fill('3');
  await button('生成整套 PPT').click();
  await button('下一页').click();
  await editWorkingCopy();
  await expectMoreTools(page, '编辑现有');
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
  await button('其他演示稿').click();
  await expect(tools.getByLabel('修改后的文字')).toHaveValue('宿主中等待预览的文字');
  await openMoreTools(page, '素材生成');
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
