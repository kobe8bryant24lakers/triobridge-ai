import { expect, test, type Page } from '@playwright/test';
import { openOverflow, openPage, useLanguage, useTestModel } from './shell-helpers';

const OFFICE_PANE = '/tests/e2e/fixtures/office-pane.html';

/** Boxes of the header and its direct children, and whether the page scrolls sideways. */
const headerLayout = (page: Page) =>
  page.evaluate(() => {
    const header = document.querySelector('.app-header')!;
    const box = header.getBoundingClientRect();
    const outside = [...header.children]
      .map((child) => child.getBoundingClientRect())
      .filter((child) => child.width > 0)
      .filter(
        (child) =>
          child.left < box.left - 0.5 ||
          child.right > box.right + 0.5 ||
          child.top < box.top - 0.5 ||
          child.bottom > box.bottom + 0.5,
      ).length;
    return {
      height: Math.round(box.height),
      bottom: Math.round(box.bottom),
      outside,
      sideways: document.documentElement.scrollWidth > innerWidth,
    };
  });

const menuOnScreen = (page: Page) =>
  page.getByRole('menu').evaluate((menu) => {
    const box = menu.getBoundingClientRect();
    return box.left >= 0 && box.right <= innerWidth;
  });

for (const language of ['zh-CN', 'en'] as const)
  for (const width of [300, 320, 360, 420])
    for (const host of ['word', 'excel', 'powerpoint'] as const)
      test(`${language} ${width}px ${host}: header fits one row and its menus stay on screen`, async ({
        page,
      }) => {
        await useLanguage(page, language);
        await useTestModel(page, 'unused', '合成测试模型', 'gpt-4.1-mini');
        await page.setViewportSize({ width, height: 720 });
        await page.goto(`${OFFICE_PANE}?host=${host}`);
        const trigger = page.getByRole('button', { name: /^(任务：|Task: )/ });
        await expect(trigger).toBeVisible();
        expect(await headerLayout(page)).toEqual({
          height: 48,
          bottom: 48,
          outside: 0,
          sideways: false,
        });
        if (language === 'zh-CN' && width >= 320)
          expect(
            await trigger
              .locator('.ui-menu-button__label')
              .evaluate((label) => label.scrollWidth <= label.clientWidth),
          ).toBe(true);
        await trigger.click();
        expect(await menuOnScreen(page)).toBe(true);
        await page.keyboard.press('Escape');
        await page.getByRole('button', { name: /^(当前模型：|Current model: )/ }).click();
        expect(await menuOnScreen(page)).toBe(true);
        await page.keyboard.press('Escape');
        await openOverflow(page);
        expect(await menuOnScreen(page)).toBe(true);
        expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(
          true,
        );
      });

for (const language of ['zh-CN', 'en'] as const)
  for (const width of [960, 1280])
    test(`${language} ${width}px: the top bar shows tabs and page buttons`, async ({ page }) => {
      await useLanguage(page, language);
      await page.setViewportSize({ width, height: 800 });
      await page.goto('/?demo-host=excel');
      await expect(page.getByRole('tablist')).toBeVisible();
      await expect(
        page.getByRole('button', { name: language === 'en' ? 'Chat' : '对话模式', exact: true }),
      ).toBeVisible();
      expect(await headerLayout(page)).toEqual({
        height: 44,
        bottom: 44,
        outside: 0,
        sideways: false,
      });
    });

/** Tabs whose right edge runs past the tab row's: hidden under the model menu. */
const hiddenTabs = (page: Page) =>
  page.evaluate(() => {
    const row = document.querySelector('.app-header__start')!;
    const edge = row.getBoundingClientRect().right;
    return [...row.querySelectorAll('[role=tab]')]
      .filter((tab) => tab.getBoundingClientRect().right > edge + 0.5)
      .map((tab) => tab.textContent);
  });

/** Draws the interface in Verdana: as wide as Linux's DejaVu Sans, so a fit holds on CI too. */
const useWideFont = (page: Page) =>
  page.addStyleTag({
    content: '* { font-family: Verdana, "DejaVu Sans", sans-serif !important; }',
  });

for (const language of ['zh-CN', 'en'] as const)
  for (const host of ['word', 'excel', 'powerpoint'] as const)
    test(`${language} 1280px ${host}: the browser demo's top bar shows every task and the whole model name`, async ({
      page,
    }) => {
      await useLanguage(page, language);
      await page.setViewportSize({ width: 1280, height: 800 });
      await page.goto(`/?demo-host=${host}`);
      await useWideFont(page);
      await expect(page.getByRole('tablist')).toBeVisible();
      expect(await hiddenTabs(page)).toEqual([]);
      const model = page
        .getByRole('button', { name: /^(当前模型：|Current model: )/ })
        .locator('.ui-menu-button__label');
      expect(await model.evaluate((label) => label.scrollWidth <= label.clientWidth)).toBe(true);
      // The apps are icons, named for screen readers and in their tooltips.
      const excel = page.getByRole('button', { name: 'Excel', exact: true });
      await expect(excel).toHaveAttribute('title', 'Excel');
    });

test('a tab row too narrow for every task fades the edge that hides tabs', async ({ page }) => {
  await useLanguage(page, 'en');
  await page.setViewportSize({ width: 960, height: 800 });
  await page.goto('/?demo-host=excel');
  await useWideFont(page);
  const row = page.locator('.app-header__start');
  await expect(row).toHaveAttribute('data-fade', 'end');
  await row.evaluate((element) => element.scrollTo({ left: element.scrollWidth }));
  await expect(row).toHaveAttribute('data-fade', 'start');
  await page.setViewportSize({ width: 1280, height: 800 });
  await expect(row).not.toHaveAttribute('data-fade');
});

test('the task menu works from the keyboard', async ({ page, browserName }) => {
  test.skip(
    browserName === 'webkit',
    'Safari skips buttons when tabbing without Full Keyboard Access',
  );
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto(OFFICE_PANE + '?host=word');
  const trigger = page.getByRole('button', { name: /^任务：/ });
  for (let i = 0; i < 8 && !(await trigger.evaluate((el) => el === document.activeElement)); i++)
    await page.keyboard.press('Tab');
  await expect(trigger).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(page.getByRole('menuitemradio', { name: '改写润色' })).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Enter');
  await expect(trigger).toBeFocused();
  await expect(trigger).toHaveAccessibleName('任务：提炼摘要');
});

test('the chat input stays pinned and a long answer starts in view', async ({ page }) => {
  await useTestModel(page, '第一行\n\n' + '很长的回答内容，用于检查滚动位置。'.repeat(300));
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/');
  await openPage(page, '对话模式');
  await page.getByLabel('你的问题').fill('请给一个很长的回答');
  await page.getByRole('button', { name: '发送', exact: true }).click();
  // The answer renders as one block, so its heading marks where the answer starts.
  const answerStart = page.locator('.conversation-answer h3').last();
  await expect(page.locator('.conversation-answer')).toContainText('第一行');
  await expect
    .poll(async () => (await answerStart.boundingBox())?.y ?? -1)
    .toBeGreaterThanOrEqual(48);
  const composer = (await page.locator('.conversation-composer').boundingBox())!;
  expect(Math.abs(composer.y + composer.height - 700)).toBeLessThanOrEqual(2);
  const heading = (await answerStart.boundingBox())!;
  expect(heading.y + heading.height).toBeLessThanOrEqual(composer.y);
});

test('the input does not cover the suggestions before a conversation starts', async ({ page }) => {
  // A short pane, where a pinned input would sit over the suggestions.
  await page.setViewportSize({ width: 360, height: 560 });
  await page.goto('/');
  await openPage(page, '对话模式');
  const suggestions = (await page.getByRole('group', { name: '提问示例' }).boundingBox())!;
  const composer = (await page.locator('.conversation-composer').boundingBox())!;
  expect(suggestions.y + suggestions.height).toBeLessThanOrEqual(composer.y);
});

test('notices stay in view at the bottom of a narrow pane', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/');
  await page.getByRole('button', { name: '读取示例选区' }).click();
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  await page.getByRole('button', { name: '替换选区' }).click();
  await page.getByRole('button', { name: '确认写入', exact: true }).click();
  // With a result, notices sit in the pinned write footer.
  const notice = page.getByRole('group', { name: '写入' }).getByRole('status');
  await expect(notice).toContainText('已写入模拟文档');
  await expect
    .poll(async () => {
      const box = (await notice.boundingBox())!;
      return box.y >= 48 && box.y + box.height <= 700;
    })
    .toBe(true);
});

test('pages open at the top and the workbench keeps its place', async ({ page }) => {
  await useTestModel(
    page,
    Array.from({ length: 40 }, (_, i) => `第 ${i + 1} 段结果。`).join('\n\n'),
  );
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto(OFFICE_PANE + '?host=word');
  await page.getByLabel('参考内容').fill('需要改写的原文');
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  await expect(page.getByRole('region', { name: '结果预览', exact: true })).toBeFocused();
  const before = await page.evaluate(() => scrollY);
  expect(before).toBeGreaterThan(0);
  await openPage(page, '模型设置');
  await expect.poll(() => page.evaluate(() => scrollY)).toBe(0);
  await page.getByRole('button', { name: '返回工作台', exact: true }).click();
  await expect.poll(() => page.evaluate(() => scrollY)).toBeGreaterThanOrEqual(before - 2);
});

test('the header keeps the whole keyboard focus ring visible', async ({ page, browserName }) => {
  test.skip(
    browserName === 'webkit',
    'Safari skips buttons when tabbing without Full Keyboard Access',
  );
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto(OFFICE_PANE + '?host=word');
  const rings: { label: string | null; inside: boolean }[] = [];
  for (let i = 0; i < 8; i++) {
    await page.keyboard.press('Tab');
    const ring = await page.evaluate(() => {
      const header = document.querySelector('.app-header')!.getBoundingClientRect();
      const focused = document.activeElement!;
      if (!focused.closest('.app-header')) return null;
      const box = focused.getBoundingClientRect();
      const style = getComputedStyle(focused);
      const extent = Math.max(0, parseFloat(style.outlineWidth) + parseFloat(style.outlineOffset));
      return {
        label: focused.getAttribute('aria-label'),
        inside:
          box.top - extent >= header.top - 0.5 &&
          box.bottom + extent <= header.bottom + 0.5 &&
          box.left - extent >= -0.5 &&
          box.right + extent <= innerWidth + 0.5,
      };
    });
    if (ring) rings.push(ring);
  }
  expect(rings.map((ring) => ring.label)).toEqual([
    expect.stringMatching(/^任务：/),
    expect.stringMatching(/^当前模型：/),
    '更多选项',
  ]);
  expect(rings.every((ring) => ring.inside)).toBe(true);
});

test('returning to the chat restores where you were reading', async ({ page }) => {
  await useTestModel(page, '第一行\n\n' + '很长的回答内容，用于检查滚动位置。'.repeat(300));
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto(OFFICE_PANE + '?host=word');
  await openPage(page, '对话模式');
  await page.getByLabel('你的问题').fill('请给一个很长的回答');
  await page.getByRole('button', { name: '发送', exact: true }).click();
  await expect(page.locator('.conversation-answer')).toContainText('第一行');
  await page.evaluate(() => window.scrollTo(0, 0));
  await openPage(page, '模型设置');
  await openPage(page, '对话模式');
  await page.waitForTimeout(200);
  expect(await page.evaluate(() => scrollY)).toBe(0);
});

test("the browser demo's app choice sits in the overflow menu at 360px", async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto('/');
  await openOverflow(page);
  await expect(page.getByRole('menuitemradio', { name: 'Excel', exact: true })).toBeVisible();
  expect(await menuOnScreen(page)).toBe(true);
});
