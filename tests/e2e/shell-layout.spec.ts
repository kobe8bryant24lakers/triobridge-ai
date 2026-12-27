import { expect, test, type Page } from '@playwright/test';
import {
  chooseAction,
  openOverflow,
  openPage,
  send,
  startWith,
  useLanguage,
  useTestModel,
  useWideFont,
} from './shell-helpers';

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

const ONE_ROW = { height: 48, bottom: 48, outside: 0, sideways: false };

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
        const models = page.getByRole('button', { name: /^(当前模型：|Current model: )/ });
        await expect(models).toBeVisible();
        expect(await headerLayout(page)).toEqual(ONE_ROW);
        // No app has a task switcher; a conversation adds 新对话 to the same row.
        await expect(trigger).toHaveCount(0);
        const request =
          host === 'powerpoint'
            ? language === 'en'
              ? 'Write a 3-slide outline'
              : '写一个 3 页提纲'
            : language === 'en'
              ? 'Make it shorter'
              : '更简短一些';
        await send(page, request);
        await expect(
          page.getByRole('button', { name: /^(新对话|New conversation)$/ }),
        ).toBeVisible();
        expect(await headerLayout(page)).toEqual(ONE_ROW);
        await models.click();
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
    for (const host of ['excel', 'powerpoint'] as const)
      test(`${language} ${width}px ${host}: the top bar shows page buttons and no tabs`, async ({
        page,
      }) => {
        await useLanguage(page, language);
        await page.setViewportSize({ width, height: 800 });
        await page.goto(`/?demo-host=${host}`);
        await expect(
          page.getByRole('button', {
            name: language === 'en' ? 'Model settings' : '模型设置',
            exact: true,
          }),
        ).toBeVisible();
        // Questions are asked in the box: there is no Chat page.
        await expect(
          page.getByRole('button', { name: language === 'en' ? 'Chat' : '对话模式', exact: true }),
        ).toHaveCount(0);
        // Every app asks in one box: no tasks in the top bar.
        await expect(page.getByRole('tablist')).toHaveCount(0);
        expect(await headerLayout(page)).toEqual({
          height: 44,
          bottom: 44,
          outside: 0,
          sideways: false,
        });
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
      const title = page.locator('.assistant-title');
      await expect(title).toBeVisible();
      expect(await title.evaluate((label) => label.scrollWidth <= label.clientWidth)).toBe(true);
      const model = page
        .getByRole('button', { name: /^(当前模型：|Current model: )/ })
        .locator('.ui-menu-button__label');
      expect(await model.evaluate((label) => label.scrollWidth <= label.clientWidth)).toBe(true);
      // The apps are icons, named for screen readers and in their tooltips.
      const excel = page.getByRole('button', { name: 'Excel', exact: true });
      await expect(excel).toHaveAttribute('title', 'Excel');
    });

test('the action menu works from the keyboard', async ({ page, browserName }) => {
  test.skip(
    browserName === 'webkit',
    'Safari skips buttons when tabbing without Full Keyboard Access',
  );
  await useTestModel(page, 'unused');
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto(OFFICE_PANE + '?host=word');
  const trigger = page.getByRole('button', { name: /^操作：/ });
  for (let i = 0; i < 16 && !(await trigger.evaluate((el) => el === document.activeElement)); i++)
    await page.keyboard.press('Tab');
  await expect(trigger).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(page.getByRole('menuitemradio', { name: '自动' })).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Enter');
  await expect(trigger).toBeFocused();
  await expect(trigger).toHaveAccessibleName('操作：改写润色');
});

test('how PowerPoint changes are made is chosen from the keyboard, and stays', async ({
  page,
  browserName,
}) => {
  test.skip(
    browserName === 'webkit',
    'Safari skips buttons when tabbing without Full Keyboard Access',
  );
  await useTestModel(page, 'unused');
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto(OFFICE_PANE + '?host=powerpoint');
  const trigger = page.getByRole('button', { name: /^修改方式：/ });
  for (let i = 0; i < 16 && !(await trigger.evaluate((el) => el === document.activeElement)); i++)
    await page.keyboard.press('Tab');
  await expect(trigger).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(page.getByRole('menuitemradio', { name: '先问我' })).toBeFocused();
  await page.keyboard.press('ArrowDown');
  await page.keyboard.press('Enter');
  await expect(trigger).toBeFocused();
  await expect(trigger).toHaveAccessibleName('修改方式：自动编辑');
  await page.reload();
  await expect(trigger).toHaveAccessibleName('修改方式：自动编辑');
});

test('the box stays pinned and a long answer starts in view, from its title', async ({ page }) => {
  await useTestModel(page, '第一行\n\n' + '很长的回答内容，用于检查滚动位置。'.repeat(300));
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/');
  await chooseAction(page, '对话');
  await send(page, '请给一个很长的回答');
  const card = page.getByRole('region', { name: '回答', exact: true });
  await expect(card).toContainText('第一行');
  const title = card.getByRole('heading', { name: '回答', exact: true });
  await expect.poll(async () => (await title.boundingBox())?.y ?? -1).toBeGreaterThanOrEqual(48);
  const composer = (await page.locator('.assistant-composer').boundingBox())!;
  expect(Math.abs(composer.y + composer.height - 700)).toBeLessThanOrEqual(2);
  const heading = (await title.boundingBox())!;
  expect(heading.y + heading.height).toBeLessThanOrEqual(composer.y);
});

test('what was written shows in view above the pinned box in a narrow pane', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/');
  await startWith(page, '改写润色');
  await page.getByRole('button', { name: '替换选区' }).click();
  // It sits in the card's footer, where the button was, above the box.
  const notice = page.getByRole('group', { name: '写入' }).getByRole('status');
  await expect(notice).toContainText('已替换选区');
  await expect
    .poll(async () => {
      const box = (await notice.boundingBox())!;
      const composer = (await page.locator('.assistant-composer').boundingBox())!;
      return box.y >= 48 && box.y + box.height <= composer.y;
    })
    .toBe(true);
});

test('pages open at the top and the work page keeps its place', async ({ page }) => {
  await useTestModel(
    page,
    Array.from({ length: 40 }, (_, i) => `第 ${i + 1} 段结果。`).join('\n\n'),
  );
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto(OFFICE_PANE + '?host=word');
  await startWith(page, '改写润色');
  // The starter is gone once the conversation starts, so focus moves to the box, where Stop is,
  // and stays there when the result comes.
  await expect(page.getByRole('region', { name: '草稿', exact: true })).toBeVisible();
  await expect(page.getByRole('textbox', { name: '输入要求' })).toBeFocused();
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
    // Once through the header: the page has few stops, so Tab would come round again.
    else if (rings.length) break;
  }
  expect(rings.map((ring) => ring.label)).toEqual([
    expect.stringMatching(/^当前模型：/),
    '更多选项',
  ]);
  expect(rings.every((ring) => ring.inside)).toBe(true);
});

test('returning to the work page keeps where you were reading an answer', async ({ page }) => {
  await useTestModel(page, '第一行\n\n' + '很长的回答内容，用于检查滚动位置。'.repeat(300));
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto(OFFICE_PANE + '?host=word');
  await chooseAction(page, '对话');
  await send(page, '请给一个很长的回答');
  await expect(page.getByRole('region', { name: '回答', exact: true })).toContainText('第一行');
  await page.evaluate(() => window.scrollTo(0, 0));
  await openPage(page, '模型设置');
  await page.getByRole('button', { name: '返回工作台', exact: true }).click();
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
