import { expect, test, type Page } from '@playwright/test';

const OFFICE_PANE = '/tests/e2e/fixtures/office-pane.html';

async function useLanguage(page: Page, language: 'zh-CN' | 'en') {
  await page.addInitScript(
    (value) => localStorage.setItem('triobridge.ui-language.v1', value),
    language,
  );
}
const headerBottom = (page: Page) =>
  page.evaluate(() =>
    Math.round(document.querySelector('.sidebar')!.getBoundingClientRect().bottom),
  );
const navRows = (page: Page) =>
  page.evaluate(
    () =>
      new Set(
        [...document.querySelectorAll('.utility-nav button')].map((button) =>
          Math.round(button.getBoundingClientRect().top),
        ),
      ).size,
  );

for (const language of ['zh-CN', 'en'] as const)
  for (const width of [300, 320, 360, 420])
    test(`${language} ${width}px Office pane keeps the header to one row`, async ({ page }) => {
      await useLanguage(page, language);
      await page.setViewportSize({ width, height: 720 });
      await page.goto(OFFICE_PANE + '?host=word');
      await expect(page.getByRole('heading', { level: 1 })).toBeVisible();
      expect(await headerBottom(page)).toBeLessThanOrEqual(64);
      expect(await navRows(page)).toBe(1);
      expect(await page.evaluate(() => document.documentElement.scrollWidth <= innerWidth)).toBe(
        true,
      );
      // From 320px up, every page fits without scrolling the navigation sideways.
      if (width >= 320)
        expect(
          await page.evaluate(() => {
            const nav = document.querySelector('.utility-nav')!;
            return nav.scrollWidth <= nav.clientWidth + 1;
          }),
        ).toBe(true);
      const toggle = page.getByRole('button', { name: /Switch interface language/ });
      await expect(toggle).toBeVisible();
      const box = (await toggle.boundingBox())!;
      expect(box.y + box.height).toBeLessThanOrEqual(64);
    });

async function useTestModel(page: Page, answer: string) {
  await page.addInitScript(
    (profiles) => localStorage.setItem('triobridge.profiles.v1', profiles),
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
  await page.route('https://example.test/v1/chat/completions', (route) =>
    route.fulfill({
      status: 200,
      contentType: 'application/json',
      body: JSON.stringify({ choices: [{ message: { content: answer } }] }),
    }),
  );
}

test('the chat input stays pinned and a long answer starts in view', async ({ page }) => {
  await useTestModel(page, '第一行\n\n' + '很长的回答内容，用于检查滚动位置。'.repeat(300));
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/');
  await page.getByRole('button', { name: '对话模式', exact: true }).click();
  await page.getByLabel('你的问题').fill('请给一个很长的回答');
  await page.getByRole('button', { name: '发送', exact: true }).click();
  // The answer renders as one block, so its heading marks where the answer starts.
  const answerStart = page.locator('.conversation-answer h3').last();
  await expect(page.locator('.conversation-answer')).toContainText('第一行');
  await expect
    .poll(async () => (await answerStart.boundingBox())?.y ?? -1)
    .toBeGreaterThanOrEqual(0);
  const composer = (await page.locator('.conversation-composer').boundingBox())!;
  expect(Math.abs(composer.y + composer.height - 700)).toBeLessThanOrEqual(2);
  const heading = (await answerStart.boundingBox())!;
  expect(heading.y + heading.height).toBeLessThanOrEqual(composer.y);
});

test('the input does not cover the suggestions before a conversation starts', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 760 });
  await page.goto('/');
  await page.getByRole('button', { name: '对话模式', exact: true }).click();
  const suggestions = (await page.getByRole('group', { name: '提问示例' }).boundingBox())!;
  const composer = (await page.locator('.conversation-composer').boundingBox())!;
  expect(suggestions.y + suggestions.height).toBeLessThanOrEqual(composer.y);
});

test('notices stay in view at the bottom of a narrow pane', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/');
  await page.getByRole('button', { name: '读取示例选区' }).click();
  await page.getByRole('button', { name: '生成预览', exact: true }).click();
  await page.getByRole('button', { name: '替换已读取选区' }).click();
  await page.getByRole('button', { name: '确认写入', exact: true }).click();
  const notice = page.locator('.global-notice');
  await expect(notice).toContainText('已写入模拟文档');
  await expect
    .poll(async () => {
      const box = (await notice.boundingBox())!;
      return box.y >= 0 && box.y + box.height <= 700;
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
  await page.getByRole('button', { name: '模型设置', exact: true }).click();
  await expect.poll(() => page.evaluate(() => scrollY)).toBe(0);
  await page.getByRole('button', { name: '工作台', exact: true }).click();
  await expect.poll(() => page.evaluate(() => scrollY)).toBeGreaterThanOrEqual(before - 2);
});

test('narrow nav keeps the whole keyboard focus ring visible', async ({ page, browserName }) => {
  test.skip(
    browserName === 'webkit',
    'Safari skips buttons when tabbing without Full Keyboard Access',
  );
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto(OFFICE_PANE + '?host=word');
  for (let i = 0; i < 8; i++) {
    await page.keyboard.press('Tab');
    if (
      await page.evaluate(() => document.activeElement?.getAttribute('aria-label') === '模型设置')
    )
      break;
  }
  const ring = await page.evaluate(() => {
    const nav = document.querySelector('.utility-nav')!.getBoundingClientRect();
    const button = document.activeElement!;
    const box = button.getBoundingClientRect();
    const style = getComputedStyle(button);
    const extent = Math.max(0, parseFloat(style.outlineWidth) + parseFloat(style.outlineOffset));
    return {
      label: button.getAttribute('aria-label'),
      inside: box.top - extent >= nav.top - 0.5 && box.bottom + extent <= nav.bottom + 0.5,
    };
  });
  expect(ring).toEqual({ label: '模型设置', inside: true });
});

test('returning to the chat restores where you were reading', async ({ page }) => {
  await useTestModel(page, '第一行\n\n' + '很长的回答内容，用于检查滚动位置。'.repeat(300));
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto(OFFICE_PANE + '?host=word');
  await page.getByRole('button', { name: '对话模式', exact: true }).click();
  await page.getByLabel('你的问题').fill('请给一个很长的回答');
  await page.getByRole('button', { name: '发送', exact: true }).click();
  await expect(page.locator('.conversation-answer')).toContainText('第一行');
  await page.evaluate(() => window.scrollTo(0, 0));
  await page.getByRole('button', { name: '模型设置', exact: true }).click();
  await page.getByRole('button', { name: '对话模式', exact: true }).click();
  await page.waitForTimeout(200);
  expect(await page.evaluate(() => scrollY)).toBe(0);
});

test('360px browser demo keeps its app switcher within 160px', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto('/');
  expect(await headerBottom(page)).toBeLessThanOrEqual(160);
  expect(await navRows(page)).toBe(1);
  await expect(page.getByRole('button', { name: 'Excel', exact: true })).toBeVisible();
});
