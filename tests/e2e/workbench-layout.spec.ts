// The Word and Excel workbench (and PowerPoint's Text mode) with a result: it fits narrow
// panes in both languages, sits side by side on desktop, and its footer and markup work
// from the keyboard and across views.
import { expect, test, type Page } from '@playwright/test';
import { chooseTask } from './shell-helpers';

type Language = 'zh-CN' | 'en';
type Host = 'word' | 'excel' | 'powerpoint';

const COPY = {
  'zh-CN': {
    read: '读取示例选区',
    generate: '生成预览',
    instructions: /具体要求|补充要求/,
    formula: '求和',
    text: '文案与大纲',
    rewrite: '改写文案',
    footer: '写入',
    toggle: '更多写入方式',
    discard: '放弃草稿',
    result: '结果预览',
  },
  en: {
    read: 'Read sample selection',
    generate: 'Generate',
    instructions: /Requirements|Instructions/,
    formula: 'Sum B2:B4',
    text: 'Text',
    rewrite: 'Rewrite Slide Text',
    footer: 'Write',
    toggle: 'More ways to write',
    discard: 'Discard',
    result: 'Result preview',
  },
} as const;

async function useLanguage(page: Page, language: Language) {
  await page.addInitScript(
    (value) => localStorage.setItem('triobridge.ui-language.v1', value),
    language,
  );
}

/** Opens the browser demo for a host and generates its sample result. */
async function generateSample(page: Page, host: Host, language: Language) {
  const copy = COPY[language];
  await page.goto('/?demo-host=' + host);
  if (host === 'powerpoint') {
    await chooseTask(page, copy.text);
    await page.getByRole('radio', { name: copy.rewrite, exact: true }).click();
  }
  await page.getByRole('button', { name: copy.read, exact: true }).click();
  if (host === 'excel') await page.getByLabel(copy.instructions).first().fill(copy.formula);
  await page.getByRole('button', { name: copy.generate, exact: true }).click();
  return page.getByRole('group', { name: copy.footer, exact: true });
}

for (const language of ['zh-CN', 'en'] as const)
  for (const width of [320, 420])
    for (const host of ['word', 'excel', 'powerpoint'] as const)
      test(`${language} ${width}px ${host}: the workbench fits with a result`, async ({ page }) => {
        await useLanguage(page, language);
        await page.setViewportSize({ width, height: 700 });
        const footer = await generateSample(page, host, language);
        await expect(footer).toBeVisible();
        expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
          width,
        );
        await expect
          .poll(async () => {
            const box = (await footer.boundingBox())!;
            return box.y + box.height;
          })
          .toBeLessThanOrEqual(700);
        const copy = COPY[language];
        const buttons = footer.getByRole('button');
        const main = (await buttons.first().boundingBox())!;
        const toggle = (await footer.getByRole('button', { name: copy.toggle }).boundingBox())!;
        const discard = (await footer.getByRole('button', { name: copy.discard }).boundingBox())!;
        const middle = (box: { y: number; height: number }) => box.y + box.height / 2;
        expect(Math.abs(middle(toggle) - middle(main))).toBeLessThanOrEqual(1);
        expect(Math.abs(middle(discard) - middle(main))).toBeLessThanOrEqual(1);
        expect(discard.x + discard.width).toBeLessThanOrEqual(width);
        // The new result comes into view; the pinned footer doesn't cover its heading.
        const heading = page
          .getByRole('region', { name: copy.result, exact: true })
          .getByRole('heading', { level: 2 });
        await expect
          .poll(async () => {
            const box = (await heading.boundingBox())!;
            return box.y + box.height <= (await footer.boundingBox())!.y && box.y >= 0;
          })
          .toBe(true);
      });

test('desktop puts input and result side by side', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 800 });
  await generateSample(page, 'word', 'zh-CN');
  await expect(page.getByRole('group', { name: '写入' })).toBeVisible();
  const input = (await page.getByRole('region', { name: '输入与任务' }).boundingBox())!;
  const instructions = (await page.getByLabel(COPY['zh-CN'].instructions).first().boundingBox())!;
  const result = (await page.getByRole('region', { name: '结果预览', exact: true }).boundingBox())!;
  // A 400px input column, and the result beside it taking the rest.
  expect(Math.round(input.width)).toBe(400);
  expect(result.x).toBeGreaterThanOrEqual(instructions.x + 400);
  expect(result.width).toBeGreaterThan(input.width);
  expect(Math.abs(result.y - input.y)).toBeLessThanOrEqual(1);
});

test('keyboard path through the split button and the confirm dialog', async ({
  page,
  browserName,
}) => {
  test.skip(
    browserName === 'webkit',
    'Safari skips buttons when tabbing without Full Keyboard Access',
  );
  await page.setViewportSize({ width: 360, height: 700 });
  await generateSample(page, 'word', 'zh-CN');
  const toggle = page.getByRole('button', { name: '更多写入方式' });
  await expect(page.getByRole('region', { name: '结果预览', exact: true })).toBeFocused();
  for (let i = 0; i < 40 && !(await toggle.evaluate((el) => el === document.activeElement)); i++)
    await page.keyboard.press('Tab');
  await expect(toggle).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(page.getByRole('menuitem', { name: '插入到光标处' })).toBeFocused();
  await page.keyboard.press('Enter');
  const dialog = page.getByRole('dialog', { name: '插入到光标处？' });
  await expect(dialog).toBeVisible();
  await expect(dialog.getByRole('button', { name: '返回检查' })).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(dialog).toBeHidden();
  await expect(toggle).toBeFocused();
});

test("the last change's menu shows in full, not cut off by the preview", async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 760 });
  await generateSample(page, 'word', 'zh-CN');
  const changes = page.getByRole('region', { name: '结果内容' }).getByRole('button');
  await expect(changes.first()).toBeVisible();
  await changes.last().focus();
  await page.keyboard.press('Enter');
  const reject = page.getByRole('menuitemradio', { name: '拒绝' });
  await expect(reject).toBeVisible();
  // Hit-test where 拒绝 is drawn; a click would scroll the box to reach a cut-off item.
  expect(
    await reject.evaluate((item) => {
      const box = item.getBoundingClientRect();
      const hit = document.elementFromPoint(box.left + box.width / 2, box.top + box.height / 2);
      return hit?.closest('[role="menuitemradio"]') === item;
    }),
  ).toBe(true);
});

test('the result editor shows the draft in regular text', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await generateSample(page, 'word', 'zh-CN');
  await page.getByRole('button', { name: '编辑', exact: true }).click();
  const editor = page.getByLabel('编辑结果');
  await expect(editor).toBeVisible();
  expect(await editor.evaluate((el) => getComputedStyle(el).fontWeight)).toBe('400');
});

test('markup decisions survive switching to Final and back', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 800 });
  await generateSample(page, 'word', 'zh-CN');
  const result = page.getByRole('region', { name: '结果预览', exact: true });
  const changes = page.getByRole('region', { name: '结果内容' }).getByRole('button');
  await expect(changes.first()).toBeVisible();
  const total = await changes.count();
  expect(total).toBeGreaterThan(1);
  // Click on the change's text: its first box is a 1px screen-reader prefix, which is
  // where Playwright would aim otherwise.
  await changes.first().click({ position: { x: 8, y: 8 } });
  await page.getByRole('menuitemradio', { name: '拒绝' }).click();
  const count = `接受 ${total - 1} / ${total} 处修改`;
  await expect(result).toContainText(count);
  await page.getByRole('radio', { name: '最终稿' }).click();
  await expect(changes).toHaveCount(0);
  await page.getByRole('radio', { name: '修订' }).click();
  await expect(changes.first()).toContainText('已拒绝');
  await expect(result).toContainText(count);
});
