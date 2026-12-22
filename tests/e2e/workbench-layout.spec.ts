// The work page with a result. The assistant fits narrow panes in both languages, shows a
// new result above its pinned box, and keeps one centred column on desktop. The footer and
// markup work from the keyboard and across views.
import { expect, test, type Locator, type Page } from '@playwright/test';
import { chooseAction, send, startWith, useLanguage } from './shell-helpers';

type Language = 'zh-CN' | 'en';
type Host = 'word' | 'excel' | 'powerpoint';

const COPY = {
  'zh-CN': {
    rewrite: '改写润色',
    formula: '求和 B2:B4',
    card: { word: '草稿', excel: '公式', powerpoint: '草稿' },
    slideRewrite: '改写文案',
    shorter: '更简短',
    footer: '写入',
    toggle: '更多写入方式',
    discard: '放弃',
  },
  en: {
    rewrite: 'Rewrite',
    formula: 'Sum B2:B4',
    card: { word: 'Draft', excel: 'Formula', powerpoint: 'Draft' },
    slideRewrite: 'Rewrite slide text',
    shorter: 'Shorter',
    footer: 'Write',
    toggle: 'More ways to write',
    discard: 'Discard',
  },
} as const;

/**
 * Opens the browser demo for a host and makes its sample result: a rewrite in Word, a
 * formula in Excel, slide text in PowerPoint. Returns the result's region and its footer.
 */
async function sampleResult(page: Page, host: Host, language: Language) {
  const copy = COPY[language];
  await page.goto('/?demo-host=' + host);
  if (host === 'powerpoint') {
    await chooseAction(page, copy.slideRewrite);
    await send(page, copy.shorter);
  } else if (host === 'word') await startWith(page, copy.rewrite);
  else await send(page, copy.formula);
  const result = page.getByRole('region', { name: copy.card[host], exact: true });
  return { result, footer: result.getByRole('group', { name: copy.footer, exact: true }) };
}

const box = async (page: Page, selector: string) =>
  (await page.locator(selector).first().boundingBox())!;

for (const language of ['zh-CN', 'en'] as const)
  for (const width of [320, 420])
    for (const host of ['word', 'excel', 'powerpoint'] as const)
      test(`${language} ${width}px ${host}: the work page fits with a result`, async ({ page }) => {
        await useLanguage(page, language);
        await page.setViewportSize({ width, height: 700 });
        const { result, footer } = await sampleResult(page, host, language);
        await expect(footer).toBeVisible();
        expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
          width,
        );
        const copy = COPY[language];
        const buttons = footer.getByRole('button');
        const main = (await buttons.first().boundingBox())!;
        const toggle = (await footer.getByRole('button', { name: copy.toggle }).boundingBox())!;
        const discard = (await footer.getByRole('button', { name: copy.discard }).boundingBox())!;
        const middle = (item: { y: number; height: number }) => item.y + item.height / 2;
        expect(Math.abs(middle(toggle) - middle(main))).toBeLessThanOrEqual(1);
        expect(Math.abs(middle(discard) - middle(main))).toBeLessThanOrEqual(1);
        expect(discard.x + discard.width).toBeLessThanOrEqual(width);
        // The new result comes into view below the header, and nothing pinned covers its title.
        const heading = result.getByRole('heading', { level: 2 }).first();
        const header = await box(page, '.app-header');
        const pinned = page.locator('.assistant-composer');
        await expect
          .poll(async () => {
            const title = (await heading.boundingBox())!;
            const cover = (await pinned.boundingBox())!;
            return title.y >= header.y + header.height && title.y + title.height <= cover.y;
          })
          .toBe(true);
        // A short result shows whole, its write buttons above the box.
        if (host === 'excel')
          await expect
            .poll(async () => {
              const actions = (await footer.boundingBox())!;
              return actions.y + actions.height <= (await box(page, '.assistant-composer')).y;
            })
            .toBe(true);
      });

test('desktop keeps the conversation in one centred column', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 800 });
  const { result } = await sampleResult(page, 'word', 'zh-CN');
  await expect(result.getByRole('group', { name: '写入' })).toBeVisible();
  const column = await box(page, '.assistant');
  const card = (await result.boundingBox())!;
  const composer = await box(page, '.assistant-composer');
  const view = await page.evaluate(() => document.documentElement.clientWidth);
  expect(Math.round(column.width)).toBe(760);
  expect(Math.abs(column.x - (view - column.width) / 2)).toBeLessThanOrEqual(1);
  for (const part of [card, composer]) {
    expect(Math.round(part.x)).toBe(Math.round(column.x));
    expect(Math.round(part.width)).toBe(760);
  }
});

test('keyboard path through the split button and the fill-down dialog', async ({
  page,
  browserName,
}) => {
  test.skip(
    browserName === 'webkit',
    'Safari skips buttons when tabbing without Full Keyboard Access',
  );
  await page.setViewportSize({ width: 360, height: 700 });
  const { result } = await sampleResult(page, 'excel', 'zh-CN');
  const toggle = result.getByRole('button', { name: '更多写入方式' });
  await expect(toggle).toBeVisible();
  // Back from the box, past the refine chips, 放弃 and 复制, to the write menu.
  for (let i = 0; i < 40 && !(await toggle.evaluate((el) => el === document.activeElement)); i++)
    await page.keyboard.press('Shift+Tab');
  await expect(toggle).toBeFocused();
  await page.keyboard.press('Enter');
  await expect(page.getByRole('menuitem', { name: '填充到下方…' })).toBeFocused();
  await page.keyboard.press('Enter');
  const dialog = page.getByRole('dialog', { name: '写入公式？' });
  await expect(dialog).toBeVisible();
  await expect(dialog.getByRole('button', { name: '返回检查' })).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(dialog).toBeHidden();
  await expect(toggle).toBeFocused();
});

test("the last change's menu shows in full, not cut off by the preview", async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 760 });
  const { result } = await sampleResult(page, 'word', 'zh-CN');
  const changes = result.getByRole('region', { name: '结果内容' }).getByRole('button');
  await expect(changes.first()).toBeVisible();
  await changes.last().focus();
  await page.keyboard.press('Enter');
  const reject = page.getByRole('menuitemradio', { name: '拒绝' });
  await expect(reject).toBeVisible();
  // Hit-test where 拒绝 is drawn; a click would scroll the box to reach a cut-off item.
  expect(
    await reject.evaluate((item) => {
      const where = item.getBoundingClientRect();
      const hit = document.elementFromPoint(
        where.left + where.width / 2,
        where.top + where.height / 2,
      );
      return hit?.closest('[role="menuitemradio"]') === item;
    }),
  ).toBe(true);
});

/**
 * Opens a card's menu where it crosses the request box, and returns the items that something
 * else covers where they are drawn. A short result ends well above the box, so the window
 * shrinks until the box is near; then the button moves up a little at a time, because a menu
 * with no room below opens above its button, clear of the box.
 */
async function coveredMenuItems(page: Page, toggle: Locator) {
  const height = await toggle.evaluate((el) => {
    const box = document.querySelector('.assistant-composer')!.getBoundingClientRect();
    return Math.round(el.getBoundingClientRect().bottom + scrollY + box.height + 8);
  });
  const { width, height: full } = page.viewportSize()!;
  await page.setViewportSize({ width, height: Math.min(height, full) });
  const menu = page.getByRole('menu');
  for (let gap = 8; gap <= 72; gap += 8) {
    await toggle.evaluate((el, above) => {
      const box = document.querySelector('.assistant-composer')!.getBoundingClientRect();
      window.scrollBy(0, el.getBoundingClientRect().bottom - box.top + above);
    }, gap);
    await toggle.click();
    await expect(menu).toBeVisible();
    const covered = await menu.evaluate((list) => {
      const box = document.querySelector('.assistant-composer')!.getBoundingClientRect();
      if (list.getBoundingClientRect().bottom <= box.top) return undefined;
      return [...list.querySelectorAll('[role^="menuitem"]')]
        .filter((item) => {
          const where = item.getBoundingClientRect();
          const hit = document.elementFromPoint(
            where.left + where.width / 2,
            where.top + where.height / 2,
          );
          return !item.contains(hit);
        })
        .map((item) => item.textContent?.trim());
    });
    if (covered) return covered;
    await page.keyboard.press('Escape');
    await expect(menu).toBeHidden();
  }
  // A menu that never crosses the box would make this check pass without testing anything.
  return ['(the menu missed the box)'];
}

for (const host of ['word', 'excel', 'powerpoint'] as const)
  test(`${host}: the write menu opens over the request box`, async ({ page }) => {
    await page.setViewportSize({ width: 360, height: 700 });
    const { result } = await sampleResult(page, host, 'zh-CN');
    const toggle = result.getByRole('button', { name: '更多写入方式' });
    expect(await coveredMenuItems(page, toggle)).toEqual([]);
  });

test('the result editor shows the draft in regular text', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 700 });
  const { result } = await sampleResult(page, 'word', 'zh-CN');
  await result.getByRole('button', { name: '编辑', exact: true }).click();
  const editor = result.getByLabel('编辑结果');
  await expect(editor).toBeVisible();
  expect(await editor.evaluate((el) => getComputedStyle(el).fontWeight)).toBe('400');
});

test('markup decisions survive switching to Final and back', async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 800 });
  const { result } = await sampleResult(page, 'word', 'zh-CN');
  const changes = result.getByRole('region', { name: '结果内容' }).getByRole('button');
  await expect(changes.first()).toBeVisible();
  const total = await changes.count();
  expect(total).toBeGreaterThan(1);
  // Click on the change's text: its first box is a 1px screen-reader prefix, which is
  // where Playwright would aim otherwise.
  await changes.first().click({ position: { x: 8, y: 8 } });
  await page.getByRole('menuitemradio', { name: '拒绝' }).click();
  const count = `接受 ${total - 1} / ${total} 处修改`;
  await expect(result).toContainText(count);
  await result.getByRole('radio', { name: '最终稿' }).click();
  await expect(changes).toHaveCount(0);
  await result.getByRole('radio', { name: '修订' }).click();
  await expect(changes.first()).toContainText('已拒绝');
  await expect(result).toContainText(count);
});
