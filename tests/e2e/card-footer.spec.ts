// A card's footer: its main action stays in the window, just above the request box, however
// tall the card is, and gives way to whatever the box needs.
import { expect, test, type Locator, type Page } from '@playwright/test';
import {
  askFormula,
  openPlanSlide,
  planDeck,
  openPlus,
  startWith,
  useLanguage,
  useTestModel,
} from './shell-helpers';

const LONG = Array.from(
  { length: 40 },
  (_, i) => `第 ${i + 1} 条：本季度的响应时间、交付节奏和客户反馈都有变化。`,
).join('\n');

const composer = async (page: Page) => (await page.locator('.assistant-composer').boundingBox())!;

/** `button` is whole, between the header and the request box. */
async function expectInReach(page: Page, button: Locator) {
  await expect
    .poll(async () => {
      const box = (await button.boundingBox())!;
      const header = (await page.locator('.app-header').boundingBox())!;
      return (
        box.y >= header.y + header.height && box.y + box.height <= (await composer(page)).y + 0.5
      );
    })
    .toBe(true);
}

/** Scrolls the page from the card's top, through its middle, to the end. */
async function throughCard(card: Locator, check: () => Promise<void>) {
  for (const part of [0, 0.25, 0.5, 0.75, 1]) {
    await card.evaluate((element, at) => {
      const { top, height } = element.getBoundingClientRect();
      window.scrollTo(0, scrollY + top - 48 + at * height);
    }, part);
    await check();
  }
}

async function longRewrite(page: Page, language: 'zh-CN' | 'en' = 'zh-CN') {
  await useTestModel(page, LONG);
  await useLanguage(page, language);
  await page.goto('/?demo-host=word&demo-office=older');
  await startWith(page, language === 'en' ? 'Rewrite' : '改写润色');
  const card = page.getByRole('region', { name: /^(草稿|Draft)$/ });
  const footer = card.getByRole('group', { name: /^(写入|Write)$/ });
  await expect(footer).toBeVisible();
  return { card, footer };
}

for (const language of ['zh-CN', 'en'] as const)
  test(`${language}: a tall result keeps its write button in the window`, async ({ page }) => {
    await page.setViewportSize({ width: 360, height: 600 });
    const { card, footer } = await longRewrite(page, language);
    expect((await card.boundingBox())!.height).toBeGreaterThan(900);
    const write = footer.getByRole('button', { name: /^(替换选区|Replace selection)$/ });
    await expectInReach(page, write);
    await throughCard(card, () => expectInReach(page, write));
  });

test('the footer moves up with a growing box, and never over a panel', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 640 });
  const { footer } = await longRewrite(page);
  const write = footer.getByRole('button', { name: '替换选区', exact: true });
  const before = await composer(page);
  await page.getByRole('textbox', { name: '输入要求' }).fill('一\n二\n三\n四\n五\n六');
  await expect.poll(async () => (await composer(page)).y).toBeLessThan(before.y - 40);
  await expectInReach(page, write);
  await openPlus(page, '粘贴文字');
  const panel = page.locator('.assistant-panel');
  await expect(panel).toBeVisible();
  await expect
    .poll(async () => {
      const box = (await footer.boundingBox())!;
      return box.y + box.height <= (await panel.boundingBox())!.y + 0.5;
    })
    .toBe(true);
});

/** Every item of the open menu is whole in the window and takes a click at its middle. */
async function expectWholeMenu(page: Page, height: number) {
  const items = page.locator('[data-menu-entry]');
  await expect(items.first()).toBeVisible();
  for (const item of await items.all()) {
    const box = (await item.boundingBox())!;
    expect(box.y).toBeGreaterThanOrEqual(0);
    expect(box.y + box.height).toBeLessThanOrEqual(height);
    expect(
      await item.evaluate((element) => {
        const { left, top, width, height: tall } = element.getBoundingClientRect();
        return element.contains(document.elementFromPoint(left + width / 2, top + tall / 2));
      }),
    ).toBe(true);
  }
  await items.last().click();
  await expect(items.first()).toBeHidden();
}

test("a pinned footer's menu and the box's menus open over each other", async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 600 });
  const { footer } = await longRewrite(page);
  await footer.getByRole('button', { name: '更多写入方式' }).click();
  await expectWholeMenu(page, 600);
  await page.getByRole('button', { name: /^操作：/ }).click();
  await expectWholeMenu(page, 600);
  await page.getByRole('button', { name: '添加内容' }).click();
  await expectWholeMenu(page, 600);
});

test('a short card ends in its footer, with no gap under it', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 760 });
  await page.goto('/?demo-host=excel');
  await askFormula(page, '求和 B2:B4');
  const card = page.getByRole('region', { name: '公式', exact: true });
  const footer = card.getByRole('group', { name: '写入', exact: true });
  await expect(footer).toBeVisible();
  const ends = async (part: Locator) => {
    const box = (await part.boundingBox())!;
    return box.y + box.height;
  };
  expect(Math.abs((await ends(card)) - (await ends(footer)))).toBeLessThanOrEqual(1.5);
  // Its menu has room on one side or the other.
  await footer.getByRole('button', { name: '更多写入方式' }).click();
  const menu = (await page.getByRole('menu').boundingBox())!;
  expect(menu.y).toBeGreaterThanOrEqual(0);
  expect(menu.y + menu.height).toBeLessThanOrEqual(760);
});

test("the footer's fade leaves a short card's last line clear", async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 760 });
  await useTestModel(page, '=SUM(B2:B4)');
  await page.goto('/?demo-host=excel');
  await askFormula(page, '求和 B2:B4');
  const card = page.getByRole('region', { name: '公式', exact: true });
  const footer = card.getByRole('group', { name: '写入', exact: true });
  await expect(footer).toBeVisible();
  const clear = await footer.evaluate((bar) => {
    const fade = parseFloat(getComputedStyle(bar, '::before').height);
    const text = document.createRange();
    text.selectNodeContents(bar.previousElementSibling!);
    return bar.getBoundingClientRect().top - fade - text.getBoundingClientRect().bottom;
  });
  expect(clear).toBeGreaterThanOrEqual(0);
});

test('a focused field is clear of the footer and the box', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 640 });
  await page.goto('/?demo-host=powerpoint');
  const plan = await planDeck(page, '做一份季度经营汇报');
  const footer = plan.locator('.action-footer');
  await openPlanSlide(plan, 6);
  const field = plan.getByRole('textbox', { name: '第 6 页结论' });
  // In the window, where a browser won't scroll to it on focus, but under the footer.
  await field.evaluate((element) => {
    const bar = element.closest('.result-area')!.querySelector('.action-footer')!;
    window.scrollBy(
      0,
      element.getBoundingClientRect().bottom - bar.getBoundingClientRect().bottom + 4,
    );
  });
  const covered = async () => {
    const box = (await field.boundingBox())!;
    return box.y + box.height - (await footer.boundingBox())!.y;
  };
  expect(await covered()).toBeGreaterThan(0);
  await field.focus();
  await expect.poll(covered).toBeLessThanOrEqual(0);
});

test('in a very short window the footer scrolls with its card', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 400 });
  const { card, footer } = await longRewrite(page);
  const gap = async () => {
    const outer = (await card.boundingBox())!;
    const inner = (await footer.boundingBox())!;
    return outer.y + outer.height - (inner.y + inner.height);
  };
  expect(Math.abs(await gap())).toBeLessThanOrEqual(1.5);
});
