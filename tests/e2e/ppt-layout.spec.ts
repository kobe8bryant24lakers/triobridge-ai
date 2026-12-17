// PowerPoint on the new layout: the deck card and More tools fit narrow panes in both
// languages, the card keeps one column in the thread while More tools puts a tool's inputs
// beside its result on desktop, the pinned box leaves a focused field clear, and the card's
// design panel works from the keyboard.
import { expect, test, type Locator, type Page } from '@playwright/test';
import { buildDeck, chooseApp, openMoreTools, useLanguage } from './shell-helpers';

type Language = 'zh-CN' | 'en';
type Workflow = 'deck' | 'slides' | 'chart';

const COPY = {
  'zh-CN': {
    deckRequest: '做一份季度经营汇报',
    deckBar: '使用这份草稿',
    slides: '页面工具',
    read: '读取页面与对象',
    instructions: '编辑要求',
    instructionsText: '把标题改得更直接',
    propose: '生成局部修改方案',
    applyBar: '应用改动',
    chart: '图表工具',
    data: '含表头的数据',
    chartBar: '使用这张图表',
  },
  en: {
    deckRequest: 'Make a quarterly business review',
    deckBar: 'Use this draft',
    slides: 'Slide tools',
    read: 'Read slides and objects',
    instructions: 'Editing instructions',
    instructionsText: 'Make the title more direct',
    propose: 'Generate edit proposal',
    applyBar: 'Apply changes',
    chart: 'Chart builder',
    data: 'Data with headers',
    chartBar: 'Use this chart',
  },
} as const;

/**
 * Runs a tool to its result in the PowerPoint demo and returns the result's bar: a deck from
 * the box, or 页面工具 and 图表工具 in More tools.
 */
async function runWorkflow(page: Page, workflow: Workflow, language: Language = 'zh-CN') {
  const copy = COPY[language];
  if (workflow === 'deck') {
    const deck = await buildDeck(page, copy.deckRequest);
    return deck.getByRole('group', { name: copy.deckBar, exact: true });
  }
  if (workflow === 'slides') {
    await openMoreTools(page, copy.slides);
    await page.getByRole('button', { name: copy.read, exact: true }).click();
    await page.getByRole('textbox', { name: copy.instructions }).fill(copy.instructionsText);
    await page.getByRole('button', { name: copy.propose, exact: true }).click();
    return page.getByRole('group', { name: copy.applyBar, exact: true });
  }
  await openMoreTools(page, copy.chart);
  const data = page.getByLabel(copy.data);
  await data.fill((await data.getAttribute('placeholder'))!);
  return page.getByRole('group', { name: copy.chartBar, exact: true });
}

for (const language of ['zh-CN', 'en'] as const)
  for (const width of [320, 420])
    for (const workflow of ['deck', 'slides', 'chart'] as const)
      test(`${language} ${width}px ${workflow}: fits`, async ({ page }) => {
        await useLanguage(page, language);
        await page.setViewportSize({ width, height: 700 });
        await page.goto('/?demo-host=powerpoint');
        const bar = await runWorkflow(page, workflow, language);
        await bar.scrollIntoViewIfNeeded();
        await expect(bar).toBeVisible();
        expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
          width,
        );
        await expect
          .poll(async () => {
            const box = (await bar.boundingBox())!;
            return box.y + box.height;
          })
          .toBeLessThanOrEqual(700);
      });

for (const width of [1280, 960])
  test(`desktop ${width}px: the deck card puts the slide and its inspector side by side`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height: 860 });
    await page.goto('/?demo-host=powerpoint');
    const deck = await buildDeck(page, '做一份季度经营汇报');
    const figure = deck.getByRole('figure', { name: '第 1 页预览' });
    await expect(figure).toBeVisible();
    // The card sits in the thread, at most 760px wide, with the deck tools at its head.
    const card = (await deck.boundingBox())!;
    const slide = (await figure.boundingBox())!;
    const inspector = (await deck.getByRole('region', { name: '修改第 1 页' }).boundingBox())!;
    const tools = (await deck.getByRole('group', { name: '整稿工具' }).boundingBox())!;
    expect(card.width).toBeLessThanOrEqual(760);
    expect(inspector.x).toBeGreaterThan(slide.x + slide.width);
    for (const box of [slide, inspector]) expect(tools.y + tools.height).toBeLessThanOrEqual(box.y);
    expect(slide.width).toBeGreaterThanOrEqual(320);
  });

test("desktop More tools puts each tool's inputs beside its result", async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=powerpoint');
  await runWorkflow(page, 'slides');
  const instructions = (await page.getByRole('textbox', { name: '编辑要求' }).boundingBox())!;
  const review = (await page.getByRole('region', { name: '改动预览' }).boundingBox())!;
  expect(instructions.x + instructions.width).toBeLessThan(review.x);
  await runWorkflow(page, 'chart');
  const data = (await page.getByLabel('含表头的数据').boundingBox())!;
  const chart = (await page.getByRole('region', { name: '图表预览' }).boundingBox())!;
  expect(data.x + data.width).toBeLessThan(chart.x);
});

/** Puts `field` in the window but under `pinned`, focuses it, and expects it clear. */
async function expectFocusClear(field: Locator, pinned: Locator) {
  await expect(field).toBeVisible();
  const coveredBy = async () => {
    const box = (await field.boundingBox())!;
    return box.y + box.height - (await pinned.boundingBox())!.y;
  };
  // A browser sees such a field as visible and won't scroll to it on focus by itself.
  await field.evaluate((element) => {
    window.scrollBy(0, element.getBoundingClientRect().bottom - (innerHeight - 4));
  });
  expect(await coveredBy()).toBeGreaterThan(0);
  await field.focus();
  await expect.poll(coveredBy).toBeLessThanOrEqual(0);
}

test('the pinned box does not cover a focused field in the deck card', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/?demo-host=powerpoint');
  const deck = await buildDeck(page, '做一份季度经营汇报');
  // In the thread the request box stays pinned, and the card's own bar scrolls with the card.
  // In the pane the slide inspector (修改第 1 页) starts open, so its fields are showing.
  await expectFocusClear(
    deck.getByRole('textbox', { name: '演讲备注' }),
    page.locator('form.assistant-composer'),
  );
});

test('the deck download menu stays under the pointer over the pinned box', async ({ page }) => {
  const afterFocusScroll = () =>
    page.evaluate(
      () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
    );
  await page.setViewportSize({ width: 1280, height: 720 });
  await page.goto('/?demo-host=powerpoint');
  const deck = await buildDeck(page, '做一份 2 页的季度经营复盘');
  await deck.getByRole('button', { name: '更多使用方式' }).click();
  const item = page.getByRole('menuitem', { name: '下载完整 PPT' });
  await afterFocusScroll();
  // Put the second item just over the top edge of the request box.
  await item.evaluate((el) => {
    const box = document.querySelector('.assistant-composer')!.getBoundingClientRect();
    window.scrollBy(0, el.getBoundingClientRect().top - (innerHeight - box.height) + 8);
  });
  const rect = (await item.boundingBox())!;
  const x = rect.x + rect.width / 2;
  const y = rect.y + rect.height / 2;
  expect(y).toBeGreaterThan((await page.locator('.assistant-composer').boundingBox())!.y);
  await page.mouse.move(x, y);
  await page.mouse.down();
  await afterFocusScroll();
  const hit = await item.evaluate(
    (el, point) => el.contains(document.elementFromPoint(point.x, point.y)),
    { x, y },
  );
  await page.mouse.up();
  expect(hit).toBe(true);
  await expect(item).toBeHidden();
});

test('a new deck card comes into view from its title, under the header', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/?demo-host=powerpoint');
  // The card is taller than the window and takes focus as it shows; the box above keeps a
  // focused field clear, but must not scroll the card's title away.
  const deck = await buildDeck(page, '做一份季度经营汇报');
  await page.evaluate(
    () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
  );
  const header = (await page.getByRole('banner').boundingBox())!;
  const title = deck.getByRole('heading', { name: /^演示稿/ }).first();
  await expect(title).toBeInViewport();
  expect((await title.boundingBox())!.y).toBeGreaterThanOrEqual(header.y + header.height);
});

test('the insert bar in More tools does not cover a focused field', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/?demo-host=powerpoint');
  // More tools hides the conversation, so a tool's own bar is what stays pinned.
  const bar = await runWorkflow(page, 'slides');
  const review = page.getByRole('region', { name: '改动预览' });
  await expectFocusClear(review.getByRole('checkbox').first(), bar);
});

test("keyboard through the deck card's design panel", async ({ page, browserName }) => {
  test.skip(
    browserName === 'webkit',
    'Safari skips buttons when tabbing without Full Keyboard Access',
  );
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=powerpoint');
  const deck = await buildDeck(page, '做一份季度经营汇报');
  // A card gathers 模板, 样式 and 尺寸 under one 设计 panel, before the deck's tools.
  const design = deck.getByRole('button', { name: '设计', exact: true });
  await deck.getByRole('button', { name: '检查成稿', exact: true }).focus();
  await page.keyboard.press('Shift+Tab');
  await expect(design).toBeFocused();
  await page.keyboard.press('Enter');
  const panel = deck.getByRole('region', { name: '设计', exact: true });
  await expect(panel).toBeVisible();
  await expect(panel.getByRole('heading', { name: '样式', exact: true })).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(panel).toBeHidden();
  await expect(design).toBeFocused();
});

test('a file picker styled as a button centres its text', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 760 });
  await page.goto('/');
  await chooseApp(page, 'PowerPoint');
  // Before any copy, 工作副本 starts with opening one.
  await openMoreTools(page, '工作副本');
  // The picker is a label around a hidden file input; its text must sit mid-button.
  const offset = await page.getByLabel('打开 PPTX 工作副本').evaluate((input) => {
    const label = input.closest('label')!;
    const range = document.createRange();
    range.selectNodeContents(label.firstChild!);
    const text = range.getBoundingClientRect();
    const box = label.getBoundingClientRect();
    return text.top + text.height / 2 - (box.top + box.height / 2);
  });
  expect(Math.abs(offset)).toBeLessThanOrEqual(2);
});
