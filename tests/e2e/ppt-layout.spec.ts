// PowerPoint on the new layout: the deck card and More tools fit narrow panes in both
// languages, the card keeps one column in the thread while More tools puts a tool's inputs
// beside its result on desktop, the pinned box leaves a focused field clear, and the card's
// design panel works from the keyboard.
import { expect, test, type Locator, type Page } from '@playwright/test';
import {
  BUILD,
  buildDeck,
  chooseApp,
  lowContrast,
  openMoreTools,
  openPlanSlide,
  planDeck,
  thumbnail,
  useLanguage,
  useOfficeWidths,
} from './shell-helpers';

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

/** `part` is whole between the header and what is pinned over the bottom of the window. */
async function expectShown(page: Page, card: Locator, part: Locator) {
  await expect
    .poll(async () => {
      const box = (await part.boundingBox())!;
      const header = (await page.locator('.app-header').boundingBox())!;
      const footer = (await card.locator('.action-footer').boundingBox())!;
      return box.y >= header.y + header.height - 0.5 && box.y + box.height <= footer.y + 0.5;
    })
    .toBe(true);
}

for (const language of ['zh-CN', 'en'] as const)
  test(`${language}: a new deck shows its slide, thumbnails, tools and main button at once`, async ({
    page,
  }) => {
    await useLanguage(page, language);
    await page.setViewportSize({ width: 360, height: 720 });
    await page.goto('/?demo-host=powerpoint');
    const deck = await buildDeck(page, COPY[language].deckRequest);
    for (const part of [
      deck.getByRole('figure').first(),
      deck.getByRole('list', { name: /^(幻灯片缩略图|Slide thumbnails)$/ }),
      deck.getByRole('group', { name: /^(整稿工具|Deck tools)$/ }),
    ])
      await expectShown(page, deck, part);
    const insert = deck.getByRole('button', {
      name: /^(插入当前演示稿末尾|Append to current deck)$/,
    });
    const box = (await insert.boundingBox())!;
    const composer = (await page.locator('.assistant-composer').boundingBox())!;
    expect(box.y + box.height).toBeLessThanOrEqual(composer.y + 0.5);
  });

for (const language of ['zh-CN', 'en'] as const)
  test(`${language} 320px: a deck's tools and buttons keep their words, on one row each`, async ({
    page,
  }) => {
    await useLanguage(page, language);
    await page.setViewportSize({ width: 320, height: 720 });
    await page.goto('/?demo-host=powerpoint');
    const deck = await buildDeck(page, COPY[language].deckRequest);
    await useOfficeWidths(page);
    const tools = deck.getByRole('group', { name: /^(整稿工具|Deck tools)$/ });
    expect((await tools.boundingBox())!.height).toBeLessThanOrEqual(40);
    expect((await deck.locator('.action-footer__row').boundingBox())!.height).toBeLessThanOrEqual(
      36,
    );
    expect((await deck.locator('.result-header').boundingBox())!.height).toBeLessThanOrEqual(36);
    const cut = await deck.evaluate((card) =>
      [
        ...card.querySelectorAll(
          '.ppt-toolbar button, .action-footer button, .ppt-section > summary h3',
        ),
      ]
        .filter((part) => part.scrollWidth > part.clientWidth + 1)
        .map((part) => part.textContent),
    );
    expect(cut).toEqual([]);
  });

for (const colorScheme of ['light', 'dark'] as const)
  test(`${colorScheme}: a plan and a deck stay readable, and an unbroken title stays inside`, async ({
    page,
  }) => {
    await page.emulateMedia({ colorScheme });
    await page.setViewportSize({ width: 360, height: 720 });
    await page.goto('/?demo-host=powerpoint');
    const inside = () =>
      page.evaluate(
        () => document.documentElement.scrollWidth <= document.documentElement.clientWidth,
      );
    const plan = await planDeck(page, '做一份季度经营汇报');
    await openPlanSlide(plan, 2);
    const takeaway = plan.getByRole('textbox', { name: '第 2 页结论' });
    await takeaway.fill('');
    expect(await lowContrast(page)).toEqual([]);
    await takeaway.fill('x'.repeat(64));
    expect(await inside()).toBe(true);
    await plan.getByRole('button', { name: BUILD }).click();
    const deck = page.getByRole('region', { name: '演示稿', exact: true });
    await expect(thumbnail(deck, 1)).toBeVisible();
    await deck.getByRole('heading', { name: '修改第 1 页' }).click();
    for (const name of ['设计', '换主题', '布局', '检查']) {
      const tool = deck.getByRole('button', { name, exact: true });
      await tool.click();
      expect(await lowContrast(page), name).toEqual([]);
      expect(await inside(), name).toBe(true);
      await tool.click();
    }
  });

test('an opened part comes into view, and the slide it changes stays there', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 720 });
  await page.goto('/?demo-host=powerpoint');
  const plan = await planDeck(page, '做一份季度经营汇报');
  await openPlanSlide(plan, 8);
  await expectShown(page, plan, plan.getByRole('textbox', { name: '第 8 页结论' }));
  await expectShown(page, plan, plan.getByRole('button', { name: '删除第 8 页' }));
  await plan.getByRole('button', { name: BUILD }).click();
  const deck = page.getByRole('region', { name: '演示稿', exact: true });
  await expect(thumbnail(deck, 1)).toBeVisible();
  const slide = deck.getByRole('figure', { name: '第 1 页预览' });
  await deck.getByRole('heading', { name: '修改第 1 页' }).click();
  await expectShown(page, deck, slide);
  await expectShown(page, deck, deck.getByRole('button', { name: '优化本页内容' }));
  await deck.getByRole('heading', { name: '修改第 1 页' }).click();
  await deck.getByRole('button', { name: '设计', exact: true }).click();
  await expectShown(page, deck, slide);
  await expectShown(page, deck, deck.getByRole('button', { name: '使用模板文件…' }));
});

for (const [width, least] of [
  [1280, 640],
  [960, 480],
] as const)
  test(`desktop ${width}px: a deck gets the window's width, with the slide's fields beside it`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height: 800 });
    await page.goto('/?demo-host=powerpoint');
    const deck = await buildDeck(page, '做一份季度经营汇报');
    const box = async (part: Locator) => (await part.boundingBox())!;
    const figure = deck.getByRole('figure', { name: '第 1 页预览' });
    const fields = deck.getByRole('region', { name: '修改第 1 页' });
    await expect(figure).toBeVisible();
    const card = await box(deck);
    const slide = await box(figure);
    const inspector = await box(fields);
    expect(card.width).toBeGreaterThan(Math.min(1040, width - 70));
    expect(card.width).toBeLessThanOrEqual(1080);
    expect(slide.width).toBeGreaterThanOrEqual(least);
    expect(inspector.x).toBeGreaterThan(slide.x + slide.width);
    expect(Math.abs(inspector.y - slide.y)).toBeLessThanOrEqual(12);
    // The tools share the header's row with the deck's title, and download has its name.
    const title = await box(deck.getByRole('heading', { level: 2 }).first());
    for (const name of ['设计', '换主题', '布局', '检查']) {
      const tool = await box(deck.getByRole('button', { name, exact: true }));
      expect(Math.abs(tool.y + tool.height / 2 - (title.y + title.height / 2))).toBeLessThan(6);
    }
    await expect(
      deck.locator('.action-footer').getByRole('button', { name: '下载完整 PPT' }),
    ).toHaveText('下载完整 PPT');
    // An open tool shows beside the slide, over its fields, and takes the keyboard next.
    await deck.getByRole('button', { name: '设计', exact: true }).click();
    const design = await box(deck.getByRole('region', { name: '设计', exact: true }));
    expect(design.x).toBeGreaterThan(slide.x + slide.width);
    await expect(figure).toBeInViewport({ ratio: 0.9 });
    await deck.getByRole('button', { name: '设计', exact: true }).click();
    // The request box is as wide as the card, and the slide stays while its fields scroll.
    const request = await box(page.locator('.assistant-composer'));
    expect(Math.abs(request.width - card.width)).toBeLessThanOrEqual(1);
    await fields.getByText('调整页序或移除本页').scrollIntoViewIfNeeded();
    await page.evaluate(() => window.scrollTo(0, document.documentElement.scrollHeight));
    const header = await box(page.locator('.app-header'));
    expect((await box(figure)).y).toBeGreaterThanOrEqual(header.y + header.height);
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

test("neither the box nor the card's footer covers a focused field in the deck card", async ({
  page,
}) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/?demo-host=powerpoint');
  const deck = await buildDeck(page, '做一份季度经营汇报');
  // The footer sits on top of the box, so clear of the footer is clear of both.
  await deck.getByRole('heading', { name: '修改第 1 页' }).click();
  await expectFocusClear(
    deck.getByRole('textbox', { name: '演讲备注' }),
    deck.locator('.action-footer'),
  );
});

test("the deck's menu stays under the pointer over the pinned box", async ({ page }) => {
  const afterFocusScroll = () =>
    page.evaluate(
      () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
    );
  await page.setViewportSize({ width: 1280, height: 720 });
  await page.goto('/?demo-host=powerpoint');
  const deck = await buildDeck(page, '做一份 2 页的季度经营复盘');
  await deck.getByRole('button', { name: '更多使用方式' }).click();
  const item = page.getByRole('menuitem', { name: '在工作副本中继续编辑' });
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
  const title = deck.getByRole('heading', { level: 2 }).first();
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
  await deck.getByRole('button', { name: '换主题', exact: true }).focus();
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
