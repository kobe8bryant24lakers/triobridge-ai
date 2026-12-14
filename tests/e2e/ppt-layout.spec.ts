// PowerPoint's workflows on the new layout: they fit narrow panes in both languages, sit
// side by side on desktop, keep a focused field clear of the pinned bar, and their tool
// panels work from the keyboard.
import { expect, test, type Page } from '@playwright/test';
import { chooseApp, openMoreTools } from './shell-helpers';

type Language = 'zh-CN' | 'en';
type Workflow = 'generate' | 'edit' | 'chart';

const COPY = {
  'zh-CN': {
    generate: '素材生成',
    brief: '演示要求',
    briefText: '季度经营汇报',
    generateDeck: '生成整套 PPT',
    deckBar: '使用这份草稿',
    edit: '编辑现有',
    read: '读取页面与对象',
    instructions: '编辑要求',
    instructionsText: '把标题改得更直接',
    propose: '生成局部修改方案',
    applyBar: '应用改动',
    chart: '数据图表',
    data: '含表头的数据',
    chartBar: '使用这张图表',
  },
  en: {
    generate: 'Create from files',
    brief: 'Presentation brief',
    briefText: 'Quarterly business review',
    generateDeck: 'Generate deck',
    deckBar: 'Use this draft',
    edit: 'Edit slides',
    read: 'Read slides and objects',
    instructions: 'Editing instructions',
    instructionsText: 'Make the title more direct',
    propose: 'Generate edit proposal',
    applyBar: 'Apply changes',
    chart: 'Charts',
    data: 'Data with headers',
    chartBar: 'Use this chart',
  },
} as const;

async function useLanguage(page: Page, language: Language) {
  await page.addInitScript(
    (value) => localStorage.setItem('triobridge.ui-language.v1', value),
    language,
  );
}

/** Runs a workflow to its result in the PowerPoint demo and returns the result's bar. */
async function runWorkflow(page: Page, workflow: Workflow, language: Language = 'zh-CN') {
  const copy = COPY[language];
  if (workflow === 'generate') {
    await openMoreTools(page, copy.generate);
    await page.getByRole('textbox', { name: copy.brief, exact: true }).fill(copy.briefText);
    await page.getByRole('button', { name: copy.generateDeck, exact: true }).click();
    return page.getByRole('group', { name: copy.deckBar, exact: true });
  }
  if (workflow === 'edit') {
    await openMoreTools(page, copy.edit);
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
    for (const workflow of ['generate', 'edit', 'chart'] as const)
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
  test(`desktop ${width}px puts sources, the slide and its inspector side by side`, async ({
    page,
  }) => {
    await page.setViewportSize({ width, height: 860 });
    await page.goto('/?demo-host=powerpoint');
    await runWorkflow(page, 'generate');
    const figure = page.getByRole('figure', { name: '第 1 页预览' });
    await expect(figure).toBeVisible();
    const brief = (await page
      .getByRole('textbox', { name: '演示要求', exact: true })
      .boundingBox())!;
    const slide = (await figure.boundingBox())!;
    const inspector = (await page.getByRole('region', { name: '修改第 1 页' }).boundingBox())!;
    const tools = (await page.getByRole('group', { name: '整稿工具' }).boundingBox())!;
    expect(brief.x + brief.width).toBeLessThan(slide.x);
    expect(inspector.x).toBeGreaterThan(slide.x + slide.width);
    for (const box of [brief, slide, inspector])
      expect(tools.y + tools.height).toBeLessThanOrEqual(box.y);
    if (width === 960) expect(slide.width).toBeGreaterThanOrEqual(320);
  });

test("desktop puts each workflow's inputs beside its result", async ({ page }) => {
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=powerpoint');
  await runWorkflow(page, 'edit');
  const instructions = (await page.getByRole('textbox', { name: '编辑要求' }).boundingBox())!;
  const review = (await page.getByRole('region', { name: '改动预览' }).boundingBox())!;
  expect(instructions.x + instructions.width).toBeLessThan(review.x);
  await runWorkflow(page, 'chart');
  const data = (await page.getByLabel('含表头的数据').boundingBox())!;
  const chart = (await page.getByRole('region', { name: '图表预览' }).boundingBox())!;
  expect(data.x + data.width).toBeLessThan(chart.x);
});

test('the insert bar does not cover a focused field', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 700 });
  await page.goto('/?demo-host=powerpoint');
  const bar = await runWorkflow(page, 'generate');
  // In the pane the slide inspector (修改第 1 页) starts open, so its fields are showing.
  const notes = page.getByRole('textbox', { name: '演讲备注' });
  await expect(notes).toBeVisible();
  const coveredBy = async () => {
    const field = (await notes.boundingBox())!;
    const pinned = (await bar.boundingBox())!;
    return field.y + field.height - pinned.y;
  };
  // Put the field inside the window but under the pinned bar: a browser sees it as visible
  // and won't scroll to it on focus unless the field asks for room below it.
  await notes.evaluate((field) => {
    window.scrollBy(0, field.getBoundingClientRect().bottom - (innerHeight - 4));
  });
  expect(await coveredBy()).toBeGreaterThan(0);
  await notes.focus();
  await expect.poll(coveredBy).toBeLessThanOrEqual(0);
});

test('keyboard through a tool panel', async ({ page, browserName }) => {
  test.skip(
    browserName === 'webkit',
    'Safari skips buttons when tabbing without Full Keyboard Access',
  );
  await page.setViewportSize({ width: 1280, height: 860 });
  await page.goto('/?demo-host=powerpoint');
  await openMoreTools(page, '素材生成');
  const style = page.getByRole('button', { name: '样式', exact: true });
  await page.getByRole('button', { name: '模板', exact: true }).focus();
  await page.keyboard.press('Tab');
  await expect(style).toBeFocused();
  await page.keyboard.press('Enter');
  const panel = page.getByRole('region', { name: '样式', exact: true });
  await expect(panel).toBeVisible();
  await page.keyboard.press('Escape');
  await expect(panel).toBeHidden();
  await expect(style).toBeFocused();
});

test('a file picker styled as a button centres its text', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 760 });
  await page.goto('/');
  await chooseApp(page, 'PowerPoint');
  await openMoreTools(page, '编辑现有');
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
