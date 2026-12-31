// The first screen: at every size a pane opens at, in both languages and every app, the
// request box is whole and in view, and every starter above it can be reached.
import { expect, test, type Page } from '@playwright/test';
import {
  chooseAction,
  openPlus,
  pickTool,
  send,
  startWith,
  useLanguage,
  useTestModel,
  useWideFont,
} from './shell-helpers';

const OFFICE_PANE = '/tests/e2e/fixtures/office-pane.html';
const HEADER = 48;

const box = async (page: Page, selector: string) =>
  (await page.locator(selector).first().boundingBox())!;

/** Opens an app's first screen, inside Office or in the browser demo. */
async function open(page: Page, host: string, entry: 'Office' | 'demo') {
  if (entry === 'Office') await useTestModel(page, 'unused');
  await page.goto(entry === 'Office' ? `${OFFICE_PANE}?host=${host}` : `/?demo-host=${host}`);
  await expect(page.locator('.assistant-starter').first()).toBeVisible();
}

/** The whole request box is between the header and the bottom of the window. */
async function expectWholeBox(page: Page, height: number) {
  const request = await box(page, '.assistant-composer-box');
  expect(request.y).toBeGreaterThanOrEqual(HEADER);
  expect(request.y + request.height).toBeLessThanOrEqual(height);
}

for (const language of ['zh-CN', 'en'] as const)
  for (const host of ['word', 'excel', 'powerpoint'] as const)
    for (const [width, height] of [
      [340, 600],
      [360, 560],
    ] as const)
      for (const entry of ['Office', 'demo'] as const)
        test(`${language} ${width}×${height} ${host} (${entry}): the whole box is in the window at once`, async ({
          page,
        }) => {
          await useLanguage(page, language);
          await page.setViewportSize({ width, height });
          await open(page, host, entry);
          await expectWholeBox(page, height);
          // Inside Office the starters fit above it too; the demo's strip may make them scroll.
          if (entry === 'Office')
            expect(
              await page.evaluate(() => document.documentElement.scrollHeight - innerHeight),
            ).toBeLessThanOrEqual(0);
          await page.evaluate(() => window.scrollTo(0, document.documentElement.scrollHeight));
          const last = (await page.locator('.assistant-starter').last().boundingBox())!;
          const composer = await box(page, '.assistant-composer');
          expect(last.y + last.height).toBeLessThanOrEqual(composer.y + 0.5);
          await expectWholeBox(page, height);
        });

test('the box keeps its place when a conversation starts', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 720 });
  await open(page, 'word', 'demo');
  const bottom = async () => {
    const request = await box(page, '.assistant-composer-box');
    return request.y + request.height;
  };
  const before = await bottom();
  await startWith(page, '改写润色');
  await expect(page.getByRole('region', { name: '草稿', exact: true })).toBeVisible();
  expect(Math.abs((await bottom()) - before)).toBeLessThanOrEqual(1);
});

test('a very short pane keeps the box whole', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 420 });
  await open(page, 'word', 'Office');
  await expectWholeBox(page, 420);
  await page.evaluate(() => window.scrollTo(0, document.documentElement.scrollHeight));
  const last = (await page.locator('.assistant-starter').last().boundingBox())!;
  expect(last.y + last.height).toBeLessThanOrEqual((await box(page, '.assistant-composer')).y + 1);
});

for (const height of [560, 420])
  test(`360×${height}: pasted text leaves the box usable`, async ({ page }) => {
    await page.setViewportSize({ width: 360, height });
    await open(page, 'word', 'Office');
    await openPlus(page, '粘贴文字');
    await page
      .getByRole('textbox', { name: '参考内容' })
      .fill(Array.from({ length: 30 }, (_, i) => `第 ${i + 1} 行`).join('\n'));
    await expectWholeBox(page, height);
    const panel = await box(page, '.assistant-panel');
    expect(panel.y).toBeGreaterThanOrEqual(HEADER);
  });

for (const host of ['word', 'excel', 'powerpoint'] as const)
  test(`320px ${host}: a starter keeps its whole name, and its note leaves whole or not at all`, async ({
    page,
  }) => {
    await useLanguage(page, 'en');
    await page.setViewportSize({ width: 320, height: 640 });
    await open(page, host, 'Office');
    await useWideFont(page);
    const cut = await page.locator('.assistant-starter').evaluateAll((rows) =>
      rows.flatMap((row) => {
        const line = row.getBoundingClientRect();
        return ['.assistant-starter-label', '.assistant-starter-description'].flatMap((part) => {
          const words = row.querySelector(part)!;
          const at = words.getBoundingClientRect();
          // A note that has wrapped out of its row is out of sight altogether.
          if (part.endsWith('description') && at.top >= line.bottom) return [];
          const whole =
            words.scrollWidth <= words.clientWidth + 1 &&
            at.right <= line.right &&
            at.bottom <= line.bottom + 0.5;
          return whole ? [] : [words.textContent];
        });
      }),
    );
    expect(cut).toEqual([]);
  });

for (const language of ['zh-CN', 'en'] as const)
  for (const host of ['word', 'excel', 'powerpoint'] as const)
    test(`${language} 320px ${host}: the box shows its whole example, before and after a result`, async ({
      page,
    }) => {
      await useLanguage(page, language);
      await page.setViewportSize({ width: 320, height: 640 });
      await open(page, host, 'demo');
      await useWideFont(page);
      const input = page.getByRole('textbox', { name: /^(输入要求|Your request)$/ });
      // The example's lines, set as the box sets them, against the lines the box shows.
      const cut = () =>
        input.evaluate((element) => {
          const box = element as HTMLTextAreaElement;
          const copy = box.cloneNode() as HTMLTextAreaElement;
          copy.value = box.placeholder;
          copy.rows = 1;
          copy.style.width = `${box.offsetWidth}px`;
          box.after(copy);
          const needed = copy.scrollHeight;
          copy.remove();
          return needed > box.clientHeight + 1 ? box.placeholder : '';
        });
      expect(await cut()).toBe('');
      const [request, result] =
        host === 'word'
          ? ['更简短', /^(草稿|Draft)$/]
          : host === 'excel'
            ? ['加一列合计', /^(回答|Answer)$/]
            : ['标题短一点', /^(回答|Answer)$/];
      await send(page, request as string);
      await expect(page.getByRole('region', { name: result as RegExp })).toBeVisible();
      expect(await cut()).toBe('');
      if (host === 'powerpoint') await pickTool(page, '做一份 PPT|Make a deck');
      else if (host === 'excel') await pickTool(page, '写公式|Formula');
      else await chooseAction(page, /^(自动|Auto)$/);
      expect(await cut()).toBe('');
      // An action with a longer example gets a second line for it.
      if (host === 'word') {
        await chooseAction(page, /^(写报告|Report)$/);
        expect(await cut()).toBe('');
      }
    });

test('a starter partly under the request box takes a slow click', async ({ page }) => {
  const frames = () =>
    page.evaluate(
      () => new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done))),
    );
  await page.setViewportSize({ width: 360, height: 560 });
  await page.goto('/?demo-host=word');
  await openPlus(page, '粘贴文字');
  await page.getByRole('textbox', { name: '参考内容' }).fill('九月收入 1840 万。');
  await frames();
  // Put its end under the box, as a list scrolled part of the way leaves one.
  const starter = page.getByRole('button', { name: '写报告…', exact: true });
  await starter.evaluate((element) => {
    const edge = document.querySelector('.assistant-composer')!.getBoundingClientRect().top;
    window.scrollBy(0, element.getBoundingClientRect().bottom - edge - 18);
  });
  const box = (await page.locator('.assistant-composer').boundingBox())!;
  const { x, y, width, height } = (await starter.boundingBox())!;
  expect(y + height).toBeGreaterThan(box.y + 8);
  // Pressing gives it the focus in most browsers. Were it brought clear of the box at once, it
  // would leave from under a pointer in its lower half.
  expect(box.y - 2 - y).toBeGreaterThan(height / 2);
  await page.mouse.move(x + width / 2, box.y - 2);
  await page.mouse.down();
  await frames();
  await page.mouse.up();
  await expect(page.getByRole('button', { name: '先列提纲' })).toBeVisible();
});
