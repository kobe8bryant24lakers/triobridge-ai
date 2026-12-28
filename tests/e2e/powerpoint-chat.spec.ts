// PowerPoint's conversation: what a change looks like before and after it is made, in both
// modes, languages and themes, in the narrowest pane and in a wide window.
import { expect, test, type Page } from '@playwright/test';
import { lowContrast, send, useLanguage, useTestModel, useWideFont } from './shell-helpers';

type Language = 'zh-CN' | 'en';
const say = (language: Language, zh: string, en: string) => (language === 'en' ? en : zh);
const answer = (page: Page) => page.getByRole('region', { name: /^(回答|Answer)$/ }).last();
const noOverflow = async (page: Page) =>
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
    page.viewportSize()!.width,
  );
/** Whether an element shows whole between the header and the pinned box. */
const inView = (page: Page, name: string | RegExp) =>
  answer(page)
    .getByRole('button', { name })
    .evaluate((element) => {
      const { top, bottom } = element.getBoundingClientRect();
      const header = document.querySelector('.app-header')!.getBoundingClientRect().bottom;
      const box = document.querySelector('.assistant-composer')!.getBoundingClientRect().top;
      return top >= header && bottom <= box + 1;
    });
/** Every word shows: none is wider than the place it has. */
const cutWords = (page: Page) =>
  answer(page).evaluate((root) =>
    [...root.querySelectorAll<HTMLElement>('button, label, summary, p, li, span')]
      .filter(
        (one) =>
          one.scrollWidth > one.clientWidth + 1 && getComputedStyle(one).overflow !== 'visible',
      )
      .map((one) => one.textContent!.slice(0, 40)),
  );

const quarter = {
  title: 'Q3 revenue was the highest',
  layout: 'chart',
  chart: {
    type: 'column',
    unit: '万元',
    categories: ['Q1', 'Q2', 'Q3'],
    series: [{ name: 'Revenue', values: [10, 12, 15] }],
  },
};
const steps = {
  title: 'Three steps to the fourth café',
  layout: 'process',
  steps: [
    { title: 'Lease', detail: 'Sign by May' },
    { title: 'Build', detail: 'Six weeks' },
    { title: 'Open', detail: 'In August' },
  ],
};
const places = {
  title: 'Two places are left to look at',
  layout: 'twoColumn',
  columns: [
    { heading: 'Seen', bullets: ['The old station'] },
    { heading: 'To see', bullets: ['The harbour', 'The market hall'] },
  ],
};

for (const language of ['zh-CN', 'en'] as const)
  for (const theme of ['light', 'dark'] as const)
    test(`Ask first: a list to apply, fit for 320px (${language}, ${theme})`, async ({ page }) => {
      await useLanguage(page, language);
      await page.emulateMedia({ colorScheme: theme });
      await page.setViewportSize({ width: 320, height: 640 });
      await page.goto('/?demo-host=powerpoint');
      await useWideFont(page);
      await send(page, say(language, '标题短一点', 'A shorter title'));
      const apply = say(language, '应用 1 项改动', 'Apply 1 change');
      await expect(answer(page).getByRole('button', { name: apply })).toBeEnabled();
      await expect.poll(() => inView(page, apply)).toBe(true);
      // How it came about is one line above the answer, and opens.
      const thoughts = answer(page).getByRole('button', {
        name: say(language, '思考过程', 'Thought process'),
      });
      await expect(thoughts).toHaveAttribute('aria-expanded', 'false');
      await thoughts.click();
      const steps = answer(page).getByRole('list', {
        name: say(language, '思考过程', 'Thought process'),
      });
      await expect(steps).toContainText(say(language, '读了 3 页', 'Read 3 slides'));
      await expect(steps).toContainText(
        say(language, '第 1 页的标题只说了主题', 'The title of slide 1 names its topic'),
      );
      await noOverflow(page);
      expect(await lowContrast(page)).toEqual([]);
      await thoughts.click();
      await expect.poll(() => inView(page, apply)).toBe(true);
      await noOverflow(page);
      expect(await cutWords(page)).toEqual([]);
      expect(await lowContrast(page)).toEqual([]);
      await answer(page)
        .getByText(say(language, '查看改动', 'Show changes'))
        .click();
      await expect(answer(page).locator('del').first()).toBeVisible();
      await noOverflow(page);
      expect(await lowContrast(page)).toEqual([]);
      await answer(page).getByRole('button', { name: apply }).click();
      const undo = say(language, '撤销', 'Undo');
      await expect(answer(page).getByRole('button', { name: undo })).toBeEnabled();
      expect(await lowContrast(page)).toEqual([]);
      await answer(page).getByRole('button', { name: undo }).click();
      await expect(
        answer(page).getByText(
          say(language, '已撤销，页面和之前一样。', 'Undone. The slides are as they were.'),
        ),
      ).toBeVisible();
      await noOverflow(page);
    });

for (const width of [320, 1280])
  test(`Auto-edit: new slides are shown as they will look (${width}px)`, async ({ page }) => {
    await page.addInitScript(() => localStorage.setItem('triobridge.edit-mode.v1', 'auto'));
    await useTestModel(
      page,
      JSON.stringify({
        say: '补了三页：营收走势、开店步骤和选址。',
        changes: [{ op: 'add', after: 1, as: [quarter, steps, places] }],
      }),
    );
    await page.setViewportSize({ width, height: 760 });
    await page.goto('/?demo-host=powerpoint');
    await send(page, '补上营收（前三季度 10、12、15 万元）和开店计划');
    await expect(answer(page).getByText('第 1 页后新增 3 页')).toBeVisible();
    const pictures = answer(page).locator('.slide-canvas');
    await expect(pictures).toHaveCount(3);
    // Side by side, each big enough to make out, within the answer.
    const [first, second] = [
      (await pictures.nth(0).boundingBox())!,
      (await pictures.nth(1).boundingBox())!,
    ];
    expect(first.width).toBeGreaterThan(110);
    expect(first.width / first.height).toBeCloseTo(16 / 9, 1);
    const room = (await answer(page).boundingBox())!;
    for (const one of [first, second])
      expect(one.x + one.width).toBeLessThanOrEqual(room.x + room.width + 1);
    // The words in them, lists too, look as they do on the slide: nothing around them leaks in.
    const words = await pictures.evaluateAll((all) =>
      all
        .flatMap((picture) => [...picture.querySelectorAll('.slide-canvas-text [data-text]')])
        .map((one) => {
          const [own, slide] = [one, one.closest('.slide-canvas-text')!].map((element) => {
            const { fontSize, color, whiteSpace } = getComputedStyle(element);
            return `${fontSize} ${color} ${whiteSpace}`;
          });
          const word = one.getAttribute('data-text');
          if (!one.getClientRects().length) return `${word}: not shown`;
          return own === slide ? '' : `${word}: ${own}, not ${slide}`;
        }),
    );
    expect(words.length).toBeGreaterThan(0);
    expect(words.filter(Boolean)).toEqual([]);
    // One of them at a time can be looked at closely.
    const look = answer(page).getByRole('button', { name: /^第 1 页：/ });
    await look.click();
    await expect(look).toHaveAttribute('aria-expanded', 'true');
    expect((await pictures.nth(0).boundingBox())!.width).toBeGreaterThan(room.width - 40);
    await noOverflow(page);
    await look.click();
    await expect(answer(page).getByRole('button', { name: '撤销' })).toBeEnabled();
    await noOverflow(page);
    await expect(page.locator('.demo-document')).toContainText('第 1 页后插入 3 页');
  });

for (const language of ['zh-CN', 'en'] as const)
  test(`a yes in words applies what waits, and a no lets it go (${language})`, async ({ page }) => {
    await useLanguage(page, language);
    await page.setViewportSize({ width: 320, height: 640 });
    await page.goto('/?demo-host=powerpoint');
    await useWideFont(page);
    const box = page.getByRole('textbox', { name: say(language, '输入要求', 'Your request') });
    const hint = say(
      language,
      '回复“好”就应用，也可以说要改哪里',
      'Reply “yes” to apply, or say what to change',
    );
    await send(page, say(language, '标题短一点', 'A shorter title'));
    await expect(box).toHaveAttribute('placeholder', hint);
    // The hint shows whole in the empty box.
    await expect
      .poll(() => box.evaluate((one) => one.scrollHeight - one.clientHeight))
      .toBeLessThanOrEqual(1);
    await send(page, say(language, '好的，就这样改', 'Yes, go ahead'));
    const undo = answer(page).getByRole('button', { name: say(language, '撤销', 'Undo') });
    await expect(undo).toBeEnabled();
    await expect(page.getByRole('region', { name: /^(回答|Answer)$/ })).toHaveCount(1);
    await expect(page.getByText(say(language, '好的，就这样改', 'Yes, go ahead'))).toBeVisible();
    await expect(box).not.toHaveAttribute('placeholder', hint);
    await noOverflow(page);

    // The demo's change is always the same one, so there has to be something to change again.
    await undo.click();
    await expect(answer(page)).toContainText(say(language, '已撤销', 'Undone'));
    await send(page, say(language, '再短一点', 'Even shorter'));
    await expect(box).toHaveAttribute('placeholder', hint);
    await send(page, say(language, '不用了', 'No, thanks'));
    await expect(
      answer(page).getByText(say(language, '没有应用这些改动。', 'Not applied.')),
    ).toBeVisible();
    await noOverflow(page);
    expect(await lowContrast(page)).toEqual([]);
  });

test('says what it is doing, and can be stopped', async ({ page }) => {
  await useTestModel(page, 'unused');
  await page.unroute('https://example.test/v1/chat/completions');
  await page.route('https://example.test/v1/chat/completions', () => {});
  await page.setViewportSize({ width: 360, height: 640 });
  await page.goto('/?demo-host=powerpoint');
  await send(page, '每页标题都短一点');
  await expect(answer(page).getByRole('status')).toContainText('正在思考怎么做');
  await page.getByRole('button', { name: '停止', exact: true }).click();
  await expect(answer(page).getByText(/已停止/)).toBeVisible();
  await expect(answer(page).getByRole('button', { name: '重试' })).toBeEnabled();
});

test('the conversation goes on under itself, the latest answer in view', async ({ page }) => {
  await page.setViewportSize({ width: 360, height: 640 });
  await page.goto('/?demo-host=powerpoint');
  for (const words of ['标题短一点', '为什么这样改？', '再改一次', '这份讲什么？']) {
    await send(page, words);
    await expect(answer(page)).toHaveAttribute('aria-busy', 'false');
    await expect(answer(page)).toContainText('未调用模型');
  }
  await expect(page.getByRole('region', { name: '回答' })).toHaveCount(4);
  const [top, header] = await answer(page).evaluate((element) => [
    element.getBoundingClientRect().top,
    document.querySelector('.app-header')!.getBoundingClientRect().bottom,
  ]);
  expect(top).toBeGreaterThanOrEqual(header - 1);
  expect(top).toBeLessThan(560);
});
