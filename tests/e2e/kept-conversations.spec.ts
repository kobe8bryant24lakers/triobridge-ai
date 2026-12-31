// Conversations that are kept: what a pane shows when its file is opened again, the page that lists
// them, and saved requests, in the narrowest pane and a wide window. The pane is that of an
// installed copy (fixtures/kept-in-page.ts).
import { expect, test, type Page } from '@playwright/test';
import {
  isWide,
  lowContrast,
  openPage,
  openPlus,
  requestBox,
  send,
  useLanguage,
  useTestModel,
  useWideFont,
} from './shell-helpers';

type Language = 'zh-CN' | 'en';
const say = (language: Language, zh: string, en: string) => (language === 'en' ? en : zh);
const beside = (file: string) =>
  `/tests/e2e/fixtures/office-pane.html?host=word&file=${encodeURIComponent(file)}`;
const LEASE = beside('Lease.docx');
const answers = (page: Page) => page.getByRole('region', { name: /^(回答|Answer)$/ });
const noOverflow = async (page: Page) =>
  expect(await page.evaluate(() => document.documentElement.scrollWidth)).toBeLessThanOrEqual(
    page.viewportSize()!.width,
  );
const summary = (language: Language) => ({
  think: say(language, '缺一段摘要。', 'There is no summary yet.'),
  say: say(language, '我加了摘要。', 'I added a summary.'),
  changes: [
    {
      ...{ op: 'insert', after: 1 },
      text: say(language, '团队在三个方面取得了进展。', 'The team made progress in three areas.'),
    },
  ],
});
/** A pane beside a file, in which every request adds a summary at once. */
async function openPane(page: Page, language: Language, width = 320) {
  await useLanguage(page, language);
  await useTestModel(page, JSON.stringify(summary(language)));
  await page.addInitScript(() => localStorage.setItem('triobridge.edit-mode.v1', 'auto'));
  await page.setViewportSize({ width, height: 640 });
  await page.goto(LEASE);
}
async function ask(page: Page, words: string) {
  const count = await answers(page).count();
  await send(page, words);
  await expect(answers(page)).toHaveCount(count + 1);
  await expect(answers(page).last()).toHaveAttribute('aria-busy', 'false');
}
const history = (page: Page, language: Language) =>
  openPage(page, say(language, '历史对话', 'Conversation history'));
const setTheme = (page: Page, theme: string) =>
  page.evaluate((value) => (document.documentElement.dataset.theme = value), theme);

for (const language of ['zh-CN', 'en'] as const)
  for (const theme of ['light', 'dark'] as const)
    test(`it is there again, and its page fits 320px (${language}, ${theme})`, async ({ page }) => {
      await openPane(page, language);
      const first = say(language, '在标题下面加一段摘要', 'Add a summary below the title');
      await ask(page, first);
      const news = page.getByText(
        say(language, '对话会保留在这台电脑上', 'Conversations are kept on this computer now'),
      );
      await expect(news).toBeVisible();
      await ask(page, say(language, '再加一段', 'Add another one'));
      await page.reload();
      await useWideFont(page);
      await setTheme(page, theme);
      await expect(answers(page)).toHaveCount(2);
      // Its end is in view above the box, with what is different from here on.
      const end = page.getByText(
        say(
          language,
          '以前的改动不能再在这里撤销。',
          'Changes from before can’t be undone here any more.',
        ),
      );
      await expect(end).toBeInViewport();
      const [below, box] = [await end.boundingBox(), await requestBox(page).boundingBox()];
      expect(below!.y + below!.height).toBeLessThanOrEqual(box!.y);
      await noOverflow(page);
      expect(await lowContrast(page)).toEqual([]);

      await page
        .getByRole('button', { name: say(language, '存为常用要求', 'Save this request') })
        .first()
        .click();
      await history(page, language);
      const row = page.getByRole('button', { name: new RegExp(`^${first}`) });
      await expect(row).toContainText(say(language, '正在进行', 'Open now'));
      expect((await row.boundingBox())!.height).toBeGreaterThanOrEqual(44);
      await noOverflow(page);
      expect(await lowContrast(page)).toEqual([]);
      await page
        .getByRole('button', { name: say(language, `修改“${first}”`, `Change “${first}”`) })
        .click();
      await expect(page.getByLabel(say(language, '名称', 'Name'))).toBeFocused();
      await noOverflow(page);
      expect(await lowContrast(page)).toEqual([]);
    });

test('another file begins with starters, and the list brings the other one back', async ({
  page,
}) => {
  await openPane(page, 'en', 400);
  await ask(page, 'Add a summary');
  await page.goto(beside('Letter.docx'));
  await expect(page.getByText('What should happen in this document?')).toBeVisible();
  await history(page, 'en');
  await expect(page.getByRole('region', { name: 'Other files' })).toContainText('Lease.docx');
  await page.getByRole('button', { name: /^Add a summary/ }).click();
  await expect(answers(page)).toHaveCount(1);
  await expect(page.getByText(/^Earlier · .+ · Lease\.docx$/)).toBeInViewport();
  await expect(page.getByText(/What you send now is about the file that is open/)).toBeVisible();
  await expect(page.locator('#page-title-work')).toBeFocused();
});

test('a conversation is deleted only when that is confirmed', async ({ page }) => {
  await openPane(page, 'en', 400);
  await ask(page, 'Add a summary');
  await history(page, 'en');
  const remove = page.getByRole('button', { name: 'Delete “Add a summary”' });
  await remove.click();
  const dialog = page.getByRole('dialog', { name: 'Delete this conversation?' });
  // Enter and Escape both leave it.
  await expect(dialog.getByRole('button', { name: 'Keep' })).toBeFocused();
  await page.keyboard.press('Escape');
  await expect(dialog).toBeHidden();
  await expect(remove).toBeFocused();
  await remove.click();
  await dialog.getByRole('button', { name: 'Delete' }).click();
  await expect(page.getByText(/^No conversations yet/)).toBeVisible();
  await expect(page.locator('#page-title-history')).toBeFocused();
  await page.reload();
  await expect(page.getByText('What should happen in this document?')).toBeVisible();
});

test('a saved request with a blank waits in the box, from the starters and from “+”', async ({
  page,
}) => {
  await openPane(page, 'en', 360);
  await ask(page, 'Sum up the document in … points');
  await page.getByRole('button', { name: 'Save this request' }).click();
  await expect(page.getByRole('button', { name: 'Saved. Remove it' })).toBeVisible();
  await page.getByRole('button', { name: 'New conversation' }).click();
  await page.getByRole('button', { name: 'Sum up the document in … points' }).click();
  await expect(requestBox(page)).toBeFocused();
  await page.keyboard.type('three');
  await expect(requestBox(page)).toHaveValue('Sum up the document in three points');
  await requestBox(page).fill('');
  await openPlus(page, 'Sum up the document in … points');
  await expect(requestBox(page)).toBeFocused();
  await page.keyboard.type('five');
  await expect(requestBox(page)).toHaveValue('Sum up the document in five points');
});

for (const language of ['zh-CN', 'en'] as const)
  test(`the top bar of a window has room for the page (${language})`, async ({ page }) => {
    await openPane(page, language, 960);
    await useWideFont(page);
    expect(isWide(page)).toBe(true);
    await ask(page, say(language, '加一段摘要', 'Add a summary'));
    await noOverflow(page);
    await history(page, language);
    await expect(page.getByRole('heading', { level: 1 })).toHaveText(
      say(language, '历史对话', 'Conversation history'),
    );
    await noOverflow(page);
  });
