// Navigation helpers for end-to-end tests. From 960px the header is a top bar with page
// buttons; below it, pages and apps sit in a menu.
import { expect, type Page } from '@playwright/test';

export const isWide = (page: Page) => (page.viewportSize()?.width ?? 1280) >= 960;

export async function openOverflow(page: Page): Promise<void> {
  await page.getByRole('button', { name: /^(更多选项|More options)$/ }).click();
}

/** Opens a page by its full name (模型设置, 使用指南). */
export async function openPage(page: Page, name: string): Promise<void> {
  if (isWide(page)) {
    await page.getByRole('button', { name, exact: true }).click();
    return;
  }
  await openOverflow(page);
  await page.getByRole('menuitem', { name, exact: true }).click();
}

/** Switches the browser demo to Word, Excel or PowerPoint. */
export async function chooseApp(page: Page, name: string): Promise<void> {
  if (isWide(page)) {
    await page.getByRole('button', { name, exact: true }).click();
    return;
  }
  await openOverflow(page);
  await page.getByRole('menuitemradio', { name, exact: true }).click();
}

/** Opens the box's "+" menu and chooses one of its items, such as 粘贴文字. */
export async function openPlus(page: Page, name: string): Promise<void> {
  await page.getByRole('button', { name: /^(添加内容|Add content)$/ }).click();
  await page.getByRole('menuitem', { name, exact: true }).click();
}

/** Draws the interface in Verdana: as wide as Linux's DejaVu Sans, so a fit holds on CI too. */
export const useWideFont = (page: Page) =>
  page.addStyleTag({
    content: '* { font-family: Verdana, "DejaVu Sans", sans-serif !important; }',
  });

/**
 * PowerPoint: opens More tools from the box's "+" menu, unless it is open already, and shows
 * one of its pages: 页面工具, 工作副本 or 图表工具.
 */
export async function openMoreTools(page: Page, name: string): Promise<void> {
  const tools = page.getByRole('region', { name: /^(更多工具|More tools)$/ });
  if (!(await tools.isVisible())) {
    await page.getByRole('button', { name: /^(添加内容|Add content)$/ }).click();
    await page.getByRole('menuitem', { name: /^(更多工具…|More tools…)$/ }).click();
  }
  await tools.getByRole('radio', { name, exact: true }).click();
}

/** PowerPoint: expects More tools to show the given page. */
export async function expectMoreTools(page: Page, name: string): Promise<void> {
  await expect(
    page
      .getByRole('region', { name: /^(更多工具|More tools)$/ })
      .getByRole('radio', { name, exact: true }),
  ).toHaveAttribute('aria-checked', 'true');
}

/** Sets the interface language before the page loads. */
export async function useLanguage(page: Page, language: 'zh-CN' | 'en'): Promise<void> {
  await page.addInitScript(
    (value) => localStorage.setItem('triobridge.ui-language.v1', value),
    language,
  );
}

/** Saves one local model profile whose chat completions always return `answer`. */
export async function useTestModel(
  page: Page,
  answer: string,
  name = '合成测试模型',
  model = 'test',
): Promise<void> {
  await page.addInitScript(
    (profiles) => localStorage.setItem('triobridge.profiles.v1', profiles),
    JSON.stringify({
      version: 1,
      activeId: 'test',
      profiles: [
        {
          id: 'test',
          name,
          baseUrl: 'https://example.test/v1',
          model,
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

const requestBox = (page: Page) => page.getByRole('textbox', { name: /^(输入要求|Your request)$/ });

/** Types a request in Word or Excel's box and sends it with Enter. */
export async function send(page: Page, text: string): Promise<void> {
  await requestBox(page).fill(text);
  await requestBox(page).press('Enter');
}

/** Clicks one of Word or Excel's starters, such as 改写润色 or 写报告…. */
export async function startWith(page: Page, label: string): Promise<void> {
  await page.getByRole('button', { name: label, exact: true }).click();
}

/** Chooses what the next Send runs from the box's action menu: 自动, 修改结果 or a task. */
export async function chooseAction(page: Page, label: string | RegExp): Promise<void> {
  await page.getByRole('button', { name: /^(操作：|Action: )/ }).click();
  await page.getByRole('menuitemradio', { name: label, exact: true }).click();
}

const buildFromPlan = /^(按规划生成整套 PPT|Build deck from plan)$/;

/** PowerPoint: sends a deck request from the box and waits for its plan card. */
export async function planDeck(page: Page, words: string) {
  await chooseAction(page, /^(做一份 PPT|Make a deck)$/);
  await send(page, words);
  const plan = page.getByRole('region', { name: /^(页面规划|Slide plan)$/ });
  await expect(plan.getByRole('button', { name: buildFromPlan })).toBeEnabled();
  return plan;
}

/** PowerPoint: plans and builds a deck from the box, and returns the deck's card. */
export async function buildDeck(page: Page, words: string) {
  const plan = await planDeck(page, words);
  await plan.getByRole('button', { name: buildFromPlan }).click();
  const deck = page.getByRole('region', { name: /^(演示稿|Deck)$/ });
  await expect(deck.getByRole('combobox', { name: /^(预览页面|Preview slide)$/ })).toBeVisible();
  return deck;
}
