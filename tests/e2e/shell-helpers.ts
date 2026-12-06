// Navigation helpers for end-to-end tests. From 960px the header is a top bar with tabs
// and page buttons; below it, tasks, pages and apps sit in menus.
import { expect, type Page } from '@playwright/test';

export const isWide = (page: Page) => (page.viewportSize()?.width ?? 1280) >= 960;

export async function openOverflow(page: Page): Promise<void> {
  await page.getByRole('button', { name: /^(更多选项|More options)$/ }).click();
}

/** Opens a page by its full name (对话模式, 模型设置, 使用指南). */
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

const taskTrigger = (page: Page) => page.getByRole('button', { name: /^(任务：|Task: )/ });

/** Chooses a task, or one of PowerPoint's workflows. */
export async function chooseTask(page: Page, name: string): Promise<void> {
  if (isWide(page)) {
    await page.getByRole('tab', { name, exact: true }).click();
    return;
  }
  await taskTrigger(page).click();
  await page.getByRole('menuitemradio', { name, exact: true }).click();
}

/** Expects the given task or workflow to be the current one. */
export async function expectTask(page: Page, name: string): Promise<void> {
  if (isWide(page))
    await expect(page.getByRole('tab', { name, exact: true })).toHaveAttribute(
      'aria-selected',
      'true',
    );
  else await expect(taskTrigger(page)).toHaveAccessibleName(new RegExp(`(：|: )${name}$`));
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
