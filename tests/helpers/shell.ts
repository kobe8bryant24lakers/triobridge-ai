// Shell helpers for unit tests. jsdom has no matchMedia, so tests see the narrow pane:
// pages, apps and the language live in the overflow menu.
import { screen } from '@testing-library/react';

type Clicker = { click: (element: Element) => Promise<void> };

export async function openOverflow(user: Clicker): Promise<void> {
  await user.click(screen.getByRole('button', { name: /^(更多选项|More options)$/ }));
}

/** Opens a page by its full name, such as 对话模式 or 模型设置. */
export async function openPage(user: Clicker, name: string): Promise<void> {
  await openOverflow(user);
  await user.click(screen.getByRole('menuitem', { name }));
}

export async function toggleLanguage(user: Clicker): Promise<void> {
  await openOverflow(user);
  await user.click(screen.getByRole('menuitem', { name: /Switch interface language/ }));
}
