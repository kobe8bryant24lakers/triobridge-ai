// Shell helpers for unit tests. jsdom has no matchMedia, so tests see the narrow pane:
// pages, apps and the language live in the overflow menu.
import { fireEvent, screen } from '@testing-library/react';

type Clicker = { click: (element: Element) => Promise<void> };

export async function openOverflow(user: Clicker): Promise<void> {
  await user.click(screen.getByRole('button', { name: /^(更多选项|More options)$/ }));
}

/** Opens a page by its full name, such as 模型设置 or 使用指南. */
export async function openPage(user: Clicker, name: string): Promise<void> {
  await openOverflow(user);
  await user.click(screen.getByRole('menuitem', { name }));
}

export async function toggleLanguage(user: Clicker): Promise<void> {
  await openOverflow(user);
  await user.click(screen.getByRole('menuitem', { name: /Switch interface language/ }));
}

/** Chooses a model from the header's model menu by its full label, such as "b · b". */
export async function chooseModel(user: Clicker, name: string | RegExp): Promise<void> {
  await user.click(screen.getByRole('button', { name: /^(当前模型：|Current model: )/ }));
  await user.click(screen.getByRole('menuitemradio', { name }));
}

/** Settings: chooses a model service from the list, such as DeepSeek or 其他兼容服务. */
export async function chooseService(user: Clicker, name: string): Promise<void> {
  await user.click(screen.getByRole('radio', { name }));
}

/** Settings: opens 高级设置, where the name, the timeout and 仅保存配置 are. */
export async function openAdvanced(user: Clicker): Promise<void> {
  const toggle = screen.getByRole('button', { name: /^(高级设置|Advanced settings)$/ });
  if (toggle.getAttribute('aria-expanded') !== 'true') await user.click(toggle);
}

/** PowerPoint: chooses a tool from "+", such as 做一份 PPT, for the next request. */
export function pickTool(name: string): void {
  fireEvent.click(screen.getByRole('button', { name: /^(添加内容|Add content)$/ }));
  fireEvent.click(screen.getByRole('menuitem', { name: new RegExp(`^${name}…?$`) }));
}
