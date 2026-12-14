import { render, screen } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import { IconButton } from '../src/ui/Button';
import { MenuButton, type MenuEntry } from '../src/ui/MenuButton';
import { MessageBar } from '../src/ui/MessageBar';
import { Segmented } from '../src/ui/Segmented';
import { Tabs } from '../src/ui/Tabs';

function radios(onSelect = vi.fn()): MenuEntry[] {
  return [
    { kind: 'radio', id: 'a', label: 'Alpha', checked: false, onSelect: () => onSelect('a') },
    { kind: 'radio', id: 'b', label: 'Beta', checked: true, onSelect: () => onSelect('b') },
    { kind: 'radio', id: 'c', label: 'Gamma', checked: false, onSelect: () => onSelect('c') },
  ];
}

function renderMenu(entries: MenuEntry[], props: { disabled?: boolean } = {}) {
  return render(
    <>
      <MenuButton label="Choose" accessibleLabel="Choose a letter" entries={entries} {...props} />
      <button type="button">Elsewhere</button>
    </>,
  );
}
const trigger = () => screen.getByRole('button', { name: 'Choose a letter' });

describe('MenuButton', () => {
  it('opens on Enter and focuses the checked radio', async () => {
    const user = userEvent.setup();
    renderMenu(radios());
    expect(trigger()).toHaveAttribute('aria-haspopup', 'menu');
    expect(trigger()).toHaveAttribute('aria-expanded', 'false');
    trigger().focus();
    await user.keyboard('{Enter}');
    expect(trigger()).toHaveAttribute('aria-expanded', 'true');
    const menu = screen.getByRole('menu', { name: 'Choose a letter' });
    expect(trigger()).toHaveAttribute('aria-controls', menu.id);
    expect(screen.getByRole('menuitemradio', { name: 'Beta' })).toHaveFocus();
    expect(screen.getByRole('menuitemradio', { name: 'Beta' })).toHaveAttribute(
      'aria-checked',
      'true',
    );
  });

  it('moves with arrows, wraps, and supports Home and End', async () => {
    const user = userEvent.setup();
    renderMenu([
      { kind: 'item', id: 'one', label: 'One', onSelect: vi.fn() },
      { kind: 'separator', id: 'sep' },
      { kind: 'item', id: 'two', label: 'Two', disabled: true, onSelect: vi.fn() },
      { kind: 'item', id: 'three', label: 'Three', onSelect: vi.fn() },
    ]);
    trigger().focus();
    await user.keyboard('{ArrowDown}');
    const item = (name: string) => screen.getByRole('menuitem', { name });
    expect(item('One')).toHaveFocus();
    await user.keyboard('{ArrowDown}');
    expect(item('Three')).toHaveFocus();
    await user.keyboard('{ArrowDown}');
    expect(item('One')).toHaveFocus();
    await user.keyboard('{ArrowUp}');
    expect(item('Three')).toHaveFocus();
    await user.keyboard('{Home}');
    expect(item('One')).toHaveFocus();
    await user.keyboard('{End}');
    expect(item('Three')).toHaveFocus();
  });

  it('selects with Enter, closes and returns focus to the trigger', async () => {
    const user = userEvent.setup();
    const onSelect = vi.fn();
    renderMenu(radios(onSelect));
    await user.click(trigger());
    await user.keyboard('{ArrowDown}{Enter}');
    expect(onSelect).toHaveBeenCalledOnce();
    expect(onSelect).toHaveBeenCalledWith('c');
    expect(screen.queryByRole('menu')).not.toBeInTheDocument();
    expect(trigger()).toHaveFocus();
  });

  it('closes on Escape and returns focus', async () => {
    const user = userEvent.setup();
    renderMenu(radios());
    await user.click(trigger());
    await user.keyboard('{Escape}');
    expect(screen.queryByRole('menu')).not.toBeInTheDocument();
    expect(trigger()).toHaveAttribute('aria-expanded', 'false');
    expect(trigger()).toHaveFocus();
  });

  it('closes on Tab and on a pointer down outside', async () => {
    const user = userEvent.setup();
    renderMenu(radios());
    await user.click(trigger());
    await user.keyboard('{Tab}');
    expect(screen.queryByRole('menu')).not.toBeInTheDocument();
    await user.click(trigger());
    expect(screen.getByRole('menu')).toBeInTheDocument();
    await user.click(screen.getByRole('button', { name: 'Elsewhere' }));
    expect(screen.queryByRole('menu')).not.toBeInTheDocument();
  });

  it('ignores disabled items', async () => {
    const user = userEvent.setup();
    const onSelect = vi.fn();
    renderMenu([
      { kind: 'item', id: 'off', label: 'Off', disabled: true, onSelect },
      { kind: 'item', id: 'on', label: 'On', onSelect: vi.fn() },
    ]);
    await user.click(trigger());
    const off = screen.getByRole('menuitem', { name: 'Off' });
    expect(off).toHaveAttribute('aria-disabled', 'true');
    await user.click(off);
    expect(onSelect).not.toHaveBeenCalled();
  });

  it('renders a checkbox entry with its description', async () => {
    const user = userEvent.setup();
    const onSelect = vi.fn();
    renderMenu([
      { kind: 'item', id: 'one', label: 'One', onSelect: vi.fn() },
      {
        kind: 'checkbox',
        id: 'pro',
        label: 'Pro',
        checked: true,
        description: 'Slower, and uses more tokens.',
        onSelect,
      },
    ]);
    trigger().focus();
    await user.keyboard('{Enter}');
    // A checked checkbox is a setting, not the current choice: the menu opens on its first item.
    expect(screen.getByRole('menuitem', { name: 'One' })).toHaveFocus();
    const pro = screen.getByRole('menuitemcheckbox', { name: 'Pro' });
    expect(pro).toHaveAttribute('aria-checked', 'true');
    expect(pro).toHaveAccessibleDescription('Slower, and uses more tokens.');
    await user.click(pro);
    expect(onSelect).toHaveBeenCalledOnce();
    expect(screen.queryByRole('menu')).not.toBeInTheDocument();
  });

  it('does not open while disabled', async () => {
    const user = userEvent.setup();
    renderMenu(radios(), { disabled: true });
    expect(trigger()).toBeDisabled();
    await user.click(trigger());
    expect(screen.queryByRole('menu')).not.toBeInTheDocument();
  });
});

describe('Tabs', () => {
  it('move focus with arrows and activate on Enter', async () => {
    const user = userEvent.setup();
    const onSelect = vi.fn();
    render(
      <Tabs
        label="Tasks"
        idPrefix="t"
        items={[
          { id: 'a', label: 'Alpha' },
          { id: 'b', label: 'Beta' },
          { id: 'c', label: 'Gamma' },
        ]}
        selected="a"
        onSelect={onSelect}
      />,
    );
    const tab = (name: string) => screen.getByRole('tab', { name });
    expect(screen.getByRole('tablist', { name: 'Tasks' })).toBeInTheDocument();
    expect(tab('Alpha')).toHaveAttribute('aria-selected', 'true');
    expect(tab('Alpha')).toHaveAttribute('tabindex', '0');
    expect(tab('Beta')).toHaveAttribute('tabindex', '-1');
    tab('Alpha').focus();
    await user.keyboard('{ArrowRight}');
    expect(tab('Beta')).toHaveFocus();
    expect(onSelect).not.toHaveBeenCalled();
    await user.keyboard('{Enter}');
    expect(onSelect).toHaveBeenCalledWith('b');
    await user.keyboard('{ArrowLeft}{ArrowLeft}');
    expect(tab('Gamma')).toHaveFocus();
  });
});

describe('Segmented', () => {
  it('selects with arrows', async () => {
    const user = userEvent.setup();
    const onSelect = vi.fn();
    render(
      <Segmented
        label="Text task"
        items={[
          { id: 'a', label: 'Alpha' },
          { id: 'b', label: 'Beta' },
        ]}
        selected="a"
        onSelect={onSelect}
      />,
    );
    const radio = (name: string) => screen.getByRole('radio', { name });
    expect(screen.getByRole('radiogroup', { name: 'Text task' })).toBeInTheDocument();
    expect(radio('Alpha')).toHaveAttribute('aria-checked', 'true');
    expect(radio('Alpha')).toHaveAttribute('tabindex', '0');
    expect(radio('Beta')).toHaveAttribute('tabindex', '-1');
    radio('Alpha').focus();
    await user.keyboard('{ArrowRight}');
    expect(onSelect).toHaveBeenCalledWith('b');
    expect(radio('Beta')).toHaveFocus();
  });
});

describe('MessageBar', () => {
  it('uses alert for errors and status otherwise', async () => {
    const user = userEvent.setup();
    const onDismiss = vi.fn();
    const { rerender } = render(<MessageBar intent="error">Failed</MessageBar>);
    expect(screen.getByRole('alert')).toHaveTextContent('Failed');
    rerender(
      <MessageBar intent="warning" onDismiss={onDismiss}>
        Careful
      </MessageBar>,
    );
    expect(screen.queryByRole('alert')).not.toBeInTheDocument();
    expect(screen.getByRole('status')).toHaveTextContent('Careful');
    await user.click(screen.getByRole('button', { name: '关闭' }));
    expect(onDismiss).toHaveBeenCalledOnce();
  });
});

describe('IconButton', () => {
  it('is named by its label', () => {
    render(<IconButton label="Open settings" icon={<span />} />);
    const button = screen.getByRole('button', { name: 'Open settings' });
    expect(button).toHaveAttribute('title', 'Open settings');
    expect(button).toHaveAttribute('type', 'button');
  });
});
