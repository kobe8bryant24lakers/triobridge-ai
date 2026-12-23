import { createRef, useState } from 'react';
import { render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { Filmstrip } from '../src/components/presentation/Filmstrip';
import { InsertBar } from '../src/components/presentation/InsertBar';
import { SlideInspector } from '../src/components/presentation/SlideInspector';
import { ToolPanel } from '../src/components/presentation/ToolPanel';

afterEach(() => vi.unstubAllGlobals());

function ToolHarness() {
  const [open, setOpen] = useState(false);
  return (
    <ToolPanel id="tool-template" label="模板" open={open} onToggle={setOpen}>
      <button type="button">使用模板文件…</button>
    </ToolPanel>
  );
}

describe('ToolPanel', () => {
  it('toggles its panel and names it', async () => {
    render(<ToolHarness />);
    const toggle = screen.getByRole('button', { name: '模板' });
    expect(toggle).toHaveAttribute('aria-expanded', 'false');
    expect(screen.queryByRole('region', { name: '模板' })).not.toBeInTheDocument();
    await userEvent.click(toggle);
    expect(toggle).toHaveAttribute('aria-expanded', 'true');
    expect(toggle).toHaveAttribute('aria-controls', 'tool-template');
    expect(screen.getByRole('region', { name: '模板' })).toHaveAttribute('id', 'tool-template');
  });

  it('closes on Escape and returns focus', async () => {
    render(<ToolHarness />);
    const toggle = screen.getByRole('button', { name: '模板' });
    await userEvent.click(toggle);
    screen.getByRole('button', { name: '使用模板文件…' }).focus();
    await userEvent.keyboard('{Escape}');
    expect(screen.queryByRole('region', { name: '模板' })).not.toBeInTheDocument();
    expect(toggle).toHaveFocus();
  });

  it('closes on Escape while its toggle has focus', async () => {
    render(<ToolHarness />);
    const toggle = screen.getByRole('button', { name: '模板' });
    toggle.focus();
    await userEvent.keyboard('{Enter}');
    expect(screen.getByRole('region', { name: '模板' })).toBeInTheDocument();
    await userEvent.keyboard('{Escape}');
    expect(screen.queryByRole('region', { name: '模板' })).not.toBeInTheDocument();
    expect(toggle).toHaveFocus();
  });
});

describe('Filmstrip', () => {
  it('marks the current slide and moves with the arrow keys', async () => {
    const onSelect = vi.fn();
    render(
      <Filmstrip
        count={3}
        current={0}
        onSelect={onSelect}
        disabled={false}
        label="幻灯片缩略图"
        itemLabel={(index) => `第 ${index + 1} 页：标题`}
        renderThumbnail={(index) => <span>{index}</span>}
      />,
    );
    const buttons = within(screen.getByRole('list', { name: '幻灯片缩略图' })).getAllByRole(
      'button',
    );
    expect(buttons).toHaveLength(3);
    expect(buttons[0]).toHaveAttribute('aria-current', 'true');
    expect(buttons[0]).toHaveAccessibleName('第 1 页：标题');
    // One Tab stop: the slide shown.
    expect(buttons.map((button) => button.tabIndex)).toEqual([0, -1, -1]);
    buttons[0].focus();
    await userEvent.keyboard('{ArrowRight}');
    expect(onSelect).toHaveBeenLastCalledWith(1);
    expect(buttons[1]).toHaveFocus();
    await userEvent.keyboard('{End}');
    expect(onSelect).toHaveBeenLastCalledWith(2);
    expect(buttons[2]).toHaveFocus();
    await userEvent.keyboard('{Home}');
    expect(onSelect).toHaveBeenLastCalledWith(0);
    await userEvent.keyboard('{ArrowLeft}');
    expect(onSelect).toHaveBeenLastCalledWith(0);
  });
});

describe('InsertBar', () => {
  it('is a named group with the split toggle', async () => {
    const toggleRef = createRef<HTMLButtonElement>();
    render(
      <InsertBar
        label="使用这份草稿"
        note="插入时以 PowerPoint 中选中的页为准，之后的页面顺延。"
        secondary={{ label: '下载完整 PPT', icon: <span />, onClick: vi.fn(), disabled: false }}
        primary={{ label: '插入到选中页后', onClick: vi.fn(), disabled: false }}
        alternatives={[{ kind: 'item', id: 'end', label: '插入当前演示稿末尾', onSelect: vi.fn() }]}
        menuLabel="更多使用方式"
        toggleRef={toggleRef}
      />,
    );
    const group = screen.getByRole('group', { name: '使用这份草稿' });
    expect(within(group).getByRole('button', { name: '下载完整 PPT' })).toBeInTheDocument();
    expect(within(group).getByRole('button', { name: '插入到选中页后' })).toBeInTheDocument();
    expect(within(group).getByText(/插入时以 PowerPoint 中选中的页为准/)).toBeInTheDocument();
    const toggle = within(group).getByRole('button', { name: '更多使用方式' });
    expect(toggleRef.current).toBe(toggle);
    await userEvent.click(toggle);
    expect(screen.getByRole('menuitem', { name: '插入当前演示稿末尾' })).toBeInTheDocument();
  });
});

describe('SlideInspector', () => {
  it('is a disclosure in the pane, kept open or closed by its owner', async () => {
    const onOpen = vi.fn();
    const inspector = (open: boolean) => (
      <SlideInspector title="修改第 1 页" note="标题、备注" open={open} onOpen={onOpen}>
        <button type="button">移除此页</button>
      </SlideInspector>
    );
    const { container, rerender } = render(inspector(false));
    const details = container.querySelector('details')!;
    expect(details).not.toHaveAttribute('open');
    expect(screen.getByRole('heading', { name: '修改第 1 页' })).toBeInTheDocument();
    expect(screen.getByText('标题、备注')).toBeInTheDocument();
    await userEvent.click(container.querySelector('summary')!);
    await waitFor(() => expect(onOpen).toHaveBeenLastCalledWith(true));
    rerender(inspector(true));
    expect(details).toHaveAttribute('open');
    expect(screen.getByRole('button', { name: '移除此页' })).toBeInTheDocument();
  });

  it('is a section on desktop', () => {
    vi.stubGlobal('matchMedia', (media: string) => ({
      media,
      matches: true,
      addEventListener: () => {},
      removeEventListener: () => {},
    }));
    render(
      <SlideInspector title="修改第 1 页" open={false} onOpen={vi.fn()}>
        <button type="button">移除此页</button>
      </SlideInspector>,
    );
    const region = screen.getByRole('region', { name: '修改第 1 页' });
    expect(within(region).getByRole('button', { name: '移除此页' })).toBeInTheDocument();
    expect(region.tagName).toBe('SECTION');
  });
});
