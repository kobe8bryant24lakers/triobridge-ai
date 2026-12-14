import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import type { PresentationMode } from '../src/components/PresentationWorkspace';
import { createDemoBridge } from '../src/office/demo';
import { Workspace } from './helpers/workspace';

const bridge = createDemoBridge('powerpoint', vi.fn());
function props(mode: PresentationMode, demoModel = true) {
  return {
    bridge,
    demoModel,
    sharedUnavailable: false,
    mode,
    onBusyChange: vi.fn(),
  };
}
const file = (name: string) => new File([`# ${name}\n\n内容`], name, { type: 'text/markdown' });
const sources = () => screen.getByRole('region', { name: '素材上下文' });

describe('the PowerPoint workspace', () => {
  it('shows notices as message bars', async () => {
    render(<Workspace {...props('chart', false)} />);
    fireEvent.change(screen.getByLabelText('含表头的数据'), {
      target: { value: 'Month,Sales\nJan,120\nFeb,150' },
    });
    await userEvent.click(screen.getByRole('button', { name: '让模型推荐图表' }));
    const alert = await screen.findByRole('alert');
    expect(alert).toHaveTextContent('请先在模型设置中连接模型');
    await userEvent.click(within(alert).getByRole('button', { name: '关闭' }));
    expect(screen.queryByRole('alert')).not.toBeInTheDocument();
  });

  it('keeps the parsed files across workflows', async () => {
    const { rerender } = render(<Workspace {...props('chart')} />);
    await userEvent.upload(screen.getByLabelText('选择素材文件'), [file('a.md'), file('b.md')]);
    await waitFor(() => expect(within(sources()).getAllByRole('checkbox')).toHaveLength(2));
    await userEvent.click(within(sources()).getByRole('checkbox', { name: /b\.md/ }));
    rerender(<Workspace {...props('slides')} />);
    // The slide tools' picker starts folded.
    await userEvent.click(within(sources()).getByRole('button', { name: '素材上下文 · 1 份已选' }));
    expect(within(sources()).getByRole('checkbox', { name: /a\.md/ })).toBeChecked();
    expect(within(sources()).getByRole('checkbox', { name: /b\.md/ })).not.toBeChecked();
    expect(screen.getAllByLabelText('选择素材文件')).toHaveLength(1);
  });

  it("puts the sources in each workflow's inputs, before its first field", () => {
    // 工作副本 starts with opening a copy; its sources follow the opener.
    const fields: [PresentationMode, string][] = [
      ['slides', '页面范围'],
      ['chart', '数据来源'],
    ];
    for (const [mode, field] of fields) {
      const { unmount } = render(<Workspace {...props(mode)} />);
      const picker = sources();
      const compose = picker.closest('.ppt-compose');
      expect(compose, mode).not.toBeNull();
      const input = within(compose as HTMLElement).getAllByLabelText(field)[0];
      expect(
        picker.compareDocumentPosition(input) & Node.DOCUMENT_POSITION_FOLLOWING,
        mode,
      ).toBeTruthy();
      unmount();
    }
  });
});
