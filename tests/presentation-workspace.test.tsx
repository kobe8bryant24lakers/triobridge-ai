import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import {
  PresentationWorkspace,
  type PresentationMode,
} from '../src/components/PresentationWorkspace';
import { createDemoBridge } from '../src/office/demo';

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
    render(<PresentationWorkspace {...props('generate', false)} />);
    fireEvent.change(screen.getByLabelText('演示要求'), { target: { value: '季度复盘' } });
    await userEvent.click(screen.getByRole('button', { name: '生成整套 PPT' }));
    const alert = await screen.findByRole('alert');
    expect(alert).toHaveTextContent('请先在模型设置中连接模型');
    await userEvent.click(within(alert).getByRole('button', { name: '关闭' }));
    expect(screen.queryByRole('alert')).not.toBeInTheDocument();
  });

  it('keeps the parsed files across workflows', async () => {
    const { rerender } = render(<PresentationWorkspace {...props('generate')} />);
    await userEvent.upload(screen.getByLabelText('选择素材文件'), [file('a.md'), file('b.md')]);
    await waitFor(() => expect(within(sources()).getAllByRole('checkbox')).toHaveLength(2));
    await userEvent.click(within(sources()).getByRole('checkbox', { name: /b\.md/ }));
    rerender(<PresentationWorkspace {...props('chart')} />);
    expect(within(sources()).getByRole('checkbox', { name: /a\.md/ })).toBeChecked();
    expect(within(sources()).getByRole('checkbox', { name: /b\.md/ })).not.toBeChecked();
    expect(screen.getAllByLabelText('选择素材文件')).toHaveLength(1);
  });

  it("puts the sources in each workflow's inputs, before its first field", () => {
    const fields: [PresentationMode, string][] = [
      ['generate', '演示要求'],
      ['chart', '数据来源'],
      ['edit', '页面范围'],
    ];
    for (const [mode, field] of fields) {
      const { unmount } = render(<PresentationWorkspace {...props(mode)} />);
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
