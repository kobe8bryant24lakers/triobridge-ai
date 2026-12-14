import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { ConfirmWrite } from '../src/components/ConfirmWrite';
import type { WriteKind } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { stubDialogMethods } from './helpers/dialog';

beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
});

function show(kind: WriteKind) {
  return render(
    <ConfirmWrite
      plan={{ label: '写入目标', before: '', commit: vi.fn() }}
      kind={kind}
      output="新内容"
      busy={false}
      error=""
      onCancel={vi.fn()}
      onConfirm={vi.fn()}
    />,
  );
}

describe('the undo note in the confirmation', () => {
  it.each(['replace', 'insert', 'formula', 'document'] as const)(
    'leaves slides out of a %s write',
    (kind) => {
      show(kind);
      expect(
        screen.getByText('请检查目标和内容。写入后可使用 Office 的撤销功能恢复。'),
      ).toBeInTheDocument();
      expect(screen.queryByText(/幻灯片/)).not.toBeInTheDocument();
    },
  );

  it('warns that adding slides may take more than one Undo', () => {
    show('slides');
    expect(
      screen.getByText(
        '请检查目标和内容。写入后可使用 Office 的撤销功能恢复；添加幻灯片可能需要多次撤销。',
      ),
    ).toBeInTheDocument();
  });

  it('says the same in English', () => {
    act(() => setUiLanguage('en'));
    const { unmount } = show('formula');
    expect(
      screen.getByText('Check the destination and content. You can undo the change in Office.'),
    ).toBeInTheDocument();
    unmount();
    show('slides');
    expect(
      screen.getByText(
        'Check the destination and content. You can undo the change in Office. Adding slides may take more than one Undo.',
      ),
    ).toBeInTheDocument();
  });
});

describe('the confirmation can open on a chosen way to write', () => {
  stubDialogMethods();
  it('checks the initial choice instead of the first', () => {
    render(
      <ConfirmWrite
        plan={{
          label: '写入 Sheet1!E2',
          before: '',
          commit: vi.fn(),
          choices: [
            { id: 'cell', label: '只写入 E2' },
            { id: 'column', label: '填充 E2:E13（12 行）' },
          ],
        }}
        kind="formula"
        initialChoice="column"
        output="=B2-C2"
        busy={false}
        error=""
        onCancel={vi.fn()}
        onConfirm={vi.fn()}
      />,
    );
    expect(screen.getByRole('radio', { name: /填充/ })).toBeChecked();
    expect(screen.getByRole('radio', { name: /只写入/ })).not.toBeChecked();
  });
});

describe('the previews in the confirmation', () => {
  stubDialogMethods();
  it('names both previews and lets the keyboard reach them, to scroll long content', () => {
    const long = Array.from({ length: 30 }, (_, i) => `第 ${i + 1} 行：很长的段落。`).join('\n');
    render(
      <ConfirmWrite
        plan={{ label: '写入 Sheet1!B6', before: long, commit: vi.fn() }}
        kind="formula"
        output={long}
        busy={false}
        error=""
        onCancel={vi.fn()}
        onConfirm={vi.fn()}
      />,
    );
    for (const name of ['目标当前内容', '即将写入的结果'])
      expect(screen.getByRole('region', { name })).toHaveAttribute('tabindex', '0');
  });
});

describe('the keyboard cycle in the confirmation', () => {
  stubDialogMethods();
  it('keeps the chosen way to write in the cycle', async () => {
    const user = userEvent.setup();
    render(
      <ConfirmWrite
        plan={{
          label: '写入 Sheet1!E2',
          before: '（空单元格）',
          commit: vi.fn(),
          choices: [
            { id: 'cell', label: '只写入 E2' },
            { id: 'column', label: '填充 E2:E13（12 行）', detail: '每行的引用随行调整。' },
          ],
        }}
        kind="formula"
        output="=C2/B2"
        busy={false}
        error=""
        onCancel={vi.fn()}
        onConfirm={vi.fn()}
      />,
    );
    const dialog = screen.getByRole('dialog');
    const tab = (shiftKey = false) => fireEvent.keyDown(dialog, { key: 'Tab', shiftKey });
    const cancel = within(dialog).getByRole('button', { name: '返回检查' });
    await waitFor(() => expect(cancel).toHaveFocus());
    // 返回检查 → 确认写入 → current content → content to write → the checked choice.
    for (let i = 0; i < 4; i++) tab();
    expect(within(dialog).getByRole('radio', { name: '只写入 E2' })).toHaveFocus();
    await user.click(within(dialog).getByRole('radio', { name: '填充 E2:E13（12 行）' }));
    tab();
    expect(cancel).toHaveFocus();
    tab(true);
    expect(within(dialog).getByRole('radio', { name: '填充 E2:E13（12 行）' })).toHaveFocus();
  });
});
