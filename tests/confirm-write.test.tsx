import { act, render, screen } from '@testing-library/react';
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
