import { afterEach, describe, expect, it, vi } from 'vitest';
import { cleanup, render, screen } from '@testing-library/react';
import { MaterialsPicker } from '../src/components/MaterialsPicker';
import { setUiLanguage } from '../src/i18n';

const picker = (sendButton?: 'send' | 'generate') =>
  render(
    <MaterialsPicker
      context={{ materials: [], includeImages: false }}
      onChange={vi.fn()}
      busy={false}
      run={async (_label, work) => work(new AbortController().signal)}
      sendButton={sendButton}
    />,
  );

afterEach(() => setUiLanguage('zh-CN'));

describe('where the reference files go', () => {
  it('in the request box, says they go to the model on Send', () => {
    picker('send');
    expect(screen.getByText(/点发送时才把勾选的文件交给当前模型/)).toBeInTheDocument();
    expect(screen.queryByText(/生成/)).not.toBeInTheDocument();
    cleanup();
    setUiLanguage('en');
    picker('send');
    expect(
      screen.getByText(/checked files go to the model only when you send/),
    ).toBeInTheDocument();
    expect(screen.queryByText(/Generate/)).not.toBeInTheDocument();
  });

  it('in More tools, still names the tool’s Generate button', () => {
    picker();
    expect(screen.getByText(/点击生成时才将勾选内容发送给当前模型/)).toBeInTheDocument();
    cleanup();
    setUiLanguage('en');
    picker();
    expect(screen.getByText(/Generate sends checked files to the model/)).toBeInTheDocument();
  });
});
