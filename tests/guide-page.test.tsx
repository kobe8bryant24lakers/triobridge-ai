import { render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';

const native = vi.hoisted(() => ({ value: undefined as unknown }));
vi.mock('../src/offline/transport', async (original) => ({
  ...(await original<typeof import('../src/offline/transport')>()),
  nativeWorkbench: () => native.value,
}));

const { GuidePage } = await import('../src/components/GuidePage');

const SITE = 'https://kobe8bryant24lakers.github.io/triobridge-ai/assets/';

afterEach(() => {
  native.value = undefined;
});

describe('the guide', () => {
  it('has no hero, only short sections under the page heading', () => {
    render(<GuidePage />);
    expect(screen.getByRole('heading', { level: 1, name: '使用指南' })).toBeInTheDocument();
    expect(screen.queryByRole('heading', { name: '把 AI 接入你的工作' })).not.toBeInTheDocument();
    for (const name of [
      '连接模型',
      '提供上下文',
      '检查后写入',
      '从桌面 Office 打开',
      '本地模型与隐私',
    ])
      expect(screen.getByRole('heading', { level: 2, name })).toBeInTheDocument();
  });

  it('says Word and Excel write from the result card, and when they ask first', () => {
    render(<GuidePage />);
    expect(screen.getByText(/点「发送」时才读取选区/)).toBeInTheDocument();
    expect(screen.getByText(/点卡片上的写入按钮即直接写入/)).toBeInTheDocument();
    expect(screen.queryByText(/Word \/ Excel 可读取选区/)).not.toBeInTheDocument();
  });

  it('offers both PPTX guides', () => {
    render(<GuidePage />);
    expect(screen.getByRole('link', { name: '下载中文版（PPTX）' })).toHaveAttribute(
      'href',
      SITE + 'TrioBridge-AI-User-Guide-zh-CN.pptx',
    );
    expect(screen.getByRole('link', { name: '下载英文版（PPTX）' })).toHaveAttribute(
      'href',
      SITE + 'TrioBridge-AI-User-Guide-en.pptx',
    );
  });

  it('hides web links in the native window, which cannot open them', () => {
    native.value = { host: 'word' };
    render(<GuidePage />);
    expect(screen.queryByRole('link')).not.toBeInTheDocument();
    expect(screen.queryByRole('heading', { name: '图文指南' })).not.toBeInTheDocument();
  });
});
