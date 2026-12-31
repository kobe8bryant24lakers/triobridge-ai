import { render, screen } from '@testing-library/react';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { setUiLanguage } from '../src/i18n';

const native = vi.hoisted(() => ({ value: undefined as unknown }));
vi.mock('../src/offline/transport', async (original) => ({
  ...(await original<typeof import('../src/offline/transport')>()),
  nativeWorkbench: () => native.value,
}));

const { GuidePage } = await import('../src/components/GuidePage');

const SITE = 'https://kobe8bryant24lakers.github.io/triobridge-ai/assets/';

afterEach(() => {
  native.value = undefined;
  setUiLanguage('zh-CN');
});

describe('the guide', () => {
  it('has no hero, only short sections under the page heading', () => {
    render(<GuidePage />);
    expect(screen.getByRole('heading', { level: 1, name: '使用指南' })).toBeInTheDocument();
    expect(screen.queryByRole('heading', { name: '把 AI 接入你的工作' })).not.toBeInTheDocument();
    for (const name of [
      '连接模型',
      '提供上下文',
      '提问',
      '检查后写入',
      '接着以前的对话',
      '从桌面 Office 打开',
      '本地模型与隐私',
    ])
      expect(screen.getByRole('heading', { level: 2, name })).toBeInTheDocument();
  });

  const step = (name: string) =>
    screen.getByRole('heading', { level: 2, name }).closest('li')!.textContent!;

  it('says what is read in every app, that nothing has to be selected, and how to send less', () => {
    render(<GuidePage />);
    const read = step('提供上下文');
    expect(read).toContain('不用先选什么');
    expect(read).toContain('读取整篇文档的文字和批注、整个工作簿，或整份演示稿的文字和版面');
    expect(read).toContain('「只看选中的文字」');
    expect(read).toContain('「只看选中的单元格」');
    expect(step('提问')).toContain('回答里的合计在本机按全部行计算');
    expect(step('提问')).toContain('提到的单元格和段落可以点');
    expect(step('提问')).toContain('回答之后继续输入，会连同之前的问答一起发送');
    const writes = step('检查后写入');
    expect(writes).toContain('写成修订，可以逐处接受或拒绝');
    for (const name of ['「先问我」', '「自动编辑」', '「撤销」', '「接受修订」', '「写报告…」'])
      expect(writes).toContain(name);
    // That was the Word before it had a conversation.
    expect(document.body.textContent).not.toMatch(/先选中内容，点|点卡片上的写入按钮|选「对话」/);
  });

  it('says the same in English', () => {
    setUiLanguage('en');
    render(<GuidePage />);
    const read = step('Choose the source');
    expect(read).toContain('Nothing has to be selected');
    expect(read).toContain('the text and comments of the whole document, the whole workbook');
    expect(read).toContain('Selected text only');
    expect(read).toContain('Selected cells only');
    expect(step('Ask questions')).toContain('worked out on this computer from all rows');
    expect(step('Ask questions')).toContain('sends the earlier questions and answers too');
    const writes = step('Review and write');
    expect(writes).toContain('tracked changes, to accept or reject one by one');
    for (const name of ['Ask first', 'Auto-edit', 'Undo', 'Accept changes', 'Report…'])
      expect(writes).toContain(name);
    expect(document.body.textContent).not.toMatch(/select the content first|Chat never reads/);
  });

  it('says how to go on with an earlier conversation, and where it is kept', () => {
    const { unmount } = render(<GuidePage />);
    const again = step('接着以前的对话');
    for (const words of ['「历史对话」', '星标', '常用要求', '只保留在这台电脑上', '90 天'])
      expect(again).toContain(words);
    unmount();
    setUiLanguage('en');
    render(<GuidePage />);
    const english = step('Go on from before');
    for (const words of ['Conversation history', 'star', 'only on this computer', '90 days'])
      expect(english).toContain(words);
  });

  it("describes PowerPoint's box: a deck, the selected slides and More tools", () => {
    render(<GuidePage />);
    const text = document.body.textContent ?? '';
    for (const name of ['「做一份 PPT」', '「修改选中的页」', '「重做选中的页」', '「更多工具…」'])
      expect(text).toContain(name);
    expect(text).not.toMatch(/PPT 工作模式|素材生成|选择任务并生成预览/);
  });

  it("describes PowerPoint's box in English", () => {
    setUiLanguage('en');
    render(<GuidePage />);
    const text = document.body.textContent ?? '';
    for (const name of [
      'Make a deck',
      'Change selected slides',
      'Redesign selected slides',
      'More tools…',
    ])
      expect(text).toContain(name);
    expect(text).not.toMatch(/choose a task and generate a preview/);
  });

  it.each([
    ['zh-CN', '连接模型', ['DeepSeek', '通义千问', '本机模型', '其他兼容服务', '“连接并开始”']],
    ['en', 'Connect a model', ['DeepSeek', 'Qwen', 'local model', 'Connect and start', 'Advanced']],
  ] as const)(
    'explains connecting a model from the list of services in %s',
    (language, heading, names) => {
      setUiLanguage(language);
      render(<GuidePage />);
      const step = screen.getByRole('heading', { level: 2, name: heading }).closest('li');
      for (const name of names) expect(step).toHaveTextContent(name);
    },
  );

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
