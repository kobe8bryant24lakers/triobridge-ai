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
      '从桌面 Office 打开',
      '本地模型与隐私',
    ])
      expect(screen.getByRole('heading', { level: 2, name })).toBeInTheDocument();
  });

  it('explains asking, 对话 and follow-ups, after the source and before writing', () => {
    render(<GuidePage />);
    const steps = screen
      .getAllByRole('heading', { level: 2 })
      .map((heading) => heading.textContent);
    expect(steps.slice(0, 4)).toEqual(['连接模型', '提供上下文', '提问', '检查后写入']);
    const text = screen.getByRole('heading', { level: 2, name: '提问' }).closest('li')?.textContent;
    expect(text).toContain('在 Excel 和 PowerPoint 中，关于工作簿或演示稿的问题直接问');
    expect(text).toContain('回答里的合计在本机按全部行计算');
    expect(text).toContain('在 Word 中选中内容后提问，回答就根据选中的内容');
    expect(text).toContain('没有选中内容时直接回答，也能解答插件怎么用');
    expect(text).toContain('选「对话」时不读取文档');
    expect(text).toContain('回答之后继续输入，会连同之前的问答一起发送');
  });

  it('explains asking, Chat and follow-ups in English', () => {
    setUiLanguage('en');
    render(<GuidePage />);
    const steps = screen
      .getAllByRole('heading', { level: 2 })
      .map((heading) => heading.textContent);
    expect(steps.slice(0, 4)).toEqual([
      'Connect a model',
      'Choose the source',
      'Ask questions',
      'Review and write',
    ]);
    const text = screen
      .getByRole('heading', { level: 2, name: 'Ask questions' })
      .closest('li')?.textContent;
    expect(text).toContain('In Excel and PowerPoint, just ask about the workbook or the deck');
    expect(text).toContain('worked out on this computer from all rows');
    expect(text).toContain('In Word, with something selected, the answer comes from it');
    expect(text).toContain('the box answers directly, including how to use this add-in');
    expect(text).toContain('Chat never reads the document');
    expect(text).toContain('Typing after an answer sends the earlier questions and answers too');
  });

  it('says Word and Excel write from the result card, and when they ask first', () => {
    render(<GuidePage />);
    expect(screen.getByText(/点「发送」时才读取选区/)).toBeInTheDocument();
    expect(screen.getByText(/点卡片上的写入按钮即直接写入/)).toBeInTheDocument();
    expect(screen.queryByText(/Word \/ Excel 可读取选区/)).not.toBeInTheDocument();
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
