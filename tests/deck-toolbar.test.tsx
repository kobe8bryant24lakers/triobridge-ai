import { describe, expect, it, vi } from 'vitest';
import { fireEvent, render, screen, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { DeckGenerator } from '../src/components/DeckGenerator';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import type { MaterialContext } from '../src/presentation/types';
import { createDemoPresentation } from '../src/office/presentation-demo';
import { setUiLanguage } from '../src/i18n';

const slides = ['开场', '业务痛点', '工具成效'].map((title, i) => ({
  title,
  layout: 'bullets',
  bullets: ['保留这个例子', '核对第二项'],
  notes: '讲稿' + i,
  sources: [],
}));
function setup(context: MaterialContext = { materials: [], includeImages: false }) {
  const runtime: PresentationRuntime = {
    context,
    access: createDemoPresentation(vi.fn()),
    busy: false,
    demo: false,
    modelStamp: 'model',
    request: vi.fn().mockResolvedValueOnce(JSON.stringify({ title: '经验分享', slides })),
    notify: vi.fn(),
    run: async (_label, work) => work(new AbortController().signal),
  };
  render(<DeckGenerator {...runtime} />);
}
const tools = () => within(screen.getByRole('group', { name: '整稿工具' }));
async function generate() {
  fireEvent.change(screen.getByLabelText('演示要求'), { target: { value: '分享开发经验' } });
  fireEvent.change(screen.getByLabelText('生成页数'), { target: { value: '3' } });
  await userEvent.click(screen.getByRole('button', { name: '生成整套 PPT' }));
  await screen.findByRole('region', { name: '整稿预览' });
}

describe('the deck toolbar', () => {
  it('groups template, style and size in the deck tools', async () => {
    setup();
    for (const name of ['模板', '样式', '尺寸'])
      expect(tools().getByRole('button', { name })).toBeInTheDocument();
    await userEvent.click(tools().getByRole('button', { name: '样式' }));
    for (const name of ['经典', '醒目', '简约'])
      expect(screen.getByRole('radio', { name })).toBeInTheDocument();
    await userEvent.click(tools().getByRole('button', { name: '尺寸' }));
    expect(screen.queryByRole('radio', { name: '经典' })).not.toBeInTheDocument();
    expect(screen.getByRole('region', { name: '尺寸' })).toBeInTheDocument();
    expect(screen.getByLabelText('页面比例')).toBeInTheDocument();
    expect(tools().getByRole('button', { name: '样式' })).toHaveAttribute('aria-expanded', 'false');
  });

  it('names the Style panel and its classic, bold or minimal choice apart in English', async () => {
    setUiLanguage('en');
    try {
      setup();
      const deckTools = within(screen.getByRole('group', { name: 'Deck tools' }));
      await userEvent.click(deckTools.getByRole('button', { name: 'Style' }));
      const look = screen.getByRole('group', { name: 'Look' });
      for (const name of ['Classic', 'Bold', 'Minimal'])
        expect(within(look).getByRole('radio', { name })).toBeInTheDocument();
      expect(screen.queryByRole('group', { name: 'Style' })).not.toBeInTheDocument();
    } finally {
      setUiLanguage('zh-CN');
    }
  });

  it('adds review, themes and layout once a draft exists', async () => {
    setup();
    expect(tools().queryByRole('button', { name: '检查成稿' })).not.toBeInTheDocument();
    await generate();
    for (const name of ['检查成稿', '快速换主题', '优化布局'])
      expect(tools().getByRole('button', { name })).toBeInTheDocument();
  });

  it('says what gets sent', () => {
    setup({
      materials: [
        { id: 'a', name: 'a.md', text: '甲', kind: 'text', tables: [] },
        { id: 'b', name: 'b.md', text: '乙', kind: 'text', tables: [] },
      ],
      includeImages: true,
    });
    expect(
      screen.getByText('规划和生成会发送演示要求和已选的 2 份素材（含图片预览）。'),
    ).toBeInTheDocument();
  });

  it('drops the workspace heading and shows the next step', () => {
    setup();
    expect(screen.queryByRole('heading', { name: '从素材生成整套 PPT' })).not.toBeInTheDocument();
    expect(
      screen.getByText('填写演示要求后，可先规划页面，或直接生成整套 PPT。'),
    ).toBeInTheDocument();
  });
});
