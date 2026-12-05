import { fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { describe, expect, it, vi } from 'vitest';
import { DeckGenerator } from '../src/components/DeckGenerator';
import type { PresentationRuntime } from '../src/components/presentation-runtime';
import { createDemoPresentation } from '../src/office/presentation-demo';
import { strFromU8, unzipSync } from 'fflate';
import { PptxWorkingCopy } from '../src/presentation/pptx-editor';

async function startDraft(onEditCopy = vi.fn<(file: File) => void>()) {
  const access = createDemoPresentation(vi.fn());
  const slides = ['开场', '业务痛点', '工具成效'].map((title, i) => ({
    title,
    layout: 'bullets',
    bullets: ['保留这个例子', '核对第二项', '发布前复核'],
    notes: '讲稿' + i,
    sources: [],
  }));
  const request = vi
    .fn<PresentationRuntime['request']>()
    .mockResolvedValueOnce(JSON.stringify({ title: '经验分享', slides }));
  const runtime: PresentationRuntime = {
    context: { materials: [], includeImages: false },
    access,
    busy: false,
    demo: false,
    modelStamp: 'model',
    request,
    notify: vi.fn(),
    run: async (_label, work) => work(new AbortController().signal),
  };
  render(<DeckGenerator {...runtime} onEditCopy={onEditCopy} />);
  fireEvent.change(screen.getByLabelText('演示要求'), { target: { value: '分享开发经验' } });
  fireEvent.change(screen.getByLabelText('生成页数'), { target: { value: '3' } });
  await userEvent.click(screen.getByRole('button', { name: '生成整套 PPT' }));
  const preview = within(await screen.findByRole('region', { name: '整稿预览' }));
  return { preview, request, onEditCopy, access };
}

describe('editing a generated deck', () => {
  it('keeps a slide instruction and its checked suggestions when comparing other slides', async () => {
    const { preview, request } = await startDraft();
    const picker = preview.getByLabelText('预览页面');
    await userEvent.selectOptions(picker, '1');
    await userEvent.click(preview.getByRole('button', { name: '优化本页内容' }));
    const instruction = '保留事实，把结论移到标题';
    fireEvent.change(preview.getByLabelText('第 2 页的修改要求'), {
      target: { value: instruction },
    });
    request.mockResolvedValueOnce(
      JSON.stringify({
        edits: [
          { id: 'title', value: '新的业务结论' },
          { id: 'notes', value: '未采用的讲稿' },
        ],
      }),
    );
    await userEvent.click(preview.getByRole('button', { name: '生成本页建议' }));
    await userEvent.click(preview.getByRole('checkbox', { name: /演讲备注/ }));
    await userEvent.selectOptions(picker, '2');
    expect(preview.queryByText('新的业务结论')).not.toBeInTheDocument();
    await userEvent.selectOptions(picker, '1');
    expect(preview.getByLabelText('第 2 页的修改要求')).toHaveValue(instruction);
    expect(preview.getByRole('checkbox', { name: /演讲备注/ })).not.toBeChecked();
    await userEvent.click(preview.getByRole('button', { name: '采用所选 1 处修改' }));
    expect(preview.getByRole('heading', { name: '新的业务结论' })).toBeVisible();
    expect(preview.getByLabelText('演讲备注')).toHaveValue('讲稿1');
    expect(request).toHaveBeenCalledTimes(2);
    await userEvent.selectOptions(picker, '2');
    expect(preview.queryByRole('button', { name: '撤销本页优化' })).not.toBeInTheDocument();
  });

  it('targets the previewed slide for layout and adds other slides only by explicit selection', async () => {
    const { preview } = await startDraft();
    // The whole-draft tools sit in the toolbar, above the preview.
    const tools = within(screen.getByRole('group', { name: '整稿工具' }));
    await userEvent.selectOptions(preview.getByLabelText('预览页面'), '2');
    await userEvent.click(tools.getByRole('button', { name: '优化布局' }));
    expect(tools.getByLabelText('重排效果预览')).toHaveValue('2');
    expect(tools.getByRole('checkbox', { name: /3\. 工具成效/ })).toBeChecked();
    expect(tools.getByRole('checkbox', { name: /1\. 开场/ })).not.toBeChecked();
    await userEvent.click(tools.getByRole('checkbox', { name: /1\. 开场/ }));
    await userEvent.click(tools.getByRole('button', { name: '应用所选 2 页布局' }));
    await userEvent.selectOptions(preview.getByLabelText('预览页面'), '1');
    await userEvent.click(tools.getByRole('button', { name: '优化布局' }));
    expect(tools.getAllByRole('checkbox')).toHaveLength(1);
    expect(tools.getByRole('checkbox', { name: /2\. 业务痛点/ })).toBeChecked();
  });

  it('reorders only when asked and can restore a removed slide at its original position', async () => {
    const { preview } = await startDraft();
    const tools = within(screen.getByRole('group', { name: '整稿工具' }));
    const picker = preview.getByLabelText('预览页面');
    expect(preview.getByRole('heading', { name: '整稿预览' })).toHaveFocus();
    await userEvent.click(tools.getByRole('button', { name: '检查成稿' }));
    await userEvent.click(tools.getByRole('button', { name: '2. 业务痛点' }));
    expect(picker).toHaveFocus();
    expect(picker).toHaveValue('1');
    await userEvent.click(preview.getByText('调整页序或移除本页'));
    await userEvent.click(preview.getByRole('button', { name: '页面后移' }));
    expect(picker).toHaveValue('2');
    expect(
      within(picker)
        .getAllByRole('option')
        .map((option) => option.textContent),
    ).toEqual(['1. 开场', '2. 工具成效', '3. 业务痛点']);
    await userEvent.click(preview.getByRole('button', { name: '移除此页' }));
    expect(within(picker).getAllByRole('option')).toHaveLength(2);
    await userEvent.click(preview.getByRole('button', { name: '撤销移除页面' }));
    expect(within(picker).getAllByRole('option')).toHaveLength(3);
    expect(picker).toHaveValue('2');
    expect(preview.getByRole('heading', { name: '业务痛点' })).toBeVisible();
  });

  it('navigates without reordering and hands off the current page edits and notes as a real working copy', async () => {
    const { preview, onEditCopy, access } = await startDraft();
    const insert = vi.spyOn(access, 'insert');
    const apply = vi.spyOn(access, 'apply');
    const open = vi.spyOn(access, 'create');
    expect(preview.getByRole('button', { name: '上一页' })).toBeDisabled();
    await userEvent.click(preview.getByRole('button', { name: '下一页' }));
    fireEvent.change(preview.getByLabelText('页面标题'), { target: { value: '验证业务结论' } });
    fireEvent.change(preview.getByLabelText('演讲备注'), { target: { value: '保留验收口径' } });
    expect(preview.getByRole('heading', { name: '验证业务结论' })).toBeVisible();
    await userEvent.click(preview.getByRole('button', { name: '更多使用方式' }));
    await userEvent.click(screen.getByRole('menuitem', { name: '在工作副本中继续编辑' }));
    await waitFor(() => expect(onEditCopy).toHaveBeenCalledTimes(1));
    const file = onEditCopy.mock.calls[0][0];
    expect(file.name).toBe('经验分享.pptx');
    const bytes = new Uint8Array(await file.arrayBuffer());
    const copy = new PptxWorkingCopy(bytes);
    expect(strFromU8(unzipSync(bytes)['ppt/notesSlides/notesSlide2.xml'])).toContain(
      '保留验收口径',
    );
    const snapshot = await copy.read();
    expect(snapshot.slides.map((s) => s.title)).toEqual(['开场', '验证业务结论', '工具成效']);
    expect(insert).not.toHaveBeenCalled();
    expect(apply).not.toHaveBeenCalled();
    expect(open).not.toHaveBeenCalled();
  });
});
