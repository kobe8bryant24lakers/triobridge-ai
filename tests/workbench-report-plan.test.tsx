import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { beforeEach, describe, expect, it, vi } from 'vitest';
import { Workbench } from '../src/components/Workbench';
import { complete } from '../src/core/model-client';
import { emptyProfile } from '../src/core/profile-store';
import type { HostBridge } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';
import { createDemoBridge } from '../src/office/demo';
import { chooseTask } from './helpers/shell';

// Word reports from files, with an outline (piece 4b).
vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);
beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  reply.mockReset();
});

const word = (): HostBridge => ({
  host: 'word',
  mode: 'office',
  capabilities: {
    read: true,
    replace: true,
    insert: true,
    formula: false,
    slides: false,
    document: true,
  },
  readSelection: vi.fn(),
  prepareWrite: vi.fn(),
});
function setup(bridge: HostBridge = word()) {
  const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
  render(
    <Workbench
      bridge={bridge}
      profiles={
        bridge.mode === 'demo'
          ? { profiles: [], activeId: '' }
          : { profiles: [profile], activeId: profile.id }
      }
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
}
const notes = () => new File(['九月收入 1840 万。'], 'notes.md', { type: 'text/markdown' });
const csv = () => new File(['月份,收入\n七月,1280\n八月,1560\n'], 'data.csv', { type: 'text/csv' });
async function chooseReport() {
  await chooseTask(userEvent, '结构化报告');
}
async function attach(...files: File[]) {
  await userEvent.upload(screen.getByLabelText('选择素材文件'), files);
  await screen.findByRole('button', { name: `参考文件 · ${files.length} 份已选` });
}
function require(text = '写三季度经营报告') {
  fireEvent.change(screen.getByLabelText(/具体要求/), { target: { value: text } });
}
const userJson = (call: number) => JSON.parse(String(reply.mock.calls[call][1][1].content));
const result = () => screen.getByRole('region', { name: '结果内容' });
const picker = () => within(screen.getByRole('region', { name: '参考文件' }));
const outline = (sections: object[]) => JSON.stringify({ title: '三季度经营报告', sections });
const report = (sections: object[]) => JSON.stringify({ title: '模型标题', sections });

describe('reports from files', () => {
  it('sends checked files with a report and cites them', async () => {
    reply.mockResolvedValueOnce(
      report([{ heading: '收入', paragraphs: ['九月收入 1840 万。'], sources: ['m1', 'm9'] }]),
    );
    setup();
    await chooseReport();
    await attach(notes());
    require();
    await userEvent.click(screen.getByRole('button', { name: '生成预览' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(userJson(0).materials.map((m: { name: string }) => m.name)).toEqual(['notes.md']);
    await waitFor(() => expect(result()).toHaveTextContent('来源：notes.md'));
    expect(within(result()).getByRole('heading', { name: '参考资料' })).toBeInTheDocument();
  });

  it("checks the report's own figures, not the numbers of its reference list", async () => {
    reply.mockResolvedValueOnce(
      report([
        { heading: '收入', paragraphs: ['九月收入 1840 万。'], sources: ['m1'] },
        { heading: '趋势', paragraphs: ['八月收入 1560 万。'], sources: ['m2'] },
      ]),
    );
    setup();
    await chooseReport();
    await attach(notes(), csv());
    require();
    await userEvent.click(screen.getByRole('button', { name: '生成预览' }));
    await waitFor(() =>
      expect(within(result()).getByRole('heading', { name: '参考资料' })).toBeInTheDocument(),
    );
    expect(result()).toHaveTextContent('来源：data.csv');
    expect(screen.queryByText(/原文中没有/)).not.toBeInTheDocument();
  });

  it('shows no sources for a report made without files, refinements included', async () => {
    const claimed = report([
      { heading: '收入', paragraphs: ['九月收入 1840 万。'], sources: ['国家统计局 2025'] },
    ]);
    reply.mockResolvedValueOnce(claimed).mockResolvedValueOnce(claimed);
    setup();
    await chooseReport();
    require();
    await userEvent.click(screen.getByRole('button', { name: '生成预览' }));
    await waitFor(() => expect(result()).toHaveTextContent('九月收入 1840 万。'));
    expect(result()).not.toHaveTextContent(/来源|参考资料/);
    fireEvent.change(screen.getByLabelText('继续调整'), { target: { value: '注明数据来源' } });
    await userEvent.click(screen.getByRole('button', { name: '发送修改要求' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    await waitFor(() => expect(result()).toHaveTextContent('九月收入 1840 万。'));
    expect(result()).not.toHaveTextContent(/来源|参考资料/);
  });

  it('outlines, edits and builds the report from the outline', async () => {
    reply
      .mockResolvedValueOnce(
        outline([
          { heading: '收入回顾', points: ['九月收入'], sources: ['m1'] },
          { heading: '下一步', points: ['待补充'], sources: [] },
        ]),
      )
      .mockResolvedValueOnce(
        report([
          { heading: '其他', paragraphs: ['九月收入 1840 万。'], sources: ['m1'] },
          { heading: '另一个', bullets: ['待补充'] },
        ]),
      );
    setup();
    await chooseReport();
    await attach(notes());
    require();
    await userEvent.click(screen.getByRole('button', { name: '先列提纲' }));
    const heading = await screen.findByLabelText('第 1 节标题');
    fireEvent.change(heading, { target: { value: '九月收入创新高' } });
    await userEvent.click(screen.getByRole('button', { name: '按提纲生成报告' }));
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(userJson(1).request.plan.sections[0].heading).toBe('九月收入创新高');
    await waitFor(() => expect(result()).toHaveTextContent('九月收入创新高'));
    expect(result()).toHaveTextContent('来源：notes.md');
    // Built: the outline folds under the requirement, as the slide plan does.
    expect(
      (screen.getByText('报告提纲（2 节）').closest('details') as HTMLDetailsElement).open,
    ).toBe(false);
  });

  it('copies a planned table from the file', async () => {
    reply
      .mockResolvedValueOnce(
        outline([{ heading: '收入', points: ['按月收入'], sources: ['m1'], tableId: 'm1-t1' }]),
      )
      .mockResolvedValueOnce(
        report([
          {
            heading: '收入',
            paragraphs: ['见下表。'],
            table: { headers: ['月份', '收入'], rows: [['七月', '9999']] },
            sources: ['m1'],
          },
        ]),
      );
    setup();
    await chooseReport();
    await attach(csv());
    require();
    await userEvent.click(screen.getByRole('button', { name: '先列提纲' }));
    await screen.findByLabelText('第 1 节标题');
    await userEvent.click(screen.getByRole('button', { name: '按提纲生成报告' }));
    await waitFor(() => expect(result()).toHaveTextContent('见下表。'));
    expect(
      within(result())
        .getAllByRole('cell')
        .map((cell) => cell.textContent),
    ).toEqual(['七月', '1280', '八月', '1560']);
  });

  it('marks the outline out of date when the requirement changes', async () => {
    reply.mockResolvedValueOnce(outline([{ heading: '结论', points: ['待补充'], sources: [] }]));
    setup();
    await chooseReport();
    require();
    await userEvent.click(screen.getByRole('button', { name: '先列提纲' }));
    await screen.findByLabelText('第 1 节标题');
    require('写四季度经营报告');
    expect(await screen.findByText(/提纲生成后，要求、参考内容或文件有变化/)).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '按提纲生成报告' })).toBeEnabled();
  });

  it('refuses files over the limit without asking the model', async () => {
    setup();
    await chooseReport();
    await attach(
      new File(['长'.repeat(35_000)], 'a.txt', { type: 'text/plain' }),
      new File(['长'.repeat(35_000)], 'b.txt', { type: 'text/plain' }),
    );
    require();
    await userEvent.click(screen.getByRole('button', { name: '生成预览' }));
    expect(
      await screen.findByText(/所选文件、要求和参考内容合计超过 60,000 字符/),
    ).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
  });

  it('outlines and builds in the demo without a model', async () => {
    setup(createDemoBridge('word', vi.fn()));
    await chooseReport();
    await attach(notes());
    require();
    await userEvent.click(screen.getByRole('button', { name: '先列提纲' }));
    expect(await screen.findByLabelText('第 1 节标题')).toHaveValue('核心结论');
    await userEvent.click(screen.getByRole('button', { name: '按提纲生成报告' }));
    await waitFor(() => expect(result()).toHaveTextContent('来源：notes.md'));
    expect(reply).not.toHaveBeenCalled();
  });

  it('clears the outline but keeps the files when switching tasks', async () => {
    reply.mockResolvedValueOnce(outline([{ heading: '结论', points: ['待补充'], sources: [] }]));
    setup();
    await chooseReport();
    await attach(notes());
    require();
    await userEvent.click(screen.getByRole('button', { name: '先列提纲' }));
    await screen.findByLabelText('第 1 节标题');
    // The outline takes focus on the next frame; switch tasks after that, as a person would.
    await waitFor(() => expect(document.getElementById('report-plan-heading')).toHaveFocus());
    await chooseTask(userEvent, '改写润色');
    await chooseReport();
    expect(screen.queryByLabelText('第 1 节标题')).not.toBeInTheDocument();
    expect(screen.getByRole('button', { name: '参考文件 · 1 份已选' })).toBeInTheDocument();
    expect(picker().getByRole('checkbox', { name: /notes\.md/ })).toBeChecked();
  });

  it('blocks building while a planned table is unavailable, until it is cleared', async () => {
    reply.mockResolvedValueOnce(
      outline([{ heading: '收入', points: ['按月收入'], sources: ['m1'], tableId: 'm1-t1' }]),
    );
    setup();
    await chooseReport();
    await attach(csv());
    require();
    await userEvent.click(screen.getByRole('button', { name: '先列提纲' }));
    await screen.findByLabelText('第 1 节标题');
    await userEvent.click(picker().getByRole('checkbox', { name: /data\.csv/ }));
    expect(await screen.findByText(/第 1 节的表格已不可用/)).toBeInTheDocument();
    expect(screen.getByRole('button', { name: '按提纲生成报告' })).toBeDisabled();
    await userEvent.selectOptions(screen.getByLabelText('第 1 节表格'), '');
    expect(screen.getByRole('button', { name: '按提纲生成报告' })).toBeEnabled();
  });
});
