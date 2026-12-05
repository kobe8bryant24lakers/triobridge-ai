import { act, fireEvent, render, screen, waitFor, within } from '@testing-library/react';
import userEvent from '@testing-library/user-event';
import { afterAll, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import { Workbench } from '../src/components/Workbench';
import { complete } from '../src/core/model-client';
import { emptyProfile } from '../src/core/profile-store';
import type { FormulaTarget, HostBridge, WritePlan } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';

// Formulas generated for the selected cell, with the table around it (piece 4a).
vi.mock('../src/core/model-client', async (original) => ({
  ...(await original<typeof import('../src/core/model-client')>()),
  complete: vi.fn(),
}));
const reply = vi.mocked(complete);

// jsdom does not implement the native dialog methods used by ConfirmWrite.
const dialogMethods = ['showModal', 'close'] as const;
const originals = dialogMethods.map((name) =>
  Object.getOwnPropertyDescriptor(HTMLDialogElement.prototype, name),
);
beforeAll(() =>
  dialogMethods.forEach((name) =>
    Object.defineProperty(HTMLDialogElement.prototype, name, {
      configurable: true,
      value: function (this: HTMLDialogElement) {
        this.open = name === 'showModal';
      },
    }),
  ),
);
afterAll(() =>
  dialogMethods.forEach((name, i) => {
    if (originals[i]) Object.defineProperty(HTMLDialogElement.prototype, name, originals[i]!);
    else Reflect.deleteProperty(HTMLDialogElement.prototype, name);
  }),
);
beforeEach(() => {
  act(() => setUiLanguage('zh-CN'));
  reply.mockReset();
});

const target: FormulaTarget = {
  address: 'Sheet1!E2',
  worksheetId: 'sheet-id',
  context: JSON.stringify({
    target: 'E2',
    sheet: 'Sheet1',
    table: 'A1:D13',
    rows: 13,
    columns: 4,
    values: [['区域', '销售额', '毛利', '成本']],
    displayValues: [['区域', '销售额', '毛利', '成本']],
  }),
  label: 'Sheet1!E2 · 表格 A1:D13',
};

function setup(formulaTarget = vi.fn().mockResolvedValue(target)) {
  const commit = vi.fn().mockResolvedValue({ done: '已在 E2:E13 写入公式。' });
  const plan: WritePlan = {
    label: '写入 Sheet1!E2',
    before: '（空单元格）',
    choices: [
      { id: 'cell', label: '只写入 E2' },
      { id: 'column', label: '填充 E2:E13（12 行）', detail: '每行的引用随行调整。' },
    ],
    commit,
  };
  const bridge: HostBridge = {
    host: 'excel',
    mode: 'office',
    capabilities: { read: true, replace: false, insert: false, formula: true, slides: false },
    formulaTarget,
    readSelection: vi.fn(),
    prepareWrite: vi.fn().mockResolvedValue(plan),
  };
  const profile = { ...emptyProfile(), name: '测试模型', model: 'm', baseUrl: 'https://x.test/v1' };
  render(
    <Workbench
      bridge={bridge}
      profiles={{ profiles: [profile], activeId: profile.id }}
      onChooseModel={vi.fn()}
      onSettings={vi.fn()}
      onBusyChange={vi.fn()}
    />,
  );
  return { bridge, commit, formulaTarget };
}
const expectResult = (text: string) =>
  waitFor(() => expect(screen.getByRole('region', { name: '结果内容' })).toHaveTextContent(text));
async function generate(requirement = '计算每个区域的毛利率') {
  fireEvent.change(screen.getByLabelText(/具体要求/), { target: { value: requirement } });
  // With a result on screen, Generate is the icon button 重新生成.
  await userEvent.click(screen.getByRole('button', { name: /^(生成预览|重新生成)$/ }));
}

describe('formulas for the selected cell', () => {
  it('captures the target before asking the model, and sends the table around it', async () => {
    reply.mockResolvedValueOnce('=C2/B2');
    const { formulaTarget } = setup();
    await generate();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(formulaTarget).toHaveBeenCalledTimes(1);
    expect(formulaTarget.mock.invocationCallOrder[0]).toBeLessThan(
      reply.mock.invocationCallOrder[0],
    );
    const [system, user] = reply.mock.calls[0][1];
    expect(String(system.content)).toMatch(/相对引用|relative/);
    const content = JSON.parse(JSON.parse(String(user.content)).documentContent);
    expect(content).toMatchObject({ target: 'E2', table: 'A1:D13' });
    expect(await screen.findByText(/公式目标：Sheet1!E2 · 表格 A1:D13/)).toBeInTheDocument();
  });

  it('sends source text with the table, and keeps the source when both are too long', async () => {
    reply.mockResolvedValue('=C2/B2');
    setup();
    const documentContent = (call: number) =>
      JSON.parse(JSON.parse(String(reply.mock.calls[call][1][1].content)).documentContent);
    fireEvent.change(screen.getByLabelText('参考内容'), {
      target: { value: '毛利 = 销售额 - 成本' },
    });
    await generate();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(documentContent(0)).toMatchObject({
      target: 'E2',
      values: [['区域', '销售额', '毛利', '成本']],
      selection: '毛利 = 销售额 - 成本',
    });
    await expectResult('=C2/B2');
    fireEvent.change(screen.getByLabelText('参考内容'), {
      target: { value: '说明'.repeat(14_950) },
    });
    await generate('计算每个区域的毛利率，四舍五入到两位');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    const trimmed = documentContent(1);
    expect(trimmed).toMatchObject({ target: 'E2', table: 'A1:D13' });
    expect(trimmed.values).toBeUndefined();
    expect(trimmed.selection).toHaveLength(29_900);
  });

  it('still sends a long read selection, which escaping inside the context would push over the limit', async () => {
    reply.mockResolvedValue('=C2/B2');
    setup();
    const documentContent = (call: number) =>
      JSON.parse(String(reply.mock.calls[call][1][1].content)).documentContent as string;
    // A read Excel selection is JSON; as a string inside the context its quotes would double up.
    const values = Array.from({ length: 440 }, (_, r) => [`区域${r}`, r * 100, r * 40, r * 60]);
    const read = JSON.stringify({
      address: 'Sheet1!A1:D440',
      values,
      displayValues: values.map((row) => row.map(String)),
    });
    expect(JSON.stringify(read).length).toBeGreaterThan(30_000);
    fireEvent.change(screen.getByLabelText('参考内容'), { target: { value: read } });
    await generate();
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(1));
    expect(JSON.parse(documentContent(0))).toMatchObject({
      target: 'E2',
      selection: { address: 'Sheet1!A1:D440' },
    });
    await expectResult('=C2/B2');
    // Pasted text that cannot fit with the target, even escaped alone, goes as it is.
    const pasted = '"\n'.repeat(9_999);
    fireEvent.change(screen.getByLabelText('参考内容'), { target: { value: pasted } });
    await generate('计算每个区域的毛利率，保留两位小数');
    await waitFor(() => expect(reply).toHaveBeenCalledTimes(2));
    expect(documentContent(1)).toBe(pasted);
  });

  it('refuses a range and leaves the model alone', async () => {
    const refused = vi.fn().mockRejectedValue(new Error('请先选中一个要放公式的单元格。'));
    setup(refused);
    await generate();
    expect(await screen.findByText('请先选中一个要放公式的单元格。')).toBeInTheDocument();
    expect(reply).not.toHaveBeenCalled();
  });

  it('writes to the captured target with the chosen fill, and says where', async () => {
    reply.mockResolvedValueOnce('=C2/B2');
    const { bridge, commit } = setup();
    await generate();
    await expectResult('=C2/B2');
    await userEvent.click(screen.getByRole('button', { name: '写入 Sheet1!E2' }));
    expect(vi.mocked(bridge.prepareWrite).mock.calls[0][3]).toEqual(target);
    const dialog = within(await screen.findByRole('dialog'));
    expect(dialog.getByRole('radio', { name: '只写入 E2' })).toBeChecked();
    await userEvent.click(dialog.getByRole('radio', { name: '填充 E2:E13（12 行）' }));
    await userEvent.click(dialog.getByRole('button', { name: '确认写入' }));
    await waitFor(() => expect(commit).toHaveBeenCalledWith('=C2/B2', 'column'));
    expect(await screen.findByText('已在 E2:E13 写入公式。')).toBeInTheDocument();
  });

  it('says the write goes to the target, not to whatever is selected', async () => {
    reply.mockResolvedValueOnce('=C2/B2');
    setup();
    await generate();
    await expectResult('=C2/B2');
    expect(
      screen.getByText('公式会写入上方的公式目标。确认时会显示位置和原内容。'),
    ).toBeInTheDocument();
    expect(screen.queryByText(/先在 Excel 中选中一个目标单元格/)).not.toBeInTheDocument();
  });

  it('keeps the chosen way to write in the dialog’s keyboard cycle', async () => {
    reply.mockResolvedValueOnce('=C2/B2');
    setup();
    await generate();
    await expectResult('=C2/B2');
    await userEvent.click(screen.getByRole('button', { name: '写入 Sheet1!E2' }));
    const dialog = await screen.findByRole('dialog');
    const tab = (shiftKey = false) => fireEvent.keyDown(dialog, { key: 'Tab', shiftKey });
    const cancel = within(dialog).getByRole('button', { name: '返回检查' });
    await waitFor(() => expect(cancel).toHaveFocus());
    // 返回检查 → 确认写入 → current content → content to write → the checked choice.
    for (let i = 0; i < 4; i++) tab();
    expect(within(dialog).getByRole('radio', { name: '只写入 E2' })).toHaveFocus();
    await userEvent.click(within(dialog).getByRole('radio', { name: '填充 E2:E13（12 行）' }));
    tab();
    expect(cancel).toHaveFocus();
    tab(true);
    expect(within(dialog).getByRole('radio', { name: '填充 E2:E13（12 行）' })).toHaveFocus();
  });

  it('writes the formula as edited', async () => {
    reply.mockResolvedValueOnce('=C2/B2');
    const { commit } = setup();
    await generate();
    await expectResult('=C2/B2');
    await userEvent.click(screen.getByRole('button', { name: '编辑' }));
    fireEvent.change(screen.getByLabelText('编辑结果'), { target: { value: '=IFERROR(C2/B2,0)' } });
    await userEvent.click(screen.getByRole('button', { name: '完成编辑' }));
    await userEvent.click(screen.getByRole('button', { name: '写入 Sheet1!E2' }));
    await userEvent.click(
      within(await screen.findByRole('dialog')).getByRole('button', { name: '确认写入' }),
    );
    await waitFor(() => expect(commit).toHaveBeenCalledWith('=IFERROR(C2/B2,0)', 'cell'));
  });

  it('asks for the result cell first, with an example that names none', () => {
    setup();
    expect(screen.getByLabelText(/具体要求/)).toHaveAttribute(
      'placeholder',
      '例如：计算每个区域的毛利率（毛利 ÷ 销售额）',
    );
    expect(
      screen.getByText('先在 Excel 中选中要放公式的单元格，生成时会读取它周围的表格。'),
    ).toBeInTheDocument();
  });
});
