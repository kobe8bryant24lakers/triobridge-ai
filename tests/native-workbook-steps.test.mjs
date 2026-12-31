import { test } from 'node:test';
import assert from 'node:assert/strict';
import { carryOut, checkedSteps } from '../offline/app/workbook-steps.mjs';
import { createOfficeSession } from '../offline/app/office-session.mjs';

const cells = (range, sheet = 'Shops') => ({ do: 'cells', sheet, range });
const rows = (count, width = 1, of = (r, c) => r * width + c) =>
  Array.from({ length: count }, (_, r) => Array.from({ length: width }, (_, c) => of(r, c)));

/** A helper that answers each step, and keeps what it was asked. */
function helper(answer = () => ({}), { most = Infinity } = {}) {
  const asked = [];
  const office = async (op, { guard, steps }) => {
    assert.equal(op, 'workbookRun');
    assert.equal(guard, 'this one');
    asked.push(steps);
    const replies = [];
    for (const step of steps.slice(0, most)) {
      const reply = answer(step);
      if (typeof reply === 'string') return { replies, failed: reply };
      replies.push(reply);
    }
    return { replies, failed: null };
  };
  return { asked, office, run: (steps) => carryOut(office, 'this one', checkedSteps(steps)) };
}

test('steps go to the helper as they were checked, together', async () => {
  const steps = [
    cells('A1:B2'),
    { do: 'looks', sheet: 'Shops', range: 'A1', keys: ['bold', 'lines'] },
    {
      do: 'write',
      sheet: 'Shops',
      range: 'A1:B2',
      cells: [
        ['a', null],
        [1.5, true],
      ],
    },
    {
      ...{ do: 'style', sheet: 'Shops', range: 'A:A' },
      look: {
        ...{ number: '0.0%', bold: true, italic: false, underline: false, color: '#C00000' },
        ...{ fill: 'none', size: 10.5, font: '等线', align: 'general', wrap: true },
        lines: { top: 'none', bottom: 'thin #BFBFBF', rows: 'double #000000' },
      },
    },
    { do: 'likewise', sheet: 'Shops', range: 'C1:C9', from: 'B1:B9' },
    { do: 'width', sheet: 'Shops', range: 'A1:B9', to: 'fit' },
    { do: 'width', sheet: 'Shops', range: 'A1:B9', to: [8.43, 20] },
    { do: 'insert', sheet: 'Shops', range: '3:4', move: 'down' },
    { do: 'delete', sheet: 'Shops', range: 'B:B', move: 'left' },
    { do: 'sort', sheet: 'Shops', range: 'A2:C9', by: [{ column: 2, down: true }] },
    { do: 'addSheet', name: 'Budget', after: 'Shops' },
    { do: 'renameSheet', name: 'Budget', to: '预算 2027' },
    { do: 'removeSheet', name: '预算 2027' },
    { do: 'addTable', sheet: 'Shops', range: 'A1:C3', name: 'Sales_2', style: 'TableStyleLight9' },
    { do: 'resizeTable', sheet: 'Shops', name: 'Sales_2', range: 'A1:D3' },
    { do: 'totals', sheet: 'Shops', name: 'Sales_2', range: 'A4:D4', on: true },
    { do: 'totals', sheet: 'Shops', name: 'Sales_2', range: 'A4:D4', on: false },
    { do: 'removeTable', sheet: 'Shops', name: 'Sales_2' },
    {
      ...{ do: 'addChart', sheet: 'Shops' },
      chart: {
        ...{ type: 'stacked column', title: '', labels: "'My notes'!A2:A9", at: 'F2' },
        series: [
          { nameAt: 'Shops!B1', values: 'Shops!B2:B9' },
          { name: 'x', values: 'Shops!C2:C9' },
        ],
        ...{ width: 480, height: 288 },
      },
    },
    { do: 'changeChart', sheet: 'Shops', name: 'Chart 1', type: 'line', title: 'Sales' },
    { do: 'removeChart', sheet: 'Shops', name: 'Chart 1' },
    {
      ...{ do: 'addRule', sheet: 'Shops', range: 'B2:B9' },
      rule: { when: { is: 'below', value: 0 }, color: '#C00000', bold: true },
    },
    { do: 'removeRule', sheet: 'Shops', range: 'B2:B9', id: 'type 1' },
    { do: 'options', sheet: 'Shops', range: 'C2:C9', list: ['open', 'done'] },
    { do: 'options', sheet: 'Shops', range: 'C2:C9', list: null },
    { do: 'freeze', sheet: 'Shops', rows: 1, columns: 0 },
    { do: 'filter', sheet: 'Shops', range: null },
    {
      ...{ do: 'filter', sheet: 'Shops', range: 'A1:C9' },
      by: [
        { column: 0, values: ['Mitte', ''] },
        { column: 1, meets: ['>=1', '<9'] },
      ],
    },
    { do: 'select', sheet: 'Shops', range: 'B2' },
  ];
  const { asked, run } = helper();
  assert.deepEqual(await run(steps), { replies: steps.map(() => ({})) });
  assert.deepEqual(asked, [steps]);
});

test('nothing but steps reaches Excel', () => {
  const on = { sheet: 'Shops', range: 'A1:B2' };
  const chart = {
    type: 'line',
    title: 'x',
    series: [{ values: 'Shops!B2:B9' }],
    at: 'F2',
    width: 480,
    height: 288,
  };
  for (const step of [
    null,
    'cells',
    { do: 'run', ...on },
    { do: 'cells', sheet: 'Shops' },
    { do: 'cells', sheet: '', range: 'A1' },
    { do: 'cells', sheet: 'x'.repeat(32), range: 'A1' },
    { do: 'cells', sheet: 'Shops', range: 'A1,B2' },
    { do: 'cells', sheet: 'Shops', range: 'B2:A1' },
    { do: 'cells', sheet: 'Shops', range: 'Other!A1' },
    { do: 'cells', sheet: 'Shops', range: 'XFE1' },
    { do: 'cells', sheet: 'Shops', range: 'A1048577' },
    { do: 'looks', ...on, keys: [] },
    { do: 'looks', ...on, keys: ['value'] },
    { do: 'write', ...on, cells: [['a', 'b']] },
    { do: 'write', ...on, cells: [['a'], ['b']] },
    {
      do: 'write',
      ...on,
      cells: [
        ['a', 'b'],
        ['c', { d: 1 }],
      ],
    },
    {
      do: 'write',
      ...on,
      cells: [
        ['a', 'b'],
        ['c', 'x'.repeat(32768)],
      ],
    },
    { do: 'style', ...on, look: { color: 'red' } },
    { do: 'style', ...on, look: { size: 0 } },
    { do: 'style', ...on, look: { lines: { top: 'wavy #000000' } } },
    { do: 'style', ...on, look: { shadow: true } },
    { do: 'likewise', ...on, from: 'C1:C2' },
    { do: 'width', ...on, to: [9] },
    { do: 'width', ...on, to: [9, 300] },
    { do: 'insert', ...on, move: 'up' },
    { do: 'delete', ...on, move: 'down' },
    { do: 'sort', ...on, by: [{ column: 2, down: false }] },
    { do: 'sort', ...on, by: [] },
    { do: 'addSheet', name: 'a/b' },
    { do: 'renameSheet', name: 'Shops', to: "'x" },
    { do: 'addTable', ...on, name: 'two words' },
    { do: 'addTable', ...on, style: 'Table Style' },
    { do: 'addChart', sheet: 'Shops', chart: { ...chart, type: 'radar' } },
    { do: 'addChart', sheet: 'Shops', chart: { ...chart, series: [] } },
    { do: 'addChart', sheet: 'Shops', chart: { ...chart, series: [{ values: 'B2:B9' }] } },
    { do: 'addChart', sheet: 'Shops', chart: { ...chart, width: 1e9 } },
    { do: 'changeChart', sheet: 'Shops', name: 'Chart 1', type: 'radar' },
    { do: 'addRule', ...on, rule: { when: { is: 'pretty' } } },
    { do: 'addRule', ...on, rule: { when: { is: 'largest', count: 0 } } },
    { do: 'addRule', ...on, rule: { when: { is: 'formula', formula: 'A1>0' } } },
    { do: 'removeRule', ...on, id: 7 },
    { do: 'options', ...on, list: [] },
    { do: 'options', ...on, list: ['x'.repeat(256)] },
    { do: 'freeze', sheet: 'Shops', rows: -1, columns: 0 },
    { do: 'filter', ...on, by: [{ column: 5, values: ['x'] }] },
    { do: 'filter', ...on, by: [{ column: 0 }] },
  ])
    assert.throws(() => checkedSteps([step]), /无效/, JSON.stringify(step));
  assert.throws(() => checkedSteps({}), /无效/);
  // What isn't known of a step goes no further.
  assert.deepEqual(checkedSteps([{ ...cells('A1'), script: 'x' }]), [cells('A1')]);
});

test('long ranges are read in parts, and come back as one', async () => {
  const at = (range) => Number(/^A(\d+)/.exec(range)[1]);
  const { asked, run } = helper(({ range }) => {
    const first = at(range);
    const last = Number(/(\d+)$/.exec(range)[1]);
    return {
      values: rows(last - first + 1, 3, (r, c) => (c ? null : first + r)),
      formulas: [[0, 1, `=A${first}`]],
      formats: [
        { range: `A${first}:A${last}`, code: '0' },
        { range: `B${first}:C${last}`, code: 'General' },
      ],
    };
  });
  const { replies, failed } = await run([cells('A2:C45001'), cells('A1:C1')]);
  assert.equal(failed, undefined);
  assert.equal(asked.length > 2, true);
  for (const steps of asked)
    assert.equal(
      steps.reduce((sum, { range }) => {
        const [from, to] = range.match(/\d+/g).map(Number);
        return sum + (to - from + 1) * 3;
      }, 0) <= 60000,
      true,
    );
  const [{ values, formulas, formats }, header] = replies;
  assert.equal(values.length, 45000);
  assert.deepEqual([values[0][0], values[44999][0]], [2, 45001]);
  assert.deepEqual(formulas[0], [0, 1, '=A2']);
  for (const [row, , formula] of formulas) assert.equal(formula, `=A${row + 2}`);
  assert.deepEqual(formats, [
    { range: 'A2:A45001', code: '0' },
    { range: 'B2:C45001', code: 'General' },
  ]);
  assert.deepEqual(header.values, [[1, null, null]]);
});

test('so are looks, and long texts are written in parts', async () => {
  const { asked, run } = helper((step) =>
    step.do === 'looks'
      ? { blocks: [{ range: step.range, look: { bold: false } }], rest: null }
      : {},
  );
  const { replies } = await run([
    { do: 'looks', sheet: 'Shops', range: 'A1:B90000', keys: ['bold'] },
    { do: 'write', sheet: 'Shops', range: 'B1:B90000', cells: rows(90000) },
    { do: 'select', sheet: 'Shops', range: 'A1' },
  ]);
  assert.deepEqual(replies, [{ blocks: [{ range: 'A1:B90000', look: { bold: false } }] }, {}, {}]);
  const written = asked.flat().filter((step) => step.do === 'write');
  assert.equal(written.length > 1, true);
  assert.deepEqual(
    written.flatMap((step) => step.cells),
    rows(90000),
  );
  assert.match(written[1].range, /^B\d+:B\d+$/);
});

test('a helper whose time is up is asked for the rest', async () => {
  const { asked, run } = helper(({ range }) => ({ values: [[range]] }), { most: 2 });
  const { replies, failed } = await run(['A1', 'A2', 'A3', 'A4', 'A5'].map((one) => cells(one)));
  assert.equal(failed, undefined);
  assert.deepEqual(
    replies.map(({ values }) => values[0][0]),
    ['A1', 'A2', 'A3', 'A4', 'A5'],
  );
  assert.deepEqual(
    asked.map((steps) => steps.length),
    [5, 3, 1],
  );
});

test('and so for the rest of one step', async () => {
  const { asked, run } = helper((step) => {
    if (step.range === 'A1:C2')
      return step.do === 'cells'
        ? {
            values: rows(2, 3),
            formulas: [],
            formats: [{ range: 'A1:A2', code: '0' }],
            rest: ['B1:C1', 'B2:C2'],
          }
        : { blocks: [{ range: 'A1', look: { bold: true } }], rest: ['A2', 'B1:C2'] };
    const look = step.keys[0] === 'number' ? { number: 'General' } : { bold: false };
    return { blocks: [{ range: step.range, look }], rest: null };
  });
  const { replies } = await run([
    cells('A1:C2'),
    { do: 'looks', sheet: 'Shops', range: 'A1:C2', keys: ['bold'] },
  ]);
  assert.deepEqual(replies, [
    {
      ...{ values: rows(2, 3), formulas: [] },
      formats: [
        { range: 'A1:A2', code: '0' },
        { range: 'B1:C2', code: 'General' },
      ],
    },
    {
      blocks: [
        { range: 'A1', look: { bold: true } },
        { range: 'A2', look: { bold: false } },
        { range: 'B1:C2', look: { bold: false } },
      ],
    },
  ]);
  assert.deepEqual(asked.flat().slice(2, 4), [
    { do: 'looks', sheet: 'Shops', range: 'B1:C1', keys: ['number'] },
    { do: 'looks', sheet: 'Shops', range: 'B2:C2', keys: ['number'] },
  ]);
});

test('an outline stays with its block', async () => {
  const thin = 'thin #000000';
  const lines = { top: thin, bottom: thin, left: thin, right: thin };
  const { run } = helper(({ range }) => ({
    blocks: [
      { range, look: { lines: { ...lines, rows: 'none' } } },
      { range: range.replace(/A/g, 'B'), look: { lines } },
    ],
  }));
  const { replies } = await run([
    { do: 'looks', sheet: 'Shops', range: 'A1:A120000', keys: ['lines'] },
  ]);
  assert.deepEqual(
    replies[0].blocks.map(({ range }) => range),
    ['A1:A60000', 'B1:B120000', 'A60001:A120000'],
  );
});

test('cells with too much in them for one answer are read in halves', async () => {
  const { asked, run } = helper(({ range }) => {
    const [from, to] = range.match(/\d+/g).map(Number);
    return to - from > 2 ? { long: true } : { values: rows(to - from + 1, 1, (r) => from + r) };
  });
  const { replies } = await run([cells('A1:A8'), cells('A1:A2')]);
  assert.deepEqual(replies[0].values.flat(), [1, 2, 3, 4, 5, 6, 7, 8]);
  assert.deepEqual(replies[1].values.flat(), [1, 2]);
  assert.equal(asked.length, 4);
  // One that can't be cut any more ends it, and doesn't go round for ever.
  const single = helper(() => ({ long: true }));
  assert.match((await single.run([cells('A1:Z1')])).failed, /内容过长/);
});

test('it stops where Excel refuses, and says what is done', async () => {
  const { run } = helper((step) => (step.range === 'A3' ? 'Excel 没有接受这项改动。' : {}));
  assert.deepEqual(await run(['A1', 'A2', 'A3', 'A4'].map((one) => cells(one))), {
    replies: [{}, {}],
    failed: 'Excel 没有接受这项改动。',
  });
  // Of a long one that stops halfway, nothing counts as done.
  const long = helper((step) => (/^B1:/.test(step.range) ? {} : 'Excel 没有接受这项改动。'));
  assert.deepEqual(
    await long.run([{ do: 'write', sheet: 'Shops', range: 'B1:B90000', cells: rows(90000) }]),
    { replies: [], failed: 'Excel 没有接受这项改动。' },
  );
});

test('a helper that gives up is an error at first, and later the end of what was done', async () => {
  let calls = 0;
  const office = async (_, { steps }) => {
    if (++calls === 2) throw Error('Office 未响应。');
    return { replies: steps.slice(0, 1).map(() => ({})), failed: null };
  };
  const steps = [cells('A1'), cells('A2')];
  assert.deepEqual(await carryOut(office, {}, steps), {
    replies: [{}],
    failed: 'Office 未响应。',
  });
  calls = 1;
  await assert.rejects(carryOut(office, {}, steps), /未响应/);
  // One that does nothing at all isn't asked again and again.
  const idle = async () => ({ replies: [], failed: null });
  assert.match((await carryOut(idle, {}, steps)).failed, /没有完成/);
});

/** A window beside Excel, where workbooks can be saved under another name. */
function excel(open) {
  const calls = [];
  const state = { open, front: open[0] };
  const session = createOfficeSession('excel', '/tmp', {
    run: async (_, { op, guard, steps }) => {
      calls.push({ op, guard, steps });
      const key = state.front.key;
      if (op === 'workbook')
        return {
          guard: key,
          open: state.open.map((one) => one.key),
          info: { name: key, sheets: state.front.sheets.map((name) => ({ name })) },
        };
      if (guard !== key) throw Error('当前是另一个工作簿，没有改动。请回到原来的工作簿再试。');
      return { replies: steps.map(() => ({})), failed: null };
    },
  });
  const look = async () => (await session.invoke('workbook')).value;
  return { calls, look, session, state };
}

test('a workbook has an id of its own, and steps reach no other one', async () => {
  const shop = { key: 'Shop.xlsx', sheets: ['Shops'] };
  const other = { key: 'Other.xlsx', sheets: ['Shops'] };
  const { calls, look, session, state } = excel([shop, other]);
  const first = await look();
  assert.deepEqual(Object.keys(first).sort(), ['id', 'name', 'sheets']);
  state.front = other;
  const second = await look();
  assert.notEqual(first.id, second.id);
  state.front = shop;
  assert.equal((await look()).id, first.id);
  const run = (id, steps = [cells('A1')]) => session.invoke('workbookRun', { id, steps });
  assert.deepEqual(await run(first.id), { ok: true, value: { replies: [{}] } });
  assert.deepEqual(calls.at(-1), { op: 'workbookRun', guard: 'Shop.xlsx', steps: [cells('A1')] });
  assert.match((await run(second.id)).message, /另一个工作簿/);
  for (const [id, steps] of [
    ['made up', [cells('A1')]],
    [first.id, [{ do: 'run' }]],
  ]) {
    const { length } = calls;
    assert.match((await run(id, steps)).message, /无效/);
    assert.equal(calls.length, length);
  }
});

test('a workbook that is saved under another name is still the same', async () => {
  const book = { key: 'Book1', sheets: ['Sheet1', 'Budget'] };
  const { look, session, state } = excel([book]);
  const { id } = await look();
  book.key = 'Budget.xlsx';
  assert.equal((await look()).id, id);
  assert.equal((await session.invoke('workbookRun', { id, steps: [cells('A1')] })).ok, true);
  // A copy that is opened beside it is another one, also once the first one is closed. So is one
  // with other sheets.
  const copy = { key: 'Copy.xlsx', sheets: [...book.sheets] };
  state.open = [book, copy];
  await look();
  state.open = [copy];
  state.front = copy;
  assert.notEqual((await look()).id, id);
  const next = { key: 'Next.xlsx', sheets: ['Sheet1'] };
  state.open = [next];
  state.front = next;
  assert.notEqual((await look()).id, id);
});

test('only Excel has a workbook', async () => {
  const session = createOfficeSession('word', '/tmp', { run: async () => ({}) });
  assert.match((await session.invoke('workbook')).message, /写入位置已过期|不适用/);
});
