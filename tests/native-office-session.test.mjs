import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import { mkdtemp, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { runInNewContext } from 'node:vm';
import { createOfficeSession, fileOf } from '../offline/app/office-session.mjs';
import { reportRtf } from '../offline/app/report.mjs';

test('Mac PowerPoint uses all indexed slide range members and never substitutes the active slide for a multi-selection', () => {
  const script = readFileSync(new URL('../offline/mac/office-mac.js', import.meta.url), 'utf8');
  const selected = runInNewContext(script + '\npptSelectedSlideIds', { ObjC: { import() {} } });
  const win = {
    view: { slide: { slideID: () => 99 } },
    selection: {
      selectionType: () => 'selection type slides',
      slideRange: { slides: [{ slideID: () => 257 }, { slideID: () => 258 }] },
    },
  };
  assert.deepEqual(Array.from(selected(win)), ['257', '258']);
  win.selection.slideRange.slides.pop();
  assert.deepEqual(Array.from(selected(win)), ['257']);
  win.selection.selectionType = () => 'selection type none';
  assert.deepEqual(Array.from(selected(win)), []);
  win.selection.selectionType = () => 'selection type shapes';
  win.selection.slideRange.slides = [];
  assert.deepEqual(Array.from(selected(win)), ['99']);
});

test('Mac editing and inserting read real master dimensions for both selected slides and the whole presentation', () => {
  const script = readFileSync(new URL('../offline/mac/office-mac.js', import.meta.url), 'utf8');
  const request = runInNewContext(script + '\npowerpoint', { ObjC: { import() {} } });
  const slide = { slideID: () => 257, shapes: [] };
  const slides = Object.assign([slide], { slideID: () => [257] });
  const doc = { name: () => 'QA', slides, slideMaster: {} };
  const app = {
    activePresentation: doc,
    activeWindow: {
      selection: {
        selectionType: () => 'selection type slides',
        slideRange: { slides },
      },
    },
  };
  const readSize = (scope) => request(app, { op: 'presentation', scope }).snapshot.size;
  for (const [width, height] of [
    [960, 540],
    [720, 540],
    [540.5, 811.25],
  ]) {
    doc.slideMaster = { width: () => width, height: () => height };
    for (const size of [
      readSize('all'),
      readSize('selected'),
      request(app, { op: 'presentationTarget', position: 'selected' }).target.size,
    ]) {
      assert.equal(size.width, width);
      assert.equal(size.height, height);
    }
  }
  for (const invalid of [
    () => 0,
    () => NaN,
    () => {
      throw Error('unavailable');
    },
  ]) {
    doc.slideMaster = { width: () => 960, height: invalid };
    assert.equal(readSize('selected'), null);
    assert.throws(() => request(app, { op: 'presentationTarget' }), /页面尺寸/);
  }
});

test('Mac PowerPoint writes to the reviewed presentation if the active window switches during an edit', () => {
  const script = readFileSync(new URL('../offline/mac/office-mac.js', import.meta.url), 'utf8');
  const edit = runInNewContext(
    script + '\n((app, request, read) => { pptSnapshot = read; return powerpoint(app, request); })',
    { ObjC: { import() {} } },
  );
  const presentation = (name) => ({
    name: () => name,
    fullName: () => name,
    slides: [{ shapes: [{ textFrame: { textRange: { content: () => '原文' } } }] }],
  });
  const reviewed = presentation('reviewed.pptx');
  const other = presentation('other.pptx');
  const app = {
    // PowerPoint JXA specifiers resolve the active document at the time of use.
    activePresentation: other,
    presentations: { byName: (name) => (name === reviewed.name() ? reviewed : other) },
  };
  const guard = [reviewed.name(), reviewed.fullName()];
  const snapshot = { scope: 'selected', slides: [{ id: '2', index: 0, shapes: [{ id: '1' }] }] };
  edit(
    app,
    {
      op: 'edit',
      guard,
      snapshot,
      proposal: { changes: [{ slideId: '2', shapeId: '1', text: '新文字' }] },
    },
    () => ({ guard, snapshot }),
  );
  assert.equal(reviewed.slides[0].shapes[0].textFrame.textRange.content, '新文字');
  assert.equal(other.slides[0].shapes[0].textFrame.textRange.content(), '原文');
});

test('Mac Word inserts into the new collapsed range and never into the original selection', () => {
  const script = readFileSync(new URL('../offline/mac/office-mac.js', import.meta.url), 'utf8');
  const word = runInNewContext(script + '\nword', { ObjC: { import() {} } });
  const originalRange = { content: '原有段落' };
  const collapsed = { startOfContent: () => 12, endOfContent: () => 12, content: '' };
  const doc = { name: () => '合成文档', fullName: () => '合成文档.docx' };
  const selection = {
    textObject: originalRange,
    content: () => originalRange.content,
    selectionStart: () => 8,
    selectionEnd: () => 12,
    storyType: () => 'main story',
  };
  const app = {
    activeDocument: doc,
    selection,
    collapseRange: (range) => {
      assert.equal(range, originalRange);
      return collapsed;
    },
  };
  const { guard } = word(app, { op: 'target', kind: 'insert' });
  word(app, { op: 'write', kind: 'insert', guard, value: '插入内容' });
  assert.equal(collapsed.content, '插入内容');
  assert.equal(originalRange.content, '原有段落');
  collapsed.startOfContent = () => 8;
  assert.throws(
    () => word(app, { op: 'write', kind: 'insert', guard, value: '错误目标' }),
    /插入位置/,
  );
  assert.equal(collapsed.content, '插入内容');
});

test('native writes are host-bound, single-use, and use the original target guard', async () => {
  const calls = [];
  const run = async (_root, q) => {
    calls.push(q);
    if (q.op === 'target')
      return {
        guard: { document: 'a', position: 8 },
        text: 'before',
        label: 'Word',
        writable: true,
      };
  };
  const session = createOfficeSession('word', '.', { run });
  assert.equal((await session.invoke('target', { kind: 'formula' })).ok, false);
  const { value } = await session.invoke('target', { kind: 'insert' });
  assert.equal(value.guard, undefined);
  assert.equal((await session.invoke('write', { token: value.token, value: 'approved' })).ok, true);
  assert.deepEqual(calls[1], {
    host: 'word',
    op: 'write',
    kind: 'insert',
    guard: { document: 'a', position: 8 },
    value: 'approved',
  });
  assert.equal((await session.invoke('write', { token: value.token, value: 'again' })).ok, false);
  session.close();
  assert.equal((await session.invoke('selection')).ok, false);
});

test('an expired write target sends the request box back to Send', async () => {
  // PowerPoint's Apply and insert are shared with More tools, which reads slides before writing:
  // they keep its wording, and the box rewords them. Outline slides come from the box alone.
  for (const [host, action, message] of [
    ['word', 'write', '写入位置已过期。请重新选中内容后再发送。'],
    ['excel', 'write', '写入位置已过期。请重新选中内容后再发送。'],
    ['powerpoint', 'write', '写入位置已过期。请重新选中内容后再发送。'],
    ['powerpoint', 'edit', '写入位置已过期，请重新读取。'],
    ['powerpoint', 'append', '写入位置已过期，请重新读取。'],
  ]) {
    const session = createOfficeSession(host, '.', {
      run: async () => assert.fail('an expired target must not reach Office'),
    });
    assert.deepEqual(await session.invoke(action, { token: 'expired', value: 'x' }), {
      ok: false,
      message,
    });
    session.close();
  }
});
test('reading a structured range grants no replacement capability', async () => {
  const session = createOfficeSession('word', '.', {
    run: async () => ({ guard: {}, text: 'table', writable: false }),
  });
  const { value } = await session.invoke('selection');
  assert.equal((await session.invoke('write', { token: value.token, value: 'replace' })).ok, false);
});

for (const kind of ['replace', 'insert']) {
  test(`native Word ${kind} imports only generated Word markup at the confirmed target`, async () => {
    const guard = { document: 'synthetic.docx', start: 8, end: 12 };
    let path;
    const session = createOfficeSession('word', '.', {
      run: async (_root, request) => {
        if (request.op === 'target' || request.op === 'selection')
          return { guard, text: '旧文', writable: true };
        assert.equal(request.op, 'write');
        assert.equal(request.kind, kind);
        assert.equal(request.block, true);
        assert.deepEqual(request.guard, guard);
        assert.equal(request.value, undefined);
        path = request.file;
        const html = readFileSync(path, 'utf8');
        assert.equal(html.charCodeAt(0), 0xfeff);
        assert.match(html, /charset=["']?utf-8/i);
        assert.match(html, /<h2\b[^>]*>季度进展<\/h2>/);
        assert.match(html, /<strong\b[^>]*>已完成<\/strong>/);
        assert.doesNotMatch(html, /<img\b|## 季度进展|\*\*已完成\*\*/i);
      },
    });
    const { value: target } = await session.invoke(kind === 'replace' ? 'selection' : 'target', {
      kind,
    });
    const reply = await session.invoke('write', {
      token: target.token,
      value: '## 季度进展\n\n- **已完成**\n- ![示意图](https://example.invalid/img)',
    });
    assert.equal(reply.ok, true, reply.message);
    assert.equal(existsSync(path), false);
    session.close();
  });
}

test('native Word removes the temporary Markdown import after a rejected write', async () => {
  let path;
  const session = createOfficeSession('word', '.', {
    run: async (_root, request) => {
      if (request.op === 'selection') return { guard: {}, text: '原文', writable: true };
      path = request.file;
      assert.ok(existsSync(path));
      throw Error('选区已变化');
    },
  });
  const { value: target } = await session.invoke('selection');
  const reply = await session.invoke('write', { token: target.token, value: '# 新标题' });
  assert.deepEqual(reply, { ok: false, message: '选区已变化' });
  assert.equal(existsSync(path), false);
  session.close();
});

test('native Word sends an inline replacement without adding a paragraph', async () => {
  const session = createOfficeSession('word', '.', {
    run: async (_root, request) => {
      if (request.op === 'selection') return { guard: {}, text: '原词', writable: true };
      assert.equal(request.block, false);
      const html = readFileSync(request.file, 'utf8');
      assert.match(html, /<body><strong>新词<\/strong><\/body>/);
    },
  });
  const { value: target } = await session.invoke('selection');
  const reply = await session.invoke('write', { token: target.token, value: '**新词**' });
  assert.equal(reply.ok, true, reply.message);
  session.close();
});

function deckBytes() {
  const bytes = Buffer.alloc(22);
  bytes.writeUInt32LE(0x04034b50);
  return bytes;
}

test('native slide insertion uses a separate document target without reading a selection', async () => {
  const calls = [];
  const guard = { name: '合成演示稿.pptx', window: '123' };
  const target = { slideIds: ['256', '257'], size: { width: 960, height: 540 } };
  const backgrounds = [
    { kind: 'solid', color: '#FAFBFE' },
    null,
    { kind: 'gradient', from: '#18262D', to: '#2447A8' },
  ];
  let importedFile;
  const session = createOfficeSession('powerpoint', '.', {
    importDirectory: tmpdir(),
    run: async (_root, q) => {
      calls.push(q);
      if (q.op === 'presentationTarget') return { guard, target };
      assert.equal(q.op, 'append');
      assert.deepEqual(q.guard, guard);
      assert.deepEqual(q.target, target);
      assert.equal(q.snapshot, undefined);
      assert.equal(q.count, 3);
      assert.deepEqual(q.backgrounds, backgrounds);
      importedFile = q.file;
      assert.deepEqual(readFileSync(q.file), deckBytes());
    },
  });
  const prepared = await session.invoke('presentationTarget');
  assert.equal(prepared.ok, true);
  assert.deepEqual(prepared.value.target, target);
  assert.equal(prepared.value.guard, undefined);
  assert.equal(
    (await session.invoke('edit', { token: prepared.value.token, proposal: {} })).ok,
    false,
  );
  const append = {
    ...{ token: prepared.value.token, base64: deckBytes().toString('base64') },
    ...{ count: 3, backgrounds },
  };
  // One for each slide, and only what a slide can be given again.
  const [page] = backgrounds;
  for (const wrong of [
    [page],
    [page, page, { kind: 'solid', color: 'red' }],
    [page, page, { kind: 'gradient', from: '#18262D' }],
    [page, page, { kind: 'image', imageId: '1' }],
    [page, page, undefined],
    { length: 3 },
  ])
    assert.equal(
      (await session.invoke('append', { ...append, backgrounds: wrong })).message,
      '新页的背景无效。',
    );
  assert.equal((await session.invoke('append', append)).ok, true);
  assert.deepEqual(
    calls.map((q) => q.op),
    ['presentationTarget', 'append'],
  );
  assert.equal(existsSync(importedFile), false);
  assert.equal((await session.invoke('append', append)).ok, false);
});

test('the slides of an edit can be edited again, and a page goes on from the ones after it', async () => {
  for (const change of ['none', 'document', 'selection', 'closed']) {
    let edits = 0;
    const session = createOfficeSession('powerpoint', '.', {
      run: async (_root, q) => {
        if (q.op === 'edit') {
          edits++;
          return;
        }
        assert.equal(q.op, 'presentation');
        if (edits && change === 'closed') throw Error('Document closed');
        const [id = edits && change === 'selection' ? '2' : '1'] = q.ids ?? [];
        return {
          guard: { doc: edits && change === 'document' ? 'private-b.pptx' : 'private-a.pptx' },
          snapshot: {
            scope: q.scope,
            slideIds: ['1', '2'],
            slides: [{ id, title: String(edits) }],
          },
        };
      },
    });
    const { value: first } = await session.invoke('presentation', { scope: 'selected' });
    const apply = (token) =>
      session.invoke('edit', { token, proposal: { changes: [] }, refresh: true });
    const second = await apply(first.token);
    assert.equal(second.ok, true);
    assert.equal(edits, 1);
    if (change === 'none') {
      assert.equal(second.value.snapshot.slides[0].title, '1');
      assert.equal(second.value.documentId, first.documentId);
      assert.notEqual(second.value.token, first.token);
      assert.equal((await apply(second.value.token)).ok, true);
      // A card applies more of its changes, or the same ones again, to the slides it was read
      // from. The helper checks each time that they are still in front.
      assert.equal((await apply(first.token)).ok, true);
      assert.equal(edits, 3);
    } else {
      // Nothing to go on with: only, for the same document, what the slide is like now.
      assert.equal(second.value.token, undefined);
      assert.deepEqual(second.value.left, []);
      assert.equal(second.value.after?.slides[0].id, change === 'selection' ? '1' : undefined);
      if (change === 'document') {
        const other = await session.invoke('presentation', { scope: 'selected' });
        assert.notEqual(other.value.documentId, first.documentId);
        assert.equal(JSON.stringify(other).includes('private-'), false);
      }
    }
  }
});

test('an edit says what the helper left out, and what the slides are like by then', async () => {
  const left = [{ slideId: '1', shapeId: '4', why: 'refused' }];
  for (const elsewhere of [false, true]) {
    const calls = [];
    const session = createOfficeSession('powerpoint', '.', {
      run: async (_root, q) => {
        calls.push(q);
        if (q.op === 'edit') return { left };
        const [id = elsewhere && calls.length > 1 ? '2' : '1'] = q.ids ?? [];
        return {
          guard: { doc: 'a.pptx' },
          snapshot: { scope: q.scope, slideIds: ['1', '2'], slides: [{ id }] },
        };
      },
    });
    const { token } = (await session.invoke('presentation', { scope: 'selected' })).value;
    const proposal = {
      changes: [
        { slideId: '1', shapeId: '3', bold: true },
        { slideId: '1', shapeId: '4', bold: true },
      ],
    };
    const { value } = await session.invoke('edit', { token, proposal, refresh: true });
    assert.deepEqual(value.left, left);
    if (elsewhere) {
      // Another slide is selected: the edited one is read by ID, only to look at.
      const { scope, ids } = calls.at(-1);
      assert.deepEqual([scope, ids], ['all', ['1']]);
      assert.equal(value.after.slides[0].id, '1');
      assert.equal(value.token, undefined);
    } else {
      assert.equal(value.snapshot.slides[0].id, '1');
      assert.equal((await session.invoke('edit', { token: value.token, proposal })).ok, true);
    }
  }
});

test('an edit of which PowerPoint took nothing can be tried again', async () => {
  const changes = [{ slideId: '1', shapeId: '3', bold: true }];
  let refuses = true;
  const session = createOfficeSession('powerpoint', '.', {
    run: async (_root, q) => {
      if (q.op !== 'edit')
        return {
          guard: { doc: 'a.pptx' },
          snapshot: { scope: 'selected', slideIds: ['1'], slides: [{ id: '1' }] },
        };
      return { left: refuses ? [{ slideId: '1', shapeId: '3', why: 'refused' }] : [] };
    },
  });
  const { token } = (await session.invoke('presentation', { scope: 'selected' })).value;
  const edit = () => session.invoke('edit', { token, proposal: { changes }, refresh: true });
  const { value } = await edit();
  assert.deepEqual(value, { left: [{ slideId: '1', shapeId: '3', why: 'refused' }] });
  refuses = false;
  assert.equal((await edit()).ok, true);
});

// A deck that is too much for one helper: 30 slides of 20 objects. `calls` is what it was asked.
function largeDeck({ fail } = {}) {
  const ids = Array.from({ length: 30 }, (_, i) => String(i + 1));
  const guard = { doc: 'large.pptx' };
  const shapes = Array.from({ length: 20 }, (_, n) => ({ id: String(n + 1), bold: false }));
  const state = Object.fromEntries(ids.map((id) => [id, structuredClone(shapes)]));
  const calls = [];
  const run = async (_root, q) => {
    calls.push(q);
    if (fail?.(q, calls)) throw Error(fail(q, calls));
    if (q.op === 'edit') {
      for (const { slideId, shapeId, bold } of q.proposal.changes)
        state[slideId][Number(shapeId) - 1].bold = bold;
      return { left: [] };
    }
    const snapshot = { scope: q.scope, slideIds: ids, selectedShapeIds: [], size: null };
    if (!q.ids) return { guard, sizes: ids.map((id) => ({ id, objects: 20 })), snapshot };
    assert.deepEqual(q.guard, guard);
    const slides = q.ids.map((id) => ({ id, shapes: structuredClone(state[id]) }));
    return { guard, snapshot: { ...snapshot, slides, skipped: 1 } };
  };
  return { ids, calls, state, session: createOfficeSession('powerpoint', '.', { run }) };
}
const objectsIn = ({ snapshot, ids }) =>
  ids ? ids.length * 20 : snapshot.slides.reduce((n, slide) => n + slide.shapes.length, 0);

test('a deck too large for one helper is read in groups of slides', async () => {
  const { ids, calls, session } = largeDeck();
  const { value } = await session.invoke('presentation', { scope: 'all' });
  assert.deepEqual(
    value.snapshot.slides.map((slide) => slide.id),
    ids,
  );
  assert.equal(value.snapshot.slides[29].shapes.length, 20);
  assert.equal(value.snapshot.skipped, calls.length - 1);
  assert.equal(value.sizes, undefined);
  assert.ok(calls.length > 3);
  for (const call of calls.slice(1)) assert.ok(objectsIn(call) <= 200);
});

test('and is edited in groups, only where it changes', async () => {
  const { ids, calls, state, session } = largeDeck();
  const { token } = (await session.invoke('presentation', { scope: 'all' })).value;
  const changed = ids.filter((id) => Number(id) % 2);
  const changes = changed.flatMap((slideId) =>
    ['1', '2'].map((shapeId) => ({ slideId, shapeId, bold: true })),
  );
  const actions = [
    { kind: 'background', slideId: '1', fill: { kind: 'reference', sourceId: '30' } },
  ];
  calls.length = 0;
  const { ok, value } = await session.invoke('edit', {
    token,
    proposal: { summary: '', changes, actions, slideOrder: ids },
    refresh: true,
  });
  assert.equal(ok, true);
  assert.deepEqual(value.left, []);
  assert.ok(changed.every((id) => state[id][0].bold && state[id][1].bold && !state[id][2].bold));
  const edits = calls.filter((q) => q.op === 'edit');
  assert.ok(edits.length > 1);
  assert.deepEqual(
    edits.flatMap((q) => q.proposal.changes),
    changes,
  );
  // The new order goes first and once, and a background's model slide goes with it.
  assert.deepEqual(
    edits.map((q) => q.proposal.slideOrder),
    [ids, ...edits.slice(1).map(() => undefined)],
  );
  assert.ok(edits[0].snapshot.slides.some((slide) => slide.id === '30'));
  assert.ok(edits.every((q) => objectsIn(q) <= 220));
  // What became of the changes is read on the slides they were for.
  assert.deepEqual(
    value.after.slides.map((slide) => slide.id),
    changed,
  );
  assert.equal(value.after.slides[0].shapes[0].bold, true);
  assert.equal(value.token, undefined);
});

test('a group that fails after others were written is judged by what is there', async () => {
  for (const [fail, readable] of [
    [(q, calls) => q.op === 'edit' && calls.filter((c) => c.op === 'edit').length > 1, true],
    [(_q, calls) => calls.filter((c) => c.op === 'edit').length > 1, false],
  ]) {
    const { ids, session } = largeDeck({ fail: (...args) => fail(...args) && 'Office 未响应。' });
    const { token } = (await session.invoke('presentation', { scope: 'all' })).value;
    const changes = ids.map((slideId) => ({ slideId, shapeId: '1', bold: true }));
    const { ok, value } = await session.invoke('edit', {
      token,
      proposal: { summary: '', changes },
      refresh: true,
    });
    assert.equal(ok, true);
    if (readable) {
      // The page compares: what isn't there wasn't applied.
      assert.deepEqual(value.left, []);
      assert.equal(value.after.slides.filter((slide) => slide.shapes[0].bold).length, 9);
    } else {
      assert.equal(value.after, undefined);
      assert.equal(value.left.length, 21);
      assert.ok(value.left.every(({ why }) => why === 'refused'));
    }
  }
});

test('nothing is written when the first group can’t be', async () => {
  const { ids, session } = largeDeck({
    fail: (q) => q.op === 'edit' && '文档、选区或内容已变化，请重新读取。',
  });
  const { token } = (await session.invoke('presentation', { scope: 'all' })).value;
  const changes = ids.map((slideId) => ({ slideId, shapeId: '1', bold: true }));
  assert.deepEqual(await session.invoke('edit', { token, proposal: { summary: '', changes } }), {
    ok: false,
    message: '文档、选区或内容已变化，请重新读取。',
  });
});

test('a group whose words were all edited since doesn’t stop the others', async () => {
  const CHANGED = '页面或内容已变化，尚未应用改动。请重新读取并生成方案。';
  let all = false;
  const { ids, session } = largeDeck({
    fail: (q) =>
      q.op === 'edit' && (all || q.proposal.changes.some((c) => c.slideId === '1')) && CHANGED,
  });
  const { token } = (await session.invoke('presentation', { scope: 'all' })).value;
  const changes = ids.map((slideId) => ({ slideId, shapeId: '1', bold: true }));
  const edit = () => session.invoke('edit', { token, proposal: { summary: '', changes } });
  const { value } = await edit();
  assert.equal(value.left.length, 9);
  assert.ok(value.left.every(({ why }) => why === 'changed'));
  // When that is so everywhere, nothing was written, and it is said as for one group.
  all = true;
  assert.deepEqual(await edit(), { ok: false, message: CHANGED });
});

test('a presentation is known again after another was in front', async () => {
  let front = 'private-a.pptx';
  const session = createOfficeSession('powerpoint', '.', {
    run: async () => ({
      guard: { doc: front },
      snapshot: { scope: 'selected', slideIds: ['1'], slides: [{ id: '1' }] },
    }),
  });
  const read = async (doc) => {
    front = doc;
    return (await session.invoke('presentation', { scope: 'selected' })).value.documentId;
  };
  const first = await read('private-a.pptx');
  const other = await read('private-b.pptx');
  assert.notEqual(other, first);
  // Slides made from the first can still go into it.
  assert.equal(await read('private-a.pptx'), first);
  assert.equal(await read('private-b.pptx'), other);
});

test('a place to insert says which presentation it is in', async () => {
  let front = 'private-a.pptx';
  const session = createOfficeSession('powerpoint', '.', {
    run: async (_root, { op }) => ({
      guard: { doc: front },
      ...(op === 'presentation'
        ? { snapshot: { scope: 'selected', slideIds: ['1'], slides: [{ id: '1' }] } }
        : { target: { slideIds: ['1'], size: { width: 960, height: 540 } } }),
    }),
  });
  const read = (await session.invoke('presentation', { scope: 'selected' })).value;
  const place = async () => (await session.invoke('presentationTarget')).value;
  assert.equal((await place()).documentId, read.documentId);
  // Slides of another presentation can have the same numbers.
  front = 'private-b.pptx';
  const other = await place();
  assert.deepEqual(other.target.slideIds, ['1']);
  assert.notEqual(other.documentId, read.documentId);
  assert.equal(JSON.stringify(other).includes('private-'), false);
});

test('a selected insertion token pins one page and can never become an end insertion', async () => {
  const target = {
    slideIds: ['1', '2', '3', '4', '5'],
    size: { width: 960, height: 540 },
    afterSlideId: '2',
  };
  const calls = [];
  const session = createOfficeSession('powerpoint', '.', {
    importDirectory: tmpdir(),
    run: async (_root, q) => {
      calls.push(q);
      if (q.op === 'presentationTarget') {
        assert.equal(q.position, 'selected');
        return { guard: ['fixture'], target };
      }
    },
  });
  const { value } = await session.invoke('presentationTarget', { position: 'selected' });
  const data = { token: value.token, count: 2, base64: deckBytes().toString('base64') };
  assert.equal((await session.invoke('append', { ...data, afterSlideId: '5' })).ok, false);
  assert.equal(calls.length, 1);
  assert.equal((await session.invoke('append', data)).ok, true);
  assert.equal(calls[1].afterSlideId, '2');
  assert.equal(existsSync(calls[1].file), false);
  delete target.afterSlideId;
  assert.equal((await session.invoke('presentationTarget', { position: 'selected' })).ok, false);
  session.close();
});

test('what a read left out is asked for the slides of that read, and leaves it as it was', async () => {
  const calls = [];
  const snapshot = {
    scope: 'selected',
    slides: [{ id: '2' }, { id: '3' }],
    slideIds: ['1', '2', '3'],
  };
  const details = { tables: [{ slideId: '2', shapeId: '4', rows: [['季度', '营收']] }] };
  const run = async (_root, q) => {
    calls.push(q);
    if (q.op === 'presentation') return { guard: ['deck.pptx'], snapshot };
    if (q.op === 'presentationTarget') return { guard: ['deck.pptx'], target: { slideIds: ['2'] } };
    if (q.op === 'presentationDetails') return details;
    if (q.op === 'edit') return null;
    assert.fail('nothing else may reach Office');
  };
  const session = createOfficeSession('powerpoint', '.', { run });
  const { value: read } = await session.invoke('presentation', { scope: 'selected' });
  const ask = (data) => session.invoke('presentationDetails', { token: read.token, ...data });
  assert.deepEqual(await ask({ ids: ['2'] }), { ok: true, value: details });
  assert.deepEqual(calls[1], {
    host: 'powerpoint',
    op: 'presentationDetails',
    guard: ['deck.pptx'],
    ids: ['2'],
  });
  await ask({ ids: ['2'], notes: true, other: 1 });
  assert.deepEqual(calls[2], { ...calls[1], notes: true });
  // Only slides of that read, and no more than one request may make again.
  for (const ids of [undefined, '2', [], ['1'], ['2', 'x'], ['2', '3', '2', '3', '2', '3']])
    assert.equal((await ask({ ids })).ok, false);
  const { value: target } = await session.invoke('presentationTarget');
  assert.equal((await ask({ token: target.token, ids: ['2'] })).ok, false);
  assert.equal((await ask({ token: 'gone', ids: ['2'] })).ok, false);
  assert.equal(calls.filter(({ op }) => op === 'presentationDetails').length, 2);
  // The read is still good for a change.
  const proposal = { summary: '', changes: [] };
  assert.equal((await session.invoke('edit', { token: read.token, proposal })).ok, true);
  for (const host of ['word', 'excel']) {
    const other = createOfficeSession(host, '.', { run });
    assert.equal((await other.invoke('presentationDetails', { ids: ['2'] })).ok, false);
  }
});

test('native slide insertion rejects edit snapshots, other hosts and invalid counts before writing', async () => {
  const calls = [];
  const run = async (_root, q) => {
    calls.push(q);
    if (q.op === 'presentation') return { guard: {}, snapshot: {} };
    if (q.op === 'presentationTarget')
      return { guard: {}, target: { slideIds: [], size: { width: 720, height: 540 } } };
    assert.fail('invalid insertion must not reach Office');
  };
  const session = createOfficeSession('powerpoint', '.', {
    importDirectory: tmpdir(),
    run,
  });
  const snapshot = await session.invoke('presentation', { scope: 'selected' });
  assert.equal(
    (
      await session.invoke('append', {
        token: snapshot.value.token,
        base64: deckBytes().toString('base64'),
        count: 1,
      })
    ).ok,
    false,
  );
  const target = await session.invoke('presentationTarget');
  for (const count of [0, -1, 1.5, undefined])
    assert.equal(
      (
        await session.invoke('append', {
          token: target.value.token,
          base64: deckBytes().toString('base64'),
          count,
        })
      ).ok,
      false,
    );
  for (const host of ['word', 'excel']) {
    const other = createOfficeSession(host, '.', { run });
    assert.equal((await other.invoke('presentationTarget')).ok, false);
  }
  assert.deepEqual(
    calls.map((q) => q.op),
    ['presentation', 'presentationTarget'],
  );
});
test('native Word reports escape markup, preserve Chinese and contain real RTF table rows', () => {
  const output = reportRtf({
    title: '指标{A}',
    sections: [
      {
        heading: '阶段',
        paragraphs: ['a\\b'],
        bullets: ['检验'],
        table: { headers: ['编号'], rows: [['42']] },
      },
    ],
  });
  assert.match(output, /\\trowd/);
  assert.ok(output.includes('\\{A\\}'));
  assert.ok(output.includes('a\\\\b'));
  assert.match(output, /\\u-?\d+\?/);
});

// The assistant works on the whole deck. Where that takes long to read, it reads it quickly.
function quickDeck({ slides = 12, objects = 3, limit = Infinity } = {}) {
  const ids = Array.from({ length: slides }, (_, i) => String(i + 1));
  const guard = { doc: 'deck.pptx' };
  const texts = Object.fromEntries(ids.map((id) => [id, `Text ${id}`]));
  const calls = [];
  const slide = (id, brief) => ({
    id,
    title: texts[id],
    ...(brief && { brief }),
    shapes: Array.from({ length: objects }, (_, n) => ({
      id: String(n + 1),
      text: texts[id],
      ...(!brief && { font: { size: 18 } }),
    })),
  });
  const run = async (_root, q) => {
    calls.push(q);
    if (q.guard) assert.deepEqual(q.guard, guard);
    if (q.op === 'edit') {
      for (const { slideId, text } of q.proposal.changes) texts[slideId] = text;
      return { left: [] };
    }
    const snapshot = { scope: q.scope, slideIds: ids, selectedShapeIds: ['2'], size: null };
    if (q.lean && !q.ids && slides * objects > limit)
      return { guard, selected: ['2'], sizes: ids.map((id) => ({ id, objects })), snapshot };
    const wanted = (q.ids ?? ids).map((id) => slide(id, q.lean && !(id === '2' && !q.ids)));
    return {
      guard,
      ...(q.lean && { selected: ['2'] }),
      snapshot: { ...snapshot, slides: wanted, skipped: 0 },
    };
  };
  return { ids, calls, texts, session: createOfficeSession('powerpoint', '.', { run }) };
}

test('a deck is read quickly, and slides of it in full when they are asked for', async () => {
  const { calls, session } = quickDeck();
  const { value } = await session.invoke('presentationOverview');
  assert.deepEqual(calls, [{ host: 'powerpoint', op: 'presentation', scope: 'all', lean: true }]);
  assert.deepEqual(value.selected, ['2']);
  assert.deepEqual(value.snapshot.selectedShapeIds, ['2']);
  assert.deepEqual(
    value.snapshot.slides.filter((slide) => !slide.brief).map(({ id }) => id),
    ['2'],
  );
  const full = await session.invoke('presentationSlides', { token: value.token, ids: ['5', '7'] });
  assert.deepEqual(
    full.value.slides.map(({ id, brief, shapes }) => [id, brief, shapes[0].font.size]),
    [
      ['5', undefined, 18],
      ['7', undefined, 18],
    ],
  );
  assert.equal(calls[1].lean, undefined);
  for (const ids of [[], ['99'], 'all', undefined])
    assert.equal(
      (await session.invoke('presentationSlides', { token: value.token, ids })).message,
      '要读取的页面无效。',
    );
});

test('after an edit only its slides are read again, and the next edit starts from there', async () => {
  const { calls, session } = quickDeck();
  const { token, documentId } = (await session.invoke('presentationOverview')).value;
  await session.invoke('presentationSlides', { token, ids: ['5'] });
  calls.length = 0;
  const edit = (slideId, text) =>
    session.invoke('edit', {
      token,
      proposal: { summary: '', changes: [{ slideId, shapeId: '1', text }] },
      refresh: true,
    });
  const { value } = await edit('5', 'Shorter');
  assert.deepEqual(
    calls.map(({ op, ids }) => [op, ids]),
    [
      ['edit', undefined],
      ['presentation', ['5']],
    ],
  );
  // The slide the proposal was made from goes along as it was read, and is known as it is now.
  assert.deepEqual(
    calls[0].snapshot.slides.map(({ id }) => id),
    ['5'],
  );
  assert.equal(value.token, token);
  assert.equal(value.documentId, documentId);
  assert.equal(value.snapshot.slides.length, 12);
  assert.equal(value.snapshot.slides[4].shapes[0].text, 'Shorter');
  assert.equal(value.snapshot.slides[5].brief, true);
  calls.length = 0;
  await edit('5', 'Shorter still');
  assert.equal(calls[0].snapshot.slides[0].shapes[0].text, 'Shorter');
});

test('a large deck is read quickly in larger groups', async () => {
  const { calls, session } = quickDeck({ slides: 200, objects: 10, limit: 1200 });
  const { value } = await session.invoke('presentationOverview');
  assert.equal(value.snapshot.slides.length, 200);
  assert.deepEqual(value.selected, ['2']);
  assert.ok(calls.length >= 3 && calls.length <= 5, String(calls.length));
  // The selected slide is in full all the same.
  assert.deepEqual(
    value.snapshot.slides.filter((slide) => !slide.brief).map(({ id }) => id),
    ['2'],
  );
});

function removing({ fail } = {}) {
  let ids = ['1', '2', '3', '4'];
  let last = 100;
  const guards = { front: 'deck.pptx' };
  const calls = [];
  const folders = [];
  const run = async (_root, q) => {
    calls.push(q);
    const guard = { doc: guards.front };
    if (q.guard && q.guard.doc !== guard.doc) throw Error('文档、选区或内容已变化，请重新读取。');
    if (fail?.(q)) throw Error(fail(q));
    if (q.op === 'remove') {
      const order = ids;
      ids = ids.filter((id) => !q.ids.includes(id));
      if (!q.folder) return null;
      folders.push(q.folder);
      assert.equal(existsSync(q.folder), true);
      return { order, kept: q.ids.map((id) => ({ id, number: 2 })) };
    }
    if (q.op === 'duplicate') return null;
    if (q.op === 'restore') {
      const made = {};
      for (const { id, after } of q.slides) {
        const anchor = after.map((one) => made[one] ?? one).find((one) => ids.includes(one));
        made[id] = String(++last);
        ids.splice(anchor ? ids.indexOf(anchor) + 1 : 0, 0, made[id]);
      }
      return { ids: made };
    }
    return {
      guard,
      snapshot: { scope: 'all', slideIds: ids, slides: ids.map((id) => ({ id, shapes: [] })) },
    };
  };
  const session = createOfficeSession('powerpoint', '.', { run });
  return { calls, folders, guards, session, now: () => ids };
}

test('slides taken out are kept, and come back where they were', async () => {
  const { calls, folders, session, now } = removing();
  const { documentId } = (await session.invoke('presentation', { scope: 'all' })).value;
  const first = (await session.invoke('remove', { documentId, ids: ['2', '3'] })).value;
  const second = (await session.invoke('remove', { documentId, ids: ['1'] })).value;
  assert.deepEqual(now(), ['4']);
  assert.deepEqual(Object.keys(first), ['token']);
  assert.deepEqual((await session.invoke('restore', second)).value, { ids: { 1: '101' } });
  // It goes after the slide that was before it, by the number that one has now.
  assert.deepEqual((await session.invoke('restore', first)).value, {
    ids: { 2: '102', 3: '103' },
  });
  assert.deepEqual(calls.filter(({ op }) => op === 'restore')[1].slides, [
    { id: '2', after: ['101'], number: 2 },
    { id: '3', after: ['2', '101'], number: 2 },
  ]);
  assert.deepEqual(now(), ['101', '102', '103', '4']);
  assert.ok(folders.every((folder) => !existsSync(folder)));
  assert.equal(
    (await session.invoke('restore', first)).message,
    '这些页面已经放回，或留底已经清除。可以用 PowerPoint 的撤销。',
  );
});

test('on a Mac a kept slide is opened from where PowerPoint may read, and nothing stays there', async (t) => {
  const importDirectory = await mkdtemp(join(tmpdir(), 'triobridge-test-'));
  t.after(() => rm(importDirectory, { recursive: true, force: true }));
  const seen = [];
  const run = async (_root, q) => {
    if (q.op === 'remove') {
      const kept = q.ids.map((id, i) => ({ id, file: `${i}.pptm` }));
      for (const { id, file } of kept) await writeFile(join(q.folder, file), `slide ${id}`);
      return { order: ['1', '2', '3'], kept };
    }
    if (q.op === 'restore') {
      for (const { file } of q.slides) seen.push([file, await readFile(file, 'utf8')]);
      if (seen.length === 2) throw Error('PowerPoint is busy.');
      return { ids: Object.fromEntries(q.slides.map(({ id }) => [id, `9${id}`])) };
    }
    const slides = ['1', '2', '3'].map((id) => ({ id, shapes: [] }));
    return { guard: {}, snapshot: { scope: 'all', slideIds: ['1', '2', '3'], slides } };
  };
  const session = createOfficeSession('powerpoint', '.', { run, importDirectory });
  const { documentId } = (await session.invoke('presentation', { scope: 'all' })).value;
  const gone = (await session.invoke('remove', { documentId, ids: ['2', '3'] })).value;
  // What fails can be tried again.
  assert.equal((await session.invoke('restore', gone)).ok, false);
  assert.deepEqual((await session.invoke('restore', gone)).value, { ids: { 2: '92', 3: '93' } });
  assert.deepEqual(
    seen.map(([, words]) => words),
    ['slide 2', 'slide 3', 'slide 2', 'slide 3'],
  );
  for (const [file] of seen) {
    assert.ok(file.startsWith(importDirectory));
    // PowerPoint knows presentations by their names, so each has one of its own.
    assert.match(file, /TrioBridge-[0-9a-f-]{36}\.pptm$/);
  }
  assert.equal(new Set(seen.map(([file]) => file)).size, 4);
  assert.deepEqual(await readdir(importDirectory), []);
  session.close();
});

test('nothing is kept of slides that stay, of another presentation, or of a closed window', async () => {
  const REFUSED = 'PowerPoint 没有交出可以留底的页面，没有删除。';
  let refuses = true;
  const { folders, guards, session, now } = removing({ fail: () => refuses && REFUSED });
  refuses = false;
  const { documentId } = (await session.invoke('presentation', { scope: 'all' })).value;
  for (const data of [
    { documentId, ids: [] },
    { documentId, ids: ['x'.repeat(40)] },
    { documentId: 'other', ids: ['1'] },
    { ids: ['1'] },
  ])
    assert.equal((await session.invoke('remove', data)).message, '要删除的页面无效。');
  refuses = true;
  assert.equal((await session.invoke('remove', { documentId, ids: ['1'] })).message, REFUSED);
  refuses = false;
  guards.front = 'other.pptx';
  assert.equal((await session.invoke('remove', { documentId, ids: ['1'] })).ok, false);
  assert.deepEqual(now(), ['1', '2', '3', '4']);
  guards.front = 'deck.pptx';
  await session.invoke('remove', { documentId, ids: ['4'] });
  assert.equal(folders.length, 1);
  assert.equal(existsSync(folders[0]), true);
  session.close();
  assert.equal(existsSync(folders[0]), false);
});

test('a slide is copied in the presentation that was read, by the IDs slides have now', async () => {
  const { calls, guards, session } = removing();
  const { documentId } = (await session.invoke('presentation', { scope: 'all' })).value;
  const gone = (await session.invoke('remove', { documentId, ids: ['2'] })).value;
  await session.invoke('restore', gone);
  assert.equal((await session.invoke('duplicate', { documentId, id: '2', after: '3' })).ok, true);
  const copies = () => calls.filter(({ op }) => op === 'duplicate');
  assert.deepEqual(copies()[0], {
    host: 'powerpoint',
    op: 'duplicate',
    guard: { doc: 'deck.pptx' },
    id: '101',
    after: '3',
  });
  await session.invoke('duplicate', { documentId, id: '1', after: null });
  assert.equal(copies()[1].after, null);
  for (const data of [
    { documentId, id: 'x', after: null },
    { documentId, id: '1' },
    { documentId, id: '1', after: '../3' },
    { documentId: 'other', id: '1', after: null },
  ])
    assert.equal((await session.invoke('duplicate', data)).message, '要复制的页面无效。');
  guards.front = 'other.pptx';
  assert.equal((await session.invoke('duplicate', { documentId, id: '1', after: null })).ok, false);
});

test('a slide that comes back under its own ID, or one it had before, is still found', async () => {
  const back = [{ 2: '2' }, { 2: '9' }, { 9: '2' }];
  const asked = [];
  const run = async (_root, q) => {
    asked.push(q);
    if (q.op === 'remove') return { order: ['1', '2'], kept: q.ids.map((id) => ({ id })) };
    if (q.op === 'restore') return { ids: back.shift() };
    if (q.op === 'duplicate') return null;
    return { guard: {}, snapshot: { scope: 'all', slideIds: ['1', '2'], slides: [] } };
  };
  const session = createOfficeSession('powerpoint', '.', { run });
  const { documentId } = (await session.invoke('presentation', { scope: 'all' })).value;
  for (const [id, now] of [
    ['2', '2'],
    ['2', '9'],
    ['9', '2'],
  ]) {
    const gone = (await session.invoke('remove', { documentId, ids: [id] })).value;
    assert.equal((await session.invoke('restore', gone)).ok, true);
    assert.equal((await session.invoke('duplicate', { documentId, id, after: id })).ok, true);
    const { id: from, after } = asked[asked.length - 1];
    assert.deepEqual([from, after], [now, now]);
  }
  session.close();
});

test('slides that were made here go without a copy', async () => {
  const { calls, folders, session, now } = removing();
  const { documentId } = (await session.invoke('presentation', { scope: 'all' })).value;
  const data = { documentId, ids: ['2'], keep: false };
  assert.deepEqual(await session.invoke('remove', data), { ok: true, value: undefined });
  assert.deepEqual(calls.at(-1), {
    host: 'powerpoint',
    op: 'remove',
    guard: { doc: 'deck.pptx' },
    ids: ['2'],
  });
  assert.deepEqual(now(), ['1', '3', '4']);
  assert.deepEqual(folders, []);
  session.close();
});

test('the slide that a kept one gets its layout from is named by the ID it has now', async () => {
  const asked = [];
  const run = async (_root, q) => {
    asked.push(q);
    if (q.op === 'remove')
      return {
        order: ['1', '2', '3'],
        kept: q.ids.map((id) => ({ id, ...(id === '3' && { like: '2' }) })),
      };
    if (q.op === 'restore') return { ids: { [q.slides[0].id]: `9${q.slides[0].id}` } };
    return { guard: {}, snapshot: { scope: 'all', slideIds: ['1', '2', '3'], slides: [] } };
  };
  const session = createOfficeSession('powerpoint', '.', { run });
  const { documentId } = (await session.invoke('presentation', { scope: 'all' })).value;
  const third = (await session.invoke('remove', { documentId, ids: ['3'] })).value;
  const second = (await session.invoke('remove', { documentId, ids: ['2'] })).value;
  await session.invoke('restore', second);
  await session.invoke('restore', third);
  const [one, other] = asked.filter(({ op }) => op === 'restore').map(({ slides }) => slides[0]);
  assert.equal('like' in one, false);
  assert.equal(other.like, '92');
  session.close();
});

test('texts are put on slides, and objects deleted, only as they were checked', async () => {
  const { calls, guards, session } = removing();
  const { documentId } = (await session.invoke('presentation', { scope: 'all' })).value;
  const gone = (await session.invoke('remove', { documentId, ids: ['2'] })).value;
  await session.invoke('restore', gone);
  const box = {
    name: 'TrioBridge ab12cd34',
    text: '电话 010-5555\r上午九点起',
    left: 40,
    top: 480.5,
    width: 300,
    height: 24,
    fontName: 'Arial',
    fontSize: 12,
    fontColor: '#333333',
    bold: true,
    alignment: 'Right',
  };
  const boxes = Array.from({ length: 45 }, () => ({ slideId: '2', box }));
  assert.equal((await session.invoke('writeTexts', { documentId, boxes })).ok, true);
  // Twenty at a time, by the IDs the slides have now, and nothing that wasn't asked about.
  const written = calls.filter(({ op }) => op === 'writeTexts');
  assert.deepEqual(
    written.map((one) => one.boxes.length),
    [20, 20, 5],
  );
  assert.deepEqual(written[0].boxes[0], { slideId: '101', box });
  assert.deepEqual(written[0].guard, { doc: 'deck.pptx' });
  for (const wrong of [
    { slideId: 'x', box },
    { slideId: '1', box: { ...box, name: 'Logo' } },
    { slideId: '1', box: { ...box, text: 'a\u0000b' } },
    { slideId: '1', box: { ...box, text: '' } },
    { slideId: '1', box: { ...box, left: Infinity } },
    { slideId: '1', box: { ...box, fontColor: 'red' } },
    { slideId: '1', box: { ...box, alignment: 'Justify' } },
    { slideId: '1' },
  ])
    assert.equal(
      (await session.invoke('writeTexts', { documentId, boxes: [wrong] })).message,
      '要加上的文字无效。',
    );
  const objects = [{ slideId: '2', shapeId: '7', name: 'Logo' }];
  assert.equal((await session.invoke('eraseShapes', { documentId, objects })).ok, true);
  assert.deepEqual(calls.slice(-1)[0], {
    host: 'powerpoint',
    op: 'eraseShapes',
    guard: { doc: 'deck.pptx' },
    objects: [{ slideId: '101', shapeId: '7', name: 'Logo' }],
  });
  for (const wrong of [
    { documentId, objects: [] },
    { documentId, objects: [{ slideId: '1', shapeId: '7' }] },
    { documentId, objects: [{ slideId: '1', shapeId: {}, name: 'Logo' }] },
    { documentId: 'other', objects },
  ])
    assert.equal((await session.invoke('eraseShapes', wrong)).message, '要删除的对象无效。');
  guards.front = 'other.pptx';
  assert.equal((await session.invoke('eraseShapes', { documentId, objects })).ok, false);
});

test('slides go to the front when they are to', async () => {
  const calls = [];
  const session = createOfficeSession('powerpoint', '.', {
    importDirectory: tmpdir(),
    run: async (_root, q) => {
      calls.push(q);
      return { guard: { doc: 'a' }, target: { slideIds: ['1', '2'], size: null } };
    },
  });
  const { token } = (await session.invoke('presentationTarget')).value;
  const base64 = Buffer.concat([Buffer.from('504b0304', 'hex'), Buffer.alloc(30)]).toString(
    'base64',
  );
  const { ok } = await session.invoke('append', { token, base64, count: 1, afterSlideId: null });
  assert.equal(ok, true);
  assert.equal(calls[1].afterSlideId, null);
});

test('a file has a name and a place, however its helper tells it from others', () => {
  const lease = { name: 'Lease.docx', place: 'Macintosh HD:Users:ann:Lease.docx' };
  assert.deepEqual(fileOf(['Lease.docx', lease.place]), lease);
  assert.deepEqual(fileOf('/Users/ann/Shop.xlsx'), {
    ...{ name: 'Shop.xlsx', place: '/Users/ann/Shop.xlsx' },
  });
  assert.equal(fileOf('Macintosh HD:Users:ann:Shop.xlsx').name, 'Shop.xlsx');
  assert.equal(fileOf({ name: 'C:\\Decks\\Plan.pptx', window: 'Plan' }).name, 'Plan.pptx');
  assert.equal(
    fileOf('https://example.com/Shared%20Documents/Q3%20Plan.pptx').name,
    'Q3 Plan.pptx',
  );
  assert.deepEqual(fileOf('Book1'), { name: 'Book1', place: 'Book1' });
  assert.equal(fileOf(null), null);
  assert.equal(fileOf(undefined), null);
});

test('it asks Office which file is open once, and then knows it from what was read', async () => {
  const asked = [];
  const session = createOfficeSession('excel', '/app', {
    run: async (_root, { op }) => {
      asked.push(op);
      return op === 'file'
        ? ['Front.xlsx', '/Users/ann/Front.xlsx']
        : {
            ...{ guard: '/Users/ann/Shop.xlsx', open: ['/Users/ann/Shop.xlsx'] },
            info: { name: 'Shop.xlsx', sheets: [{ name: 'May' }] },
          };
    },
  });
  const file = async () => (await session.invoke('file')).value;
  assert.deepEqual(await file(), { name: 'Front.xlsx', place: '/Users/ann/Front.xlsx' });
  await session.invoke('workbook');
  assert.deepEqual(await file(), { name: 'Shop.xlsx', place: '/Users/ann/Shop.xlsx' });
  assert.deepEqual(asked, ['file', 'workbook']);
  // Without an open document there is none, and that is no error.
  const none = createOfficeSession('word', '/app', {
    run: async () => {
      throw new Error('请先在 Microsoft Word 中打开文档。');
    },
  });
  assert.deepEqual(await none.invoke('file'), { ok: true, value: null });
});
