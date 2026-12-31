import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { runInNewContext } from 'node:vm';

const script = readFileSync(new URL('../offline/mac/office-mac.js', import.meta.url), 'utf8');
const powerpoint = runInNewContext(script + '\npowerpoint', { ObjC: { import() {} } });

// What Apply says when the slides a proposal was made from changed. It names no selection.
const CHANGED = '页面或内容已变化，尚未应用改动。请重新读取并生成方案。';
const DELETED = '目标页面已经删除，请重新读取。';

// A Mac PowerPoint deck whose slides each have a title and a body. `state` is what PowerPoint
// reports as selected: slides in the thumbnail pane, or shapes on the slide in view.
function deck({ name = 'deck.pptx', ids = [256, 257] } = {}) {
  const texts = Object.fromEntries(
    ids.map((id) => [id, { 'Title 1': `第 ${id} 页标题`, 'Content 2': `第 ${id} 页正文` }]),
  );
  const shape = (id, label, k) => {
    const range = {
      font: {
        fontColor: () => [0, 0, 0],
        fontName: () => 'Aptos',
        fontSize: () => (k === 0 ? 40 : 20),
        bold: () => k === 0,
      },
      paragraphFormat: { alignment: () => 'paragraph align left' },
    };
    Object.defineProperty(range, 'content', {
      get: () => () => texts[id][label],
      set: (value) => {
        texts[id][label] = value;
      },
    });
    return {
      name: () => label,
      shapeType: () => 'shape type placeholder',
      leftPosition: () => 36,
      top: () => (k === 0 ? 30 : 120),
      width: () => 648,
      height: () => (k === 0 ? 60 : 300),
      textFrame: { textRange: range },
    };
  };
  const slides = ids.map((id) => ({
    slideID: () => id,
    followMasterBackground: () => true,
    shapes: [shape(id, 'Title 1', 0), shape(id, 'Content 2', 1)],
  }));
  slides.slideID = () => slides.map((slide) => slide.slideID());
  const doc = {
    name: () => name,
    fullName: () => '/qa/' + name,
    slides,
    slideMaster: { width: () => 720, height: () => 405 },
  };
  const state = { kind: 'selection type slides', slides: [slides[0]], shapes: [], view: slides[0] };
  // As PowerPoint 16.115 answers: for each selected object by its number. Asked for all of them at
  // once, it says that they don't exist. `places` are theirs in the pile, when a test says so.
  const selectedShapes = () => {
    const none = () => {
      throw Error('The object you are trying to access does not exist');
    };
    return Object.assign(
      state.shapes.map((label, i) => ({
        name: () => label,
        ...(state.places && { zOrderPosition: () => state.places[i] }),
      })),
      { name: none, zOrderPosition: none },
    );
  };
  const window = {
    get selection() {
      if (state.kind === 'unavailable') throw Error('PowerPoint reports no selection.');
      return {
        selectionType: () => state.kind,
        slideRange: { slides: state.slides },
        shapeRange: { shapes: selectedShapes() },
      };
    },
    get view() {
      return { slide: state.view };
    },
  };
  const app = {
    activePresentation: doc,
    activeWindow: window,
    presentations: { byName: () => doc },
  };
  return { app, doc, slides, state, texts };
}

const slide = (n) => (f) => {
  const target = f.slides.find((s) => s.slideID() === n);
  Object.assign(f.state, {
    kind: 'selection type slides',
    slides: [target],
    shapes: [],
    view: target,
  });
};
const shapeOn = (n, label) => (f) => {
  const target = f.slides.find((s) => s.slideID() === n);
  Object.assign(f.state, {
    kind: 'selection type shapes',
    slides: [],
    shapes: [label],
    view: target,
  });
};
const nothing = (f) =>
  Object.assign(f.state, { kind: 'selection type none', slides: [], shapes: [] });

// Send reads the selected slide, as the box does. The returned Apply writes a new title for
// slide 256, with the guard and snapshot passed through JSON as the session passes them.
function send(f) {
  const read = JSON.parse(
    JSON.stringify(powerpoint(f.app, { op: 'presentation', scope: 'selected' })),
  );
  return () =>
    powerpoint(f.app, {
      op: 'edit',
      guard: read.guard,
      snapshot: read.snapshot,
      proposal: { summary: '', changes: [{ slideId: '256', shapeId: '1', text: '精简后的标题' }] },
    });
}

test('Mac Apply writes the slide the proposal was made from, whatever is selected by then', async (t) => {
  for (const [moment, before, after] of [
    ['a shape on it was clicked', slide(256), shapeOn(256, 'Title 1')],
    ['its thumbnail was clicked after a shape', shapeOn(256, 'Content 2'), slide(256)],
    ['another slide was selected', slide(256), slide(257)],
    ['a shape on another slide was clicked', slide(256), shapeOn(257, 'Title 1')],
    ['nothing is selected', slide(256), nothing],
    [
      'PowerPoint reports no selection',
      slide(256),
      (f) => {
        f.state.kind = 'unavailable';
      },
    ],
  ])
    await t.test(moment, () => {
      const f = deck();
      before(f);
      const apply = send(f);
      after(f);
      apply();
      assert.equal(f.texts[256]['Title 1'], '精简后的标题');
      assert.deepEqual(f.texts[257], { 'Title 1': '第 257 页标题', 'Content 2': '第 257 页正文' });
    });
});

test('Mac Apply goes on when something else on the slides changed', async (t) => {
  for (const [change, edit] of [
    [
      'another text on it was edited',
      (f) => {
        f.texts[256]['Content 2'] = '手动改过的正文';
      },
    ],
    ['the slides were reordered', (f) => f.slides.reverse()],
  ])
    await t.test(change, () => {
      const f = deck();
      const apply = send(f);
      edit(f);
      // The helper runs in a context of its own, so its lists aren't this one's.
      assert.equal(JSON.stringify(apply()), '{"left":[]}');
      assert.equal(f.texts[256]['Title 1'], '精简后的标题');
      assert.equal(f.texts[257]['Title 1'], '第 257 页标题');
    });
});

test('Mac Apply still refuses an edited text, another page size or a deleted slide, and writes nothing', async (t) => {
  for (const [change, message, edit] of [
    [
      'the text it rewrites was edited',
      CHANGED,
      (f) => {
        f.texts[256]['Title 1'] = '手动改过的标题';
      },
    ],
    [
      'the slide size changed',
      CHANGED,
      (f) => {
        f.doc.slideMaster.width = () => 960;
      },
    ],
    [
      'it was deleted',
      DELETED,
      (f) => {
        f.slides.splice(0, 1);
        slide(257)(f);
      },
    ],
  ])
    await t.test(change, () => {
      const f = deck();
      const apply = send(f);
      edit(f);
      const before = f.texts[256]['Title 1'];
      assert.throws(apply, { message });
      assert.equal(f.texts[256]['Title 1'], before);
    });
});

// A crowded slide: text boxes that all have the same name, as in a deck made here, each of whose
// values can be set, or refuses to be.
// Fills and outlines as PowerPoint 16.115 has them, measured on a scratch presentation. There is no
// `visible` for an outline: one that isn't there has no style, and numbers that can't be.
const UNSET = -2147483648;
const noFill = () => ({ visible: false, type: 'fill unset', color: [255, 255, 255], clear: 1 });
const solid = (color, clear = 0) => ({ visible: true, type: 'fill solid', color, clear });
const noLine = () => ({
  style: 'line style unset',
  color: [255, 255, 255],
  clear: UNSET,
  weight: UNSET,
});
const line = (color, clear = 0) => ({ style: 'single line', color, clear, weight: 1.5 });
/** What the helper put there, without the marks of the world it runs in. */
const plain = (value) => JSON.parse(JSON.stringify(value));
/** An object of PowerPoint's whose properties are read by calling them, and written by setting them. */
let looks = 0;
function scripted(read, write = {}) {
  const object = {
    properties: () => {
      looks++;
      return Object.fromEntries(Object.entries(read).map(([key, value]) => [key, value()]));
    },
  };
  for (const [key, value] of Object.entries(read))
    Object.defineProperty(object, key, {
      get: () => value,
      set: (next) => {
        if (!write[key]) throw Error('Message not understood.');
        write[key](next);
      },
    });
  return object;
}
const fillFormat = (box) => {
  const { fill } = box;
  return Object.assign(
    scripted(
      {
        visible: () => fill.visible,
        fillFormatType: () => fill.type,
        foreColor: () => fill.color,
        transparency: () => fill.clear,
      },
      {
        visible: (value) => {
          fill.visible = value;
        },
        foreColor: (value) => {
          if (box.refuses === 'fill') throw Error('PowerPoint got an error: Can’t set it.');
          fill.color = value;
        },
        transparency: (value) => {
          fill.clear = value;
        },
      },
    ),
    {
      paintSolid: () => {
        if (!fill.visible || fill.type !== 'fill solid') Object.assign(fill, { clear: 0 });
        fill.type = 'fill solid';
      },
    },
  );
};
const lineFormat = (box) => {
  const { line: own } = box;
  // Without an outline, or with one in several colors, a color and a transparency change nothing.
  const change = (key) => (value) => {
    if (box.refuses === 'line' && key === 'color')
      throw Error('PowerPoint got an error: Can’t set it.');
    if (own.clear !== UNSET) own[key] = value;
  };
  return scripted(
    {
      lineStyle: () => own.style,
      foreColor: () => own.color,
      transparency: () => own.clear,
      lineWeight: () => own.weight,
    },
    {
      foreColor: change('color'),
      transparency: change('clear'),
      lineWeight: (weight) => {
        if (own.style === 'line style unset') Object.assign(own, line([0, 0, 0]));
        own.weight = weight;
      },
    },
  );
};

/** A slide of `count` boxes, changed by `prepare` before they are read. */
function crowded(count, prepare = () => {}) {
  const boxes = Array.from({ length: count }, (_, i) => ({
    name: 'TrioBridge Content',
    text: `第 ${i + 1} 条\r说明`,
    size: 16,
    left: 40,
    top: 20 + 15 * i,
    width: 400,
    height: 14,
    fill: noFill(),
    line: noLine(),
  }));
  prepare(boxes);
  const refused = [];
  const property = (target, key, box, field) =>
    Object.defineProperty(target, key, {
      get: () => () => box[field],
      set: (value) => {
        if (box.refuses === field) {
          refused.push(box);
          throw Error('PowerPoint got an error: Can’t set it.');
        }
        box[field] = value;
      },
    });
  const shape = (box) => {
    const font = { fontColor: () => [64, 64, 64], fontName: () => 'Arial', bold: () => false };
    property(font, 'fontSize', box, 'size');
    const range = { font, paragraphFormat: { alignment: () => 'paragraph align left' } };
    property(range, 'content', box, 'text');
    const object = {
      name: () => box.name,
      shapeType: () => box.kind ?? 'shape type text box',
      textFrame: { textRange: range },
      fillFormat: fillFormat(box),
      lineFormat: lineFormat(box),
    };
    property(object, 'leftPosition', box, 'left');
    for (const key of ['top', 'width', 'height']) property(object, key, box, key);
    return object;
  };
  const f = deck();
  f.app.solid = (fill) => fill.paintSolid();
  Object.defineProperty(f.slides[0], 'shapes', {
    configurable: true,
    get: () =>
      Object.assign(boxes.map(shape), { zOrderPosition: () => boxes.map((_, i) => i + 1) }),
  });
  const send = () =>
    JSON.parse(JSON.stringify(powerpoint(f.app, { op: 'presentation', scope: 'selected' })));
  const read = send();
  const apply = (changes) =>
    JSON.parse(
      JSON.stringify(
        powerpoint(f.app, {
          op: 'edit',
          guard: read.guard,
          snapshot: read.snapshot,
          proposal: {
            summary: '',
            changes: changes.map((change, i) => ({
              slideId: '256',
              shapeId: String(i + 1),
              ...change,
            })),
          },
        }),
      ),
    );
  return { ...f, boxes, refused, apply, send };
}
const all = (count, change) => Array.from({ length: count }, (_, i) => change(i));

test('Mac Apply makes the changes PowerPoint takes and puts back the object it refuses', () => {
  const f = crowded(30);
  f.boxes[9].refuses = 'size';
  const { left } = f.apply(all(30, (i) => ({ text: `精简 ${i + 1}`, fontSize: 14, left: 60 })));
  assert.deepEqual(left, [{ slideId: '256', shapeId: '10', why: 'refused' }]);
  assert.equal(f.refused.length, 1);
  assert.deepEqual([f.boxes[9].text, f.boxes[9].size, f.boxes[9].left], ['第 10 条\r说明', 16, 40]);
  for (const [i, box] of f.boxes.entries())
    if (i !== 9) assert.deepEqual([box.text, box.size, box.left], [`精简 ${i + 1}`, 14, 60]);
});

test('Mac Apply reads only what it compares before it writes', () => {
  const f = crowded(3);
  const before = looks;
  assert.deepEqual(f.apply([{ left: 60, text: '精简' }]).left, []);
  assert.deepEqual([f.boxes[0].left, f.boxes[0].text], [60, '精简']);
  // Each fill and each outline takes PowerPoint time, and Apply has only so much.
  assert.equal(looks, before);
  f.send();
  assert.equal(looks, before + 2 * 3);
});

test('Mac Apply keeps words edited since, and doesn’t mind a box moved or a size fitted', () => {
  const f = crowded(5);
  f.boxes[1].text = '我刚改过的话';
  f.boxes[2].left = 300;
  f.boxes[3].size = 12.6;
  // It was changed to what is asked for already.
  f.boxes[4].text = '精简 5';
  const { left } = f.apply(all(5, (i) => ({ text: `精简 ${i + 1}`, fontSize: 14 })));
  assert.deepEqual(left, [{ slideId: '256', shapeId: '2', why: 'changed' }]);
  assert.deepEqual(
    f.boxes.map((box) => box.text),
    ['精简 1', '我刚改过的话', '精简 3', '精简 4', '精简 5'],
  );
  assert.deepEqual([f.boxes[1].size, f.boxes[2].left], [16, 300]);
});

test('Mac Apply never takes one object for another when the pile changed', async (t) => {
  await t.test('one was deleted from under the others', () => {
    const f = crowded(5);
    f.boxes.splice(1, 1);
    const { left } = f.apply(all(5, () => ({ left: 60 })));
    assert.deepEqual(
      left.map(({ shapeId, why }) => [shapeId, why]),
      [
        ['2', 'changed'],
        ['3', 'changed'],
        ['4', 'changed'],
        ['5', 'deleted'],
      ],
    );
    assert.deepEqual(
      f.boxes.map((box) => box.left),
      [60, 40, 40, 40],
    );
  });
  await t.test('two changed places', () => {
    const f = crowded(5);
    f.boxes.push(...f.boxes.splice(0, 1));
    // Each number now stands for the next box: other words in another place.
    assert.throws(() => f.apply(all(5, () => ({ left: 60 }))), { message: CHANGED });
    assert.ok(f.boxes.every((box) => box.left === 40));
  });
  await t.test('one was added on top', () => {
    const f = crowded(5);
    f.boxes.push({ ...f.boxes[0], text: '新加的', top: 500 });
    assert.deepEqual(f.apply(all(5, () => ({ left: 60 }))).left, []);
    assert.deepEqual(
      f.boxes.map((box) => box.left),
      [60, 60, 60, 60, 60, 40],
    );
  });
});

test('Mac Apply makes the same changes again, as they are and after an undo', () => {
  const f = crowded(4);
  const changes = all(4, (i) => ({ text: `精简 ${i + 1}`, fontSize: 14, left: 60 + i }));
  const undone = structuredClone(f.boxes);
  assert.deepEqual(f.apply(changes).left, []);
  // Both the words and the place are other than when it was read, and are the ones asked for.
  assert.deepEqual(f.apply(changes).left, []);
  f.boxes.forEach((box, i) => Object.assign(box, undone[i]));
  assert.deepEqual(f.apply(changes).left, []);
  assert.deepEqual(
    f.boxes.map((box) => [box.text, box.left]),
    all(4, (i) => [`精简 ${i + 1}`, 60 + i]),
  );
  // An object that was moved and rewritten by hand is still another one.
  Object.assign(f.boxes[1], { text: '我刚改过的话', left: 300 });
  assert.deepEqual(f.apply(changes).left, [{ slideId: '256', shapeId: '2', why: 'changed' }]);
});

test('Mac PowerPoint tells objects with one name apart, and typing from selecting', () => {
  const f = crowded(6);
  const pick = (kind, places) =>
    Object.assign(f.state, {
      kind: `selection type ${kind}`,
      slides: [],
      shapes: places.map(() => 'TrioBridge Content'),
      places,
      view: f.slides[0],
    });
  pick('shapes', [2, 5]);
  let { snapshot } = f.send();
  assert.deepEqual([snapshot.selectedShapeIds, snapshot.typing], [['2', '5'], undefined]);
  pick('text', [3]);
  ({ snapshot } = f.send());
  assert.deepEqual([snapshot.selectedShapeIds, snapshot.typing], [['3'], true]);
  // A PowerPoint that doesn't say where they are: by name, as before.
  pick('shapes', [2]);
  delete f.state.places;
  f.boxes[1].name = 'Only one';
  f.state.shapes = ['Only one'];
  assert.deepEqual(f.send().snapshot.selectedShapeIds, ['2']);
});

test('Mac PowerPoint reads fills, changes them and takes them away', () => {
  const blue = [36, 71, 168];
  const f = crowded(6, (boxes) => {
    boxes[1].fill = solid(blue);
    boxes[2].fill = { ...solid(blue), type: 'fill gradient' };
    boxes[3].kind = 'shape type table';
    boxes[4].refuses = 'fill';
    // There, but nobody can see it.
    boxes[5].fill = solid(blue, 1);
  });
  const fills = () => f.send().snapshot.slides[0].shapes.map(({ fill }) => fill);
  assert.deepEqual(fills(), ['none', '#2447A8', null, undefined, 'none', 'none']);
  const { left } = f.apply([
    { fillColor: '#2447A8', fontSize: 14 },
    { fillColor: 'none' },
    { fillColor: '#FFFFFF' },
    { shapeId: '5', fillColor: '#2447A8', left: 60 },
    { shapeId: '6', fillColor: '#C81E1E' },
  ]);
  assert.deepEqual(left, [{ slideId: '256', shapeId: '5', why: 'refused' }]);
  assert.deepEqual(fills(), ['#2447A8', 'none', '#FFFFFF', undefined, 'none', '#C81E1E']);
  assert.deepEqual([f.boxes[4].left, f.boxes[4].fill.visible], [40, false]);
  // One that lets the page through still does.
  f.boxes[1].fill = solid(blue, 0.5);
  assert.deepEqual(f.apply([{ shapeId: '2', fillColor: '#C81E1E' }]).left, []);
  assert.deepEqual(plain(f.boxes[1].fill), solid([200, 30, 30], 0.5));
});

test('Mac PowerPoint reads outlines, adds and changes them, and makes them clear', () => {
  const blue = [36, 71, 168];
  const f = crowded(7, (boxes) => {
    boxes[1].line = line(blue);
    boxes[2].line = line(blue, 1);
    // A gradient has no one color, and takes none.
    boxes[3].line = { ...line([255, 255, 255]), clear: UNSET };
    boxes[4].kind = 'shape type table';
    Object.assign(boxes[5], { kind: 'shape type line', line: line(blue, 0.5) });
    boxes[6].refuses = 'line';
  });
  const read = () => f.send().snapshot.slides[0].shapes;
  const lines = () => read().map((shape) => shape.line);
  assert.deepEqual(lines(), ['none', '#2447A8', 'none', undefined, undefined, '#2447A8', 'none']);
  // A line has nothing to fill.
  assert.ok(!('fill' in read()[5]));
  const { left } = f.apply([
    { lineColor: '#C81E1E' },
    { lineColor: 'none' },
    { lineColor: '#C81E1E' },
    { shapeId: '6', lineColor: '#C81E1E' },
    { shapeId: '7', lineColor: '#C81E1E', left: 60 },
  ]);
  assert.deepEqual(left, [{ slideId: '256', shapeId: '7', why: 'refused' }]);
  assert.deepEqual(lines().slice(0, 3), ['#C81E1E', 'none', '#C81E1E']);
  assert.deepEqual([f.boxes[0].line.weight, f.boxes[1].line.clear], [1, 1]);
  // It keeps how far it lets the page through.
  assert.deepEqual(plain(f.boxes[5].line), line([200, 30, 30], 0.5));
  // What couldn't be done leaves nothing to be seen.
  assert.deepEqual([lines()[6], f.boxes[6].left], ['none', 40]);
  // Taking away what isn't there is no change of anything.
  f.boxes[0].line = noLine();
  assert.deepEqual(f.apply([{ lineColor: 'none' }]).left, []);
  assert.deepEqual(f.boxes[0].line, noLine());
});

test('Mac PowerPoint says how large each slide is when they are too much for one read', () => {
  const ids = Array.from({ length: 120 }, (_, i) => 300 + i);
  const f = deck({ ids });
  const read = (more) =>
    JSON.parse(JSON.stringify(powerpoint(f.app, { op: 'presentation', scope: 'all', ...more })));
  const { guard, sizes, snapshot } = read();
  assert.equal(sizes.length, 120);
  assert.deepEqual(sizes[1], { id: '301', objects: 2 });
  assert.deepEqual(snapshot.slideIds, ids.map(String));
  assert.deepEqual(snapshot.size, { width: 720, height: 405 });
  assert.equal(snapshot.slides, undefined);
  // The slides themselves are asked for by ID, in the same presentation.
  const part = read({ ids: ['301', '305'], guard });
  assert.equal(part.sizes, undefined);
  assert.deepEqual(
    part.snapshot.slides.map((one) => [one.id, one.index, one.shapes.length]),
    [
      ['301', 1, 2],
      ['305', 5, 2],
    ],
  );
  assert.throws(() => read({ ids: ['301'], guard: { doc: 'other.pptx' } }), {
    message: '文档、选区或内容已发生变化。请重新读取并确认写入位置。',
  });
  // More than sixty slides are read at once when there is little on them.
  assert.equal(
    powerpoint(deck({ ids: ids.slice(0, 62) }).app, { op: 'presentation', scope: 'all' }).snapshot
      .slides.length,
    62,
  );
});

test('Mac PowerPoint reads one slide whole, however much is on it', () => {
  assert.equal(crowded(400).apply(all(400, () => ({ left: 60 }))).left.length, 0);
});

// What PowerPoint 16.115 for Mac answered on 2026-12-23: a whole range's colour is black when its
// last paragraph mark has none of its own, or when it has several. Its runs say one colour, or
// black for several. Values that belong to an object itself can be asked for all at once.
test('Mac PowerPoint reads the colours words have, not the last paragraph mark’s', () => {
  const colours = [
    [[31, 78, 121]],
    [
      [200, 30, 30],
      [31, 78, 121],
    ],
    [[0, 0, 0]],
    [
      [0, 0, 0],
      [0, 0, 0],
    ],
  ];
  const f = deck();
  Object.defineProperty(f.slides[0], 'shapes', {
    get: () =>
      colours.map((runs, i) => {
        const flows = runs.map((colour) => ({ font: { fontColor: () => colour } }));
        flows.font = { fontColor: () => (runs.length > 1 ? [0, 0, 0] : runs[0]) };
        return {
          name: () => `Text ${i}`,
          shapeType: () => 'shape type auto',
          leftPosition: () => 40,
          top: () => 20,
          width: () => 400,
          height: () => 30,
          textFrame: {
            textRange: {
              content: () => '文字',
              textFlows: flows,
              font: { fontColor: () => [0, 0, 0], fontName: () => 'Arial', fontSize: () => 14 },
              paragraphFormat: { alignment: () => 'paragraph align left' },
            },
          },
        };
      }),
  });
  const { snapshot } = powerpoint(f.app, { op: 'presentation', scope: 'selected' });
  assert.equal(
    JSON.stringify(snapshot.slides[0].shapes.map((shape) => shape.font.color)),
    '["#1F4E79",null,"#000000","#000000"]',
  );
});

test('Mac PowerPoint asks once for what it can answer for every object', () => {
  const f = deck();
  let asked = 0;
  const once = (value) => () => {
    asked++;
    return value;
  };
  const never = () => {
    throw Error('Asked of one object at a time.');
  };
  const texts = ['标题', '正文', null];
  const paints = [
    [solid([36, 71, 168]), line([200, 30, 30])],
    [noFill(), noLine()],
  ];
  const shapes = texts.map((text, i) => ({
    ...(paints[i] && {
      fillFormat: { properties: once(fillFormat({ fill: paints[i][0] }).properties()) },
      lineFormat: { properties: once(lineFormat({ line: paints[i][1] }).properties()) },
    }),
    name: never,
    shapeType: never,
    leftPosition: never,
    top: never,
    width: never,
    height: never,
    textFrame: {
      textRange: {
        content: once(text),
        textFlows: Object.assign([], { font: { fontColor: once([31, 78, 121]) } }),
        font: {
          properties: once({ fontName: 'Arial', fontSize: 14, bold: true }),
          fontName: never,
          fontSize: never,
          bold: never,
        },
        paragraphFormat: { alignment: once('paragraph align center') },
      },
    },
  }));
  Object.defineProperties(shapes, {
    name: { value: once(['Title 1', 'Content 2', 'Picture 3']) },
    shapeType: { value: once(['shape type auto', 'shape type auto', 'shape type chart']) },
    leftPosition: { value: once([40, 41, 42]) },
    top: { value: once([20, 80, 200]) },
    width: { value: once([400, 401, 402]) },
    height: { value: once([30, 31, 32]) },
  });
  f.slides[0].shapes = shapes;
  const { snapshot } = powerpoint(f.app, { op: 'presentation', scope: 'selected' });
  assert.deepEqual(JSON.parse(JSON.stringify(snapshot.slides[0].shapes)), [
    {
      id: '1',
      name: 'Title 1',
      type: 'shape type auto',
      left: 40,
      top: 20,
      width: 400,
      height: 30,
      text: '标题',
      role: 'title',
      font: { name: 'Arial', size: 14, bold: true, color: '#1F4E79' },
      alignment: 'Center',
      fill: '#2447A8',
      line: '#C81E1E',
    },
    {
      id: '2',
      name: 'Content 2',
      type: 'shape type auto',
      left: 41,
      top: 80,
      width: 401,
      height: 31,
      text: '正文',
      role: 'body',
      font: { name: 'Arial', size: 14, bold: true, color: '#1F4E79' },
      alignment: 'Center',
      fill: 'none',
      line: 'none',
    },
    {
      id: '3',
      name: 'Picture 3',
      type: 'shape type chart',
      left: 42,
      top: 200,
      width: 402,
      height: 32,
    },
  ]);
  // Six for all of them, four for each text, its fill and its outline, and one that found no text.
  assert.equal(asked, 6 + 2 * (4 + 2) + 1);
});

test('Mac PowerPoint reads slides by ID, whatever is selected', () => {
  const f = deck();
  nothing(f);
  const { snapshot } = powerpoint(f.app, { op: 'presentation', scope: 'all', ids: ['257'] });
  assert.equal(JSON.stringify(snapshot.slides.map((s) => s.id)), '["257"]');
});

test('Mac Apply checks the presentation before its slides', () => {
  const f = deck();
  const apply = send(f);
  // Another presentation, without slide 256, is now in front.
  f.app.activePresentation = deck({ name: 'other.pptx', ids: [300] }).doc;
  assert.throws(apply, { message: '文档、选区或内容已发生变化。请重新读取并确认写入位置。' });
  assert.equal(f.texts[256]['Title 1'], '第 256 页标题');
});

// Only the request box reads selected slides' text and adds outline slides, so those say to
// select again and send. More tools reads slides with `presentation`, and keeps its wording.
const BOX_CHANGED = '文档、选区或内容已变化。请重新选中内容后再发送。';
const BOX_TOO_LONG = '选区文字过长。请缩小选区后再发送。';

test('Mac PowerPoint text too long to send asks for a smaller selection and Send', async (t) => {
  for (const [what, edit] of [
    [
      'one text box',
      (f) => {
        f.texts[256]['Content 2'] = '字'.repeat(48_001);
      },
    ],
    [
      'the slide as a whole',
      (f) => {
        f.texts[256]['Title 1'] = '字'.repeat(30_000);
        f.texts[256]['Content 2'] = '字'.repeat(30_000);
      },
    ],
  ])
    await t.test(what, () => {
      const f = deck();
      edit(f);
      assert.throws(() => powerpoint(f.app, { op: 'selection' }), { message: BOX_TOO_LONG });
    });
  const f = deck();
  f.texts[256]['Content 2'] = '字'.repeat(48_001);
  assert.throws(() => powerpoint(f.app, { op: 'presentation', scope: 'selected' }), {
    message: '选区文字过长，请缩小选区再读取。',
  });
});

test('Mac PowerPoint outline slides refuse a changed deck and ask for Send again', () => {
  const f = deck();
  const { guard } = JSON.parse(JSON.stringify(powerpoint(f.app, { op: 'target', kind: 'slides' })));
  f.slides.splice(1, 1);
  assert.throws(
    () => powerpoint(f.app, { op: 'write', guard, value: [{ title: '新页', bullets: ['要点'] }] }),
    { message: BOX_CHANGED },
  );
});

// Slides with tables, over a presentation with colours of its own.
function richDeck({ broken = [], theme = true } = {}) {
  const table = (rows, name) => ({
    hasTable: () => true,
    tableObject: {
      rows: rows.map((row, r) => ({
        cells: row.map((text, c) => ({
          shape: {
            textFrame: {
              textRange: {
                content: () => {
                  if (broken.includes(`${name}/${r}/${c}`)) throw Error('merged');
                  if (broken.includes(name)) throw Error('unavailable');
                  return text;
                },
              },
            },
          },
        })),
      })),
    },
  });
  const colours = [
    [0, 0, 0],
    [65535, 65535, 65535],
    [11822, 21074, 32382],
    [59110, 59110, 59110],
    [17476, 29298, 50372],
    [60909, 32125, 12593],
    [42405, 42405, 42405],
    [65535, 49344, 0],
    [23387, 39835, 54741],
    [28784, 44461, 18247],
  ];
  const slide = (id, shapes) => ({
    slideID: () => id,
    shapes,
    slideMaster: theme
      ? {
          theme: {
            themeColorScheme: { themeColors: colours.map((rgb) => ({ rgb: () => rgb })) },
          },
        }
      : {},
  });
  const slides = [
    slide(256, [{ hasTable: () => false }]),
    slide(257, [
      { hasTable: () => false },
      table(
        [
          ['季度', '营收'],
          ['Q1', '10 万元'],
        ],
        'first',
      ),
      table([['口径', '含外卖']], 'second'),
    ]),
  ];
  slides.slideID = () => slides.map((one) => one.slideID());
  const doc = { name: () => 'deck.pptx', fullName: () => '/qa/deck.pptx', slides };
  return { activePresentation: doc };
}
const DECK = ['deck.pptx', '/qa/deck.pptx'];
const detailsOf = (app, ids = ['257'], guard = DECK) =>
  JSON.parse(JSON.stringify(powerpoint(app, { op: 'presentationDetails', guard, ids })));

test("Mac details are the tables' cells and the theme's colours", () => {
  assert.deepEqual(detailsOf(richDeck()), {
    tables: [
      {
        slideId: '257',
        shapeId: '2',
        rows: [
          ['季度', '营收'],
          ['Q1', '10 万元'],
        ],
      },
      { slideId: '257', shapeId: '3', rows: [['口径', '含外卖']] },
    ],
    colors: {
      accents: ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'],
      light: '#FFFFFF',
      dark: '#000000',
    },
  });
  assert.deepEqual(detailsOf(richDeck(), ['256']).tables, []);
});

test('Mac details leave out what PowerPoint will not say', () => {
  // One cell of a merged pair is empty; a table that can't be read at all isn't guessed at.
  const { tables, ...rest } = detailsOf(
    richDeck({ broken: ['first/1/1', 'second'], theme: false }),
  );
  assert.deepEqual(
    tables.map(({ shapeId, rows }) => [shapeId, rows]),
    [
      [
        '2',
        [
          ['季度', '营收'],
          ['Q1', ''],
        ],
      ],
    ],
  );
  assert.deepEqual(rest, {});
});

test('Mac notes are the text of their box on the notes page, and nothing else is read', () => {
  const app = richDeck({ broken: ['first', 'second'], theme: false });
  const place = (type, text) => ({
    placeholderType: () => `placeholder type ${type} placeholder`,
    textFrame: { textRange: { content: () => text } },
  });
  const { slides } = app.activePresentation;
  slides[0].notesPage = {
    placeHolders: [place('slide image'), place('body', '停一下。\r再继续。')],
  };
  slides[1].notesPage = {
    get placeHolders() {
      throw Error('no notes page');
    },
  };
  const ask = { op: 'presentationDetails', guard: DECK, ids: ['256', '257'], notes: true };
  assert.deepEqual(JSON.parse(JSON.stringify(powerpoint(app, ask))), {
    notes: { 256: '停一下。\r再继续。' },
  });
});

test('Mac details are refused for another presentation or a slide that is gone', () => {
  assert.throws(
    () => detailsOf(richDeck(), ['257'], ['other.pptx', '/qa/other.pptx']),
    /已发生变化/,
  );
  assert.throws(() => detailsOf(richDeck(), ['300']), new RegExp(DELETED));
});

// A Mac with a clipboard, files and the AppleScript that moves slides, for what goes through
// them. The deck answers as PowerPoint does: a copied slide is on the clipboard as a package and
// as a handle, and one that is pasted goes to the end.
const property = (object, name, value) =>
  Object.defineProperty(object, name, {
    enumerable: true,
    get: () => () => value,
    set: (next) => void (value = next),
  });
const LAYOUTS = Object.fromEntries(
  [
    ['first', 'Aptos', 'slide layout text slide'],
    ['second', 'Century Gothic', 'slide layout text slide'],
    ['secondCover', 'Century Gothic', 'slide layout title slide'],
    ['secondOwn', 'Century Gothic', 'slide layout custom'],
  ].map(([name, font, kind]) => {
    const theme = {
      themeFontScheme: {
        majorThemeFonts: { name: () => [font, '', ''] },
        minorThemeFonts: { name: () => [font, '', ''] },
      },
      themeColorScheme: { themeColors: { RGB: () => [[0, 0, 0]] } },
    };
    const shapes = { name: () => ['Title 1'], leftPosition: () => [66], top: () => [28] };
    return [name, { kind, master: { shapes, theme } }];
  }),
);
function macWithClipboard(ids = [1, 2, 3, 4], { packages = true, looks = {} } = {}) {
  const f = deck({ ids });
  const files = new Map();
  const log = [];
  let last = 100;
  const list = (values) => ({ count: values.length, objectAtIndex: (i) => values[i] });
  const str = (js) => ({ js });
  const data = (bytes) => ({
    bytes,
    isNil: () => false,
    length: bytes.length,
    subdataWithRange: ([from, n]) => ({
      base64EncodedStringWithOptions: () =>
        str(
          Buffer.from(bytes, 'latin1')
            .subarray(from, from + n)
            .toString('base64'),
        ),
    }),
    writeToFileAtomically: (path) => Boolean(files.set(path, bytes)),
  });
  const newItem = () => {
    const held = [];
    return {
      get types() {
        return list(held.map(([type]) => type));
      },
      dataForType: (type) => held.find(([one]) => one.js === (type.js ?? type))?.[1],
      setDataForType: (value, type) => Boolean(held.push([type.js ? type : str(type), value])),
    };
  };
  const board = {
    changeCount: 7,
    items: [],
    get pasteboardItems() {
      return list(this.items);
    },
    get clearContents() {
      this.items = [];
      return ++this.changeCount;
    },
    writeObjects(values) {
      this.items = values.items ?? values;
      return true;
    },
  };
  const own = newItem();
  own.setDataForType(data('what the person copied'), 'public.utf8-plain-text');
  board.items = [own];
  // A slide with what a pasted one doesn't get: its own background, whether it shows the drawings
  // of its master, and a design that isn't the presentation's first one (measured in 16.115).
  const made = new Map();
  const slideOf = (id, { background, drawings = true, layout = LAYOUTS.first } = {}) => {
    const fill = {
      fillFormatType: () => fill.type,
      gradientColorType: () => 'two colors gradient type',
      gradientStyle: () => 'vertical gradient',
      gradientVariant: () => 1,
      type: background?.type ?? 'fill solid',
    };
    property(fill, 'foreColor', background?.from ?? [255, 255, 255]);
    property(fill, 'backColor', background?.to ?? [255, 255, 255]);
    property(fill, 'transparency', 0);
    const slide = {
      slideID: () => id,
      shapes: f.slides[0].shapes,
      background: { fillFormat: fill },
      layout: () => slide.customLayout().kind,
      get slideMaster() {
        return slide.customLayout().master;
      },
    };
    property(slide, 'followMasterBackground', !background);
    property(slide, 'displayMasterShapes', drawings);
    // Taken from another slide only as a reference: given the layout itself, PowerPoint says this.
    Object.defineProperty(slide, 'customLayout', {
      get: () => () => layout,
      set(next) {
        if (typeof next !== 'function') throw Error('Message not understood.');
        layout = next();
      },
    });
    made.set(id, slide);
    return slide;
  };
  const styled = f.slides.map(({ shapes }, i) =>
    Object.assign(slideOf(ids[i], looks[ids[i]]), { shapes }),
  );
  f.slides.splice(0, f.slides.length, ...styled);
  const lead = (layout) => {
    f.doc.design = layout;
    f.doc.slideMaster = { ...layout.master, width: () => 720, height: () => 405 };
  };
  lead(LAYOUTS.first);
  const opened = new Map();
  const { byName } = f.app.presentations;
  f.app.presentations.byName = (name) => opened.get(name) ?? byName(name);
  const names = (values) => values.map((slide) => slide.slideID());
  Object.assign(f.app, {
    copyObject(slide) {
      const item = newItem();
      item.setDataForType(
        data('\u0001\u0002handle'),
        'com.microsoft.PowerPoint-12.0-Internal-Slides',
      );
      if (packages)
        item.setDataForType(
          data(`PK\u0003\u0004 slide ${slide.slideID()} `.padEnd(200, '.')),
          'com.microsoft.PowerPoint-14.0-Slides-Package',
        );
      board.items = [item];
      board.changeCount++;
      log.push(`copy ${slide.slideID()}`);
    },
    // It takes what it has copied itself, and no package that somebody else put there: that is a
    // “Parameter error” (measured in PowerPoint 16.115).
    pasteObject() {
      const held = board.items[0].dataForType('com.microsoft.PowerPoint-14.0-Slides-Package');
      if (!board.items[0].dataForType('com.microsoft.PowerPoint-12.0-Internal-Slides'))
        throw Error('Parameter error.');
      f.slides.push(slideOf(++last, { layout: f.doc.design }));
      log.push(`paste ${held ? /slide (\d+)/.exec(held.bytes)[1] : 'a slide'} as ${last}`);
    },
    // A kept package is a presentation of its own, with one slide.
    open(path) {
      const [, id] = /slide (\d+)/.exec(files.get(path));
      const name = path.split('/').pop();
      opened.set(name, { name: () => name, fullName: () => path, slides: [made.get(Number(id))] });
      log.push(`open ${id}`);
    },
    solid: (fill) => void (fill.type = 'fill solid'),
    twoColorGradient: (fill) => void (fill.type = 'fill gradient'),
    close(source, { saving }) {
      assert.equal(saving, 'no');
      opened.delete(source.name());
      log.push(`close ${source.slides[0].slideID()}`);
    },
    // The last slide of a design takes that with it, and the next one is the first design then.
    delete(slide) {
      f.slides.splice(f.slides.indexOf(slide), 1);
      const font = ({ master }) => master.theme.themeFontScheme.majorThemeFonts.name()[0];
      const left = f.slides.map((one) => one.customLayout());
      if (left.length && !left.some((one) => font(one) === font(f.doc.design))) lead(left[0]);
      log.push(`delete ${slide.slideID()}`);
    },
  });
  const descriptor = {
    get listDescriptor() {
      const values = [];
      return { values, insertDescriptorAtIndex: (v, i) => (values[i - 1] = v) };
    },
    descriptorWithInt32: (n) => n,
    descriptorWithString: (text) => text,
    nullDescriptor: null,
    appleEventWithEventClassEventIDTargetDescriptorReturnIDTransactionID: () => {
      const event = {
        setParamDescriptorForKeyword: (value, code) => (event[code] = value),
      };
      return event;
    },
  };
  // What the script does with each move, by the checks that are written in it.
  const appleScript = (source) => ({
    executeAppleEventError(event, error) {
      assert.match(
        source,
        /is not movedID then error[\s\S]*is not nextID then error[\s\S]*to before/,
      );
      const [, moves] = Object.values(event).find((value) => value?.values)?.values ?? [];
      for (const { values } of moves.values) {
        const [id, from, next, to] = values;
        if (names(f.slides)[from - 1] !== id || names(f.slides)[to - 1] !== next) {
          error[0] = { isNil: () => false };
          return;
        }
        assert.ok(from > to, 'Slides only move up.');
        f.slides.splice(to - 1, 0, f.slides.splice(from - 1, 1)[0]);
        log.push(`move ${id} before ${next}`);
      }
    },
  });
  const pathOf = (path) => ({
    stringByResolvingSymlinksInPath: str(path),
    lastPathComponent: str(path.split('/').pop()),
  });
  const $ = Object.assign((value) => (/^\//.test(value) ? pathOf(value) : value), {
    NSPasteboard: { generalPasteboard: board },
    NSPasteboardItem: {
      alloc: {
        get init() {
          return newItem();
        },
      },
    },
    NSMutableArray: {
      alloc: {
        get init() {
          const items = [];
          return {
            items,
            get count() {
              return items.length;
            },
            addObject: (one) => items.push(one),
          };
        },
      },
    },
    NSArray: { arrayWithObject: (one) => [one] },
    NSMakeRange: (from, n) => [from, n],
    NSData: {
      dataWithContentsOfFile: (path) => (files.has(path) ? data(files.get(path)) : null),
    },
    NSAppleEventDescriptor: descriptor,
    NSAppleScript: { alloc: { initWithSource: appleScript } },
  });
  const run = runInNewContext(script + '\npowerpoint', {
    ObjC: { import() {} },
    $,
    Ref: () => [],
    Path: (path) => path,
  });
  const guard = ['deck.pptx', '/qa/deck.pptx'];
  return {
    ...f,
    board,
    files,
    opened,
    log,
    ids: () => names(f.slides),
    call: (op, q) => JSON.parse(JSON.stringify(run(f.app, { op, guard, ...q }) ?? null)),
    clipboard: () => board.items[0]?.dataForType('public.utf8-plain-text')?.bytes,
  };
}

test('Mac PowerPoint keeps a copy of slides before it takes them out, and puts them back', () => {
  const mac = macWithClipboard();
  const { order, kept } = mac.call('remove', { ids: ['3', '2'], folder: '/keep' });
  assert.deepEqual(order, ['1', '2', '3', '4']);
  // The package says of itself that it may hold macros, so it opens under that name only.
  assert.deepEqual(kept, [
    { id: '2', file: '0.pptm' },
    { id: '3', file: '1.pptm' },
  ]);
  assert.deepEqual(mac.log, ['copy 2', 'copy 3', 'delete 3', 'delete 2']);
  assert.deepEqual([...mac.files.keys()], ['/keep/0.pptm', '/keep/1.pptm']);
  assert.deepEqual(mac.ids(), [1, 4]);
  assert.equal(mac.clipboard(), 'what the person copied');
  mac.log.length = 0;
  const { ids } = mac.call('restore', {
    slides: [
      { id: '2', file: '/keep/0.pptm', after: ['1'] },
      { id: '3', file: '/keep/1.pptm', after: ['2', '1'] },
    ],
  });
  assert.deepEqual(ids, { 2: '101', 3: '102' });
  assert.deepEqual(mac.log, [
    ...['open 2', 'copy 2', 'paste 2 as 101', 'close 2', 'move 101 before 4'],
    ...['open 3', 'copy 3', 'paste 3 as 102', 'close 3', 'move 102 before 4'],
  ]);
  assert.deepEqual(mac.ids(), [1, 101, 102, 4]);
  assert.equal(mac.clipboard(), 'what the person copied');
});

const CREAM = { from: [255, 244, 214] };
const NIGHT = { type: 'fill gradient', from: [24, 38, 45], to: [36, 71, 168] };
/** What a slide looks like besides its objects. */
const lookOf = (slide) => {
  const { type, foreColor, backColor } = slide.background.fillFormat;
  const fill = [type, ...foreColor(), ...(type === 'fill gradient' ? backColor() : [])].join();
  return {
    fill: slide.followMasterBackground() ? 'master' : fill,
    drawings: slide.displayMasterShapes(),
    layout: Object.keys(LAYOUTS).find((name) => LAYOUTS[name] === slide.customLayout()),
  };
};

test('Mac PowerPoint gives copies and slides that come back what it leaves out itself', () => {
  const looks = {
    2: { background: CREAM, drawings: false },
    3: { background: NIGHT, layout: LAYOUTS.second },
    4: { layout: LAYOUTS.second },
  };
  const before = macWithClipboard([1, 2, 3, 4], { looks }).slides.map(lookOf);
  const mac = macWithClipboard([1, 2, 3, 4], { looks });
  mac.call('duplicate', { id: '2', after: '2' });
  mac.call('duplicate', { id: '3', after: '3' });
  assert.deepEqual(mac.ids(), [1, 2, 101, 3, 102, 4]);
  const now = mac.slides.map(lookOf);
  assert.deepEqual([now[2], now[4]], [before[1], before[2]]);
  // The first ones stay as they were.
  assert.deepEqual([now[1], now[3]], [before[1], before[2]]);
  const again = macWithClipboard([1, 2, 3, 4], { looks });
  const { kept } = again.call('remove', { ids: ['2', '3'], folder: '/keep' });
  assert.deepEqual(kept, [
    { id: '2', file: '0.pptm' },
    { id: '3', file: '1.pptm', like: '4' },
  ]);
  const slides = kept.map((one, i) => ({ ...one, file: `/keep/${one.file}`, after: ['1'] }));
  again.call('restore', { slides: slides.reverse() });
  assert.deepEqual(again.slides.map(lookOf), before);
});

test('Mac PowerPoint takes out nothing that it couldn’t put back as it was', () => {
  const LOOKS = /这个窗口没法原样恢复这一页的背景或母版/;
  const picture = { background: { type: 'fill picture' } };
  const mac = macWithClipboard([1, 2, 3, 4, 5], {
    looks: {
      2: picture,
      3: { layout: LAYOUTS.second },
      4: { layout: LAYOUTS.secondCover },
      5: { layout: LAYOUTS.secondOwn },
    },
  });
  for (const id of ['2', '3', '4', '5'])
    assert.throws(() => mac.call('remove', { ids: ['1', id], folder: '/keep' }), LOOKS);
  assert.throws(() => mac.call('duplicate', { id: '2', after: '2' }), LOOKS);
  assert.deepEqual(mac.ids(), [1, 2, 3, 4, 5]);
  assert.deepEqual(mac.log, []);
  assert.equal(mac.clipboard(), 'what the person copied');
});

test('Mac PowerPoint takes out no slide whose design would go with it', () => {
  const second = { layout: LAYOUTS.second };
  const looks = { 3: second, 4: second };
  const before = macWithClipboard([1, 2, 3, 4], { looks }).slides.map(lookOf);
  const mac = macWithClipboard([1, 2, 3, 4], { looks });
  assert.throws(
    () => mac.call('remove', { ids: ['1', '2'], folder: '/keep' }),
    /这个窗口没法原样恢复这一页的背景或母版/,
  );
  assert.deepEqual(mac.log, []);
  // While another slide has it, it is there when the slide comes back.
  const { kept } = mac.call('remove', { ids: ['1'], folder: '/keep' });
  assert.deepEqual(kept, [{ id: '1', file: '0.pptm' }]);
  mac.call('restore', { slides: [{ ...kept[0], file: '/keep/0.pptm', after: [] }] });
  assert.deepEqual(mac.slides.map(lookOf), before);
  // With all of the slides gone the design stays.
  const plain = macWithClipboard([1, 2]);
  assert.equal(plain.call('remove', { ids: ['1', '2'], folder: '/keep' }).kept.length, 2);
});

test('Mac PowerPoint takes out what was made here without a copy, whatever it looks like', () => {
  const looks = { 1: { layout: LAYOUTS.second }, 2: { background: { type: 'fill picture' } } };
  const mac = macWithClipboard([1, 2, 3], { looks, packages: false });
  assert.equal(mac.call('remove', { ids: ['2', '1'] }), null);
  assert.deepEqual(mac.log, ['delete 2', 'delete 1']);
  assert.throws(() => mac.call('remove', { ids: ['9'] }), /目标页面已经删除/);
});

test('Mac PowerPoint keeps the page of new slides', () => {
  const mac = macWithClipboard([1, 2]);
  const deck = macWithClipboard([7, 8], {
    looks: { 7: { background: NIGHT }, 8: { background: CREAM } },
  });
  const source = { name: () => 'new.pptx', fullName: () => '/in/new.pptx', slides: deck.slides };
  mac.app.open = (path) => void mac.opened.set(path.split('/').pop(), source);
  const target = { slideIds: ['1', '2'], size: { width: 720, height: 405 } };
  mac.call('append', { file: '/in/new.pptx', count: 2, target, afterSlideId: '1' });
  assert.deepEqual(mac.ids(), [1, 101, 102, 2]);
  assert.deepEqual(mac.slides.slice(1, 3).map(lookOf), deck.slides.map(lookOf));
});

test('Mac PowerPoint puts a slide back at the front when nothing before it is left', () => {
  const mac = macWithClipboard();
  mac.call('remove', { ids: ['1'], folder: '/keep' });
  mac.call('restore', { slides: [{ id: '1', file: '/keep/0.pptm', after: [] }] });
  assert.deepEqual(mac.ids(), [101, 2, 3, 4]);
});

test('Mac PowerPoint closes the kept slide again when it can’t be put back', () => {
  const mac = macWithClipboard();
  mac.call('remove', { ids: ['2'], folder: '/keep' });
  mac.app.pasteObject = () => {
    throw Error('Parameter error.');
  };
  const slides = [{ id: '2', file: '/keep/0.pptm', after: ['1'] }];
  assert.throws(() => mac.call('restore', { slides }), /Parameter error/);
  assert.equal(mac.opened.size, 0);
  assert.deepEqual(mac.ids(), [1, 3, 4]);
  assert.equal(mac.clipboard(), 'what the person copied');
});

test('Mac PowerPoint puts all of the slides back or none, so that it can be tried again', () => {
  const mac = macWithClipboard();
  mac.call('remove', { ids: ['2', '3'], folder: '/keep' });
  const slides = ['2', '3'].map((id, i) => ({ id, file: `/keep/${i}.pptm`, after: ['2', '1'] }));
  const { pasteObject } = mac.app;
  let pastes = 0;
  mac.app.pasteObject = (...args) => {
    if (++pastes === 2) throw Error('Parameter error.');
    return pasteObject(...args);
  };
  assert.throws(() => mac.call('restore', { slides }), /Parameter error/);
  assert.deepEqual(mac.ids(), [1, 4]);
  mac.call('restore', { slides });
  assert.equal(mac.ids().length, 4);
  assert.equal(mac.clipboard(), 'what the person copied');
});

test('Mac PowerPoint deletes nothing it can’t keep a copy of', () => {
  const mac = macWithClipboard([1, 2], { packages: false });
  assert.throws(
    () => mac.call('remove', { ids: ['1'], folder: '/keep' }),
    /PowerPoint 没有交出可以留底的页面，没有删除。/,
  );
  assert.deepEqual(mac.ids(), [1, 2]);
  assert.equal(mac.clipboard(), 'what the person copied');
  assert.throws(() => mac.call('remove', { ids: ['9'], folder: '/keep' }), /目标页面已经删除/);
  assert.throws(
    () => mac.call('remove', { guard: ['other.pptx', ''], ids: ['1'], folder: '/keep' }),
    /已发生变化/,
  );
});

test('Mac PowerPoint copies a slide to where it belongs, and gives the clipboard back', () => {
  const mac = macWithClipboard();
  mac.call('duplicate', { id: '2', after: '2' });
  assert.deepEqual(mac.log, ['copy 2', 'paste 2 as 101', 'move 101 before 3']);
  assert.deepEqual(mac.ids(), [1, 2, 101, 3, 4]);
  mac.call('duplicate', { id: '4', after: null });
  assert.deepEqual(mac.ids(), [102, 1, 2, 101, 3, 4]);
  // At the end it is where it was pasted.
  mac.log.length = 0;
  mac.call('duplicate', { id: '1', after: '4' });
  assert.deepEqual(mac.log, ['copy 1', 'paste 1 as 103']);
  assert.equal(mac.clipboard(), 'what the person copied');
  assert.throws(() => mac.call('duplicate', { id: '9', after: null }), /目标页面已经删除/);
  assert.throws(() => mac.call('duplicate', { id: '1', after: '9' }), /目标页面已经删除/);
  assert.throws(
    () => mac.call('duplicate', { guard: ['other.pptx', ''], id: '1', after: null }),
    /已发生变化/,
  );
  assert.equal(mac.ids().length, 7);
});

/** Slides whose objects can be added and deleted: how each was made, and what was set on it. */
function withObjects({ takes = true } = {}) {
  const f = deck({ ids: [1, 2] });
  const added = [];
  const settable = (values) =>
    new Proxy(values, {
      get: (target, key) => (key in target ? () => target[key] : undefined),
      set: (target, key, value) => ((target[key] = value), true),
    });
  // PowerPoint 16.115 makes a text box only in this way. Added to a list, as other apps have it,
  // that is a “Parameter error”.
  f.app.make = ({ new: kind, at: slide, withProperties }) => {
    assert.equal(kind, 'textBox');
    if (!takes) return;
    const { shapes } = slide;
    const own = { ...withProperties, name: `TextBox ${shapes.length + 1}` };
    const font = settable({
      fontName: 'Aptos',
      fontSize: 18,
      bold: false,
      fontColor: [0, 0, 0],
    });
    const paragraphFormat = settable({ alignment: 'paragraph align left' });
    const range = settable({ content: '' });
    const frame = settable({ wordWrap: false, autoSize: 'shape to fit text' });
    const textRange = new Proxy(range, {
      get: (target, key) =>
        key === 'font' ? font : key === 'paragraphFormat' ? paragraphFormat : target[key],
    });
    const textFrame = new Proxy(frame, {
      get: (target, key) => (key === 'textRange' ? textRange : target[key]),
    });
    const shape = new Proxy(settable({ ...own, shapeType: 'shape type text box' }), {
      get: (target, key) => (key === 'textFrame' ? textFrame : target[key]),
    });
    added.push({ slide: slide.slideID(), shape, font, paragraphFormat, frame });
    shapes.push(shape);
  };
  f.app.delete = (shape) => {
    for (const { shapes } of f.slides)
      if (shapes.includes(shape)) shapes.splice(shapes.indexOf(shape), 1);
  };
  const call = (op, q) => powerpoint(f.app, { op, guard: DECK, ...q });
  return { ...f, added, call };
}

test('Mac PowerPoint puts a text box on a slide, as it was worked out', () => {
  const mac = withObjects();
  const box = {
    name: 'TrioBridge ab12',
    text: '电话 010-5555',
    left: 440,
    top: 370,
    width: 240,
    height: 24,
    fontSize: 12,
    fontColor: '#C00000',
    bold: true,
    alignment: 'Right',
  };
  mac.call('writeTexts', {
    boxes: [
      { slideId: '2', box },
      { slideId: '1', box: { ...box, fontName: 'Arial' } },
    ],
  });
  assert.deepEqual(
    mac.added.map(({ slide }) => slide),
    [2, 1],
  );
  const [{ shape, font, paragraphFormat, frame }, other] = mac.added;
  assert.equal(shape.name(), 'TrioBridge ab12');
  assert.equal(shape.textFrame.textRange.content(), '电话 010-5555');
  assert.deepEqual(
    [shape.leftPosition(), shape.top(), shape.width(), shape.height()],
    [440, 370, 240, 24],
  );
  assert.deepEqual([font.fontSize(), font.bold(), font.fontName()], [12, true, 'Aptos']);
  assert.deepEqual(plain(font.fontColor()), [192, 0, 0]);
  assert.equal(other.font.fontName(), 'Arial');
  assert.equal(paragraphFormat.alignment(), 'paragraph align right');
  assert.deepEqual([frame.wordWrap(), frame.autoSize()], [true, 'auto size none']);
  assert.throws(
    () => mac.call('writeTexts', { boxes: [{ slideId: '9', box }] }),
    /目标页面已经删除/,
  );
  assert.throws(
    () => mac.call('writeTexts', { guard: ['other.pptx', ''], boxes: [{ slideId: '1', box }] }),
    /已发生变化/,
  );
  // One that PowerPoint doesn't make is no text box, whatever it answers.
  const none = withObjects({ takes: false });
  assert.throws(
    () => none.call('writeTexts', { boxes: [{ slideId: '1', box }] }),
    /PowerPoint 没有加上文字/,
  );
});

test('Mac PowerPoint deletes the objects that are meant, and none that has taken their place', () => {
  const mac = withObjects();
  const names = () => mac.slides[0].shapes.map((shape) => shape.name());
  mac.slides[0].shapes.push({ name: () => 'Logo' }, { name: () => 'Photo' });
  const gone = (...objects) =>
    mac.call('eraseShapes', {
      objects: objects.map(([shapeId, name]) => ({ slideId: '1', shapeId, name })),
    });
  // An object is only a number in the pile here.
  assert.throws(() => gone(['3', 'Logo'], ['4', 'Chart']), /对象已经变化/);
  assert.throws(() => gone(['9', 'Logo']), /对象已经变化/);
  assert.deepEqual(names(), ['Title 1', 'Content 2', 'Logo', 'Photo']);
  gone(['1', 'Title 1'], ['3', 'Logo']);
  assert.deepEqual(names(), ['Content 2', 'Photo']);
});

test('Mac PowerPoint puts slides in a new order, and changes them where they are then', () => {
  const mac = macWithClipboard();
  const read = mac.call('presentation', { scope: 'all', guard: undefined });
  const { left } = mac.call('edit', {
    snapshot: read.snapshot,
    proposal: {
      summary: '',
      slideOrder: ['4', '1', '2', '3'],
      changes: [{ slideId: '4', shapeId: '1', text: '放到最前' }],
    },
  });
  assert.deepEqual(left, []);
  assert.deepEqual(mac.ids(), [4, 1, 2, 3]);
  assert.deepEqual(mac.log, ['move 4 before 1']);
  assert.equal(mac.texts[4]['Title 1'], '放到最前');
  // The last slide's place is reached by moving the others up.
  mac.call('edit', {
    snapshot: { ...read.snapshot, slideIds: ['4', '1', '2', '3'] },
    proposal: { summary: '', slideOrder: ['1', '2', '3', '4'], changes: [] },
  });
  assert.deepEqual(mac.ids(), [1, 2, 3, 4]);
  assert.throws(
    () =>
      mac.call('edit', {
        snapshot: { ...read.snapshot, slideIds: ['4', '1', '2', '3'] },
        proposal: { summary: '', slideOrder: ['3', '4', '1', '2'], changes: [] },
      }),
    new RegExp(CHANGED),
  );
});

test('Mac PowerPoint reads a whole deck quickly: how things look only where it is selected', () => {
  const f = deck({ ids: [1, 2, 3, 4, 5] });
  const looks = [];
  for (const slide of f.slides)
    for (const shape of slide.shapes) {
      const { font } = shape.textFrame.textRange;
      const size = font.fontSize;
      font.fontSize = () => (looks.push(slide.slideID()), size());
    }
  Object.assign(f.state, {
    kind: 'selection type shapes',
    slides: [],
    shapes: ['Content 2'],
    view: f.slides[2],
  });
  const read = JSON.parse(
    JSON.stringify(powerpoint(f.app, { op: 'presentation', scope: 'all', lean: true })),
  );
  assert.deepEqual(read.selected, ['3']);
  assert.deepEqual(read.snapshot.selectedShapeIds, ['2']);
  assert.equal(read.snapshot.typing, undefined);
  assert.deepEqual(
    read.snapshot.slides.map(({ brief = false, shapes }) => [brief, shapes[1].font?.size]),
    [
      [true, undefined],
      [true, undefined],
      [false, 20],
      [true, undefined],
      [true, undefined],
    ],
  );
  assert.deepEqual([...new Set(looks)], [3]);
  assert.equal(read.snapshot.slides[4].shapes[1].text, '第 5 页正文');
  // Slides asked for by ID are in full, or brief for a deck that is read in groups.
  const some = (q) =>
    powerpoint(f.app, { op: 'presentation', scope: 'all', guard: read.guard, ids: ['2'], ...q })
      .snapshot.slides[0];
  assert.equal(some({}).shapes[0].font.size, 40);
  assert.equal(some({ lean: true }).brief, true);
});

test('Mac PowerPoint says how large a very large deck is, and what is selected in it', () => {
  const f = deck({ ids: Array.from({ length: 400 }, (_, i) => i + 1) });
  f.state.slides = [f.slides[6]];
  const read = powerpoint(f.app, { op: 'presentation', scope: 'all', lean: true });
  assert.equal(read.sizes.length, 400);
  assert.equal(read.snapshot.slides, undefined);
  assert.deepEqual([...read.selected], ['7']);
});

test('each app says which file is in front, and nothing of what is in it', () => {
  const openFile = runInNewContext(script + '\nopenFile', { ObjC: { import() {} } });
  const file = { name: () => 'Plan', fullName: () => '/Users/ann/Plan' };
  for (const [host, key] of [
    ['word', 'activeDocument'],
    ['excel', 'activeWorkbook'],
    ['powerpoint', 'activePresentation'],
  ])
    assert.deepEqual([...openFile({ [key]: file }, host)], ['Plan', '/Users/ann/Plan'], host);
  const closed = {
    get activeDocument() {
      throw new Error('There is no document.');
    },
  };
  assert.equal(openFile(closed, 'word'), null);
});
