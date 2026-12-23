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
  const window = {
    get selection() {
      if (state.kind === 'unavailable') throw Error('PowerPoint reports no selection.');
      return {
        selectionType: () => state.kind,
        slideRange: { slides: state.slides },
        shapeRange: {
          shapes: {
            name: () => {
              if (!state.shapes.length) throw Error('No shapes are selected.');
              return state.shapes;
            },
          },
        },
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

test('Mac Apply still refuses a changed, deleted or moved slide, and writes nothing', async (t) => {
  for (const [change, message, edit] of [
    [
      'its text was edited',
      CHANGED,
      (f) => {
        f.texts[256]['Content 2'] = '手动改过的正文';
      },
    ],
    ['the slides were reordered', CHANGED, (f) => f.slides.reverse()],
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
      assert.throws(apply, { message });
      assert.equal(f.texts[256]['Title 1'], '第 256 页标题');
    });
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

test('Mac details are refused for another presentation or a slide that is gone', () => {
  assert.throws(
    () => detailsOf(richDeck(), ['257'], ['other.pptx', '/qa/other.pptx']),
    /已发生变化/,
  );
  assert.throws(() => detailsOf(richDeck(), ['300']), new RegExp(DELETED));
});
