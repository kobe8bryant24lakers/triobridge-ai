// The steps that the page asks for in a document (src/document/types.ts). They are checked here:
// nothing else reaches Word. A helper has 95 seconds: what it doesn't come to goes to the next one.
import { isDeepStrictEqual } from 'node:util';
import { fields, isColor, like, listOf, maybe, number, oneOf, whole, yesOrNo } from './checks.mjs';

const invalid = () => Error('要对文档做的改动无效。');
const OTHER_DOCUMENT = '当前是另一个文档，没有改动。请回到原来的文档再试。';
const MOST_PARAGRAPHS = 1_000_000;
/** As many paragraphs or rows at once. */
const MANY = 20_000;

/** Words as Word has them: with tabs and line breaks, and no other signs of its own. */
const words =
  (least = 0, most = 200_000) =>
  (value) =>
    typeof value === 'string' &&
    value.length >= least &&
    value.length <= most &&
    !/[\u0000-\u0008\u000c\u000e-\u001f]/.test(value);
const at = whole(1, MOST_PARAGRAPHS);
const side = oneOf('before', 'after');
/** Some characters of a text, from one to another. */
const part = (value) =>
  fields({ from: whole(0, 1e6), to: whole(0, 1e6) })(value) && value.from <= value.to;
const LOOKS = {
  ...{ bold: yesOrNo, italic: yesOrNo, underline: yesOrNo, strike: yesOrNo, color: isColor },
  highlight: oneOf('none', 'yellow', 'green', 'turquoise', 'pink', 'blue', 'red', 'gray'),
  ...{ size: number(1, 1638), font: words(1, 80) },
  align: oneOf('left', 'center', 'right', 'justify'),
  ...{ before: number(0, 1584), after: number(0, 1584), line: number(0.1, 132) },
  ...{ left: number(-1584, 1584), first: number(-1584, 1584) },
};
const isLook = fields(
  Object.fromEntries(Object.entries(LOOKS).map(([key, is]) => [key, maybe(is)])),
  true,
);
const isKey = oneOf(
  ...['normal', 'title', 'subtitle', 'quote', 'caption', 'list bullet', 'list number'],
  ...Array.from({ length: 9 }, (_, i) => `heading ${i + 1}`),
);
const isStyle = (value) =>
  fields({ key: isKey }, true)(value) || fields({ name: words(1, 255) }, true)(value);
const isItem = fields({ depth: whole(0, 8), ordered: yesOrNo, first: maybe(yesOrNo) }, true);
const isPart = fields(
  {
    text: words(),
    look: maybe(isLook),
    link: maybe(like(/^https?:\/\/[^\s"<>]{1,2000}$/i)),
  },
  true,
);
const isParagraph = fields(
  { parts: listOf(isPart, 0, 5000), style: isStyle, item: maybe(isItem), look: maybe(isLook) },
  true,
);
/** Rows of the same length. */
const isRows = (value) =>
  listOf(listOf(words(), 1, 63), 1, MANY)(value) &&
  value.every((row) => row.length === value[0].length);
const isChange = fields({
  kind: oneOf('added', 'deleted', 'looks'),
  text: words(),
  author: maybe(words()),
});
const table = whole(1, 100_000);
const id = like(/^[\w{}-]{1,80}$/);

/** What each step has to say. */
const KINDS = {
  words: {
    at,
    was: words(),
    edits: listOf(fields({ from: whole(0, 1e6), to: whole(0, 1e6), text: words() }, true), 1, MANY),
  },
  add: { at, side, was: words(), paragraphs: listOf(isParagraph, 1, MANY) },
  remove: { at, was: listOf(words(), 1, MANY) },
  move: { at, was: listOf(words(), 1, MANY), to: at, side, beside: words() },
  dress: {
    ...{ at, was: words(), style: maybe(isStyle), item: maybe(isItem) },
    ...{ look: maybe(isLook), part: maybe(part) },
  },
  addTable: { at, side, was: words(), rows: isRows },
  removeTable: { table },
  addRows: { table, at, side, rows: isRows },
  removeRows: { table, at, count: at },
  addColumn: { table, at, side, cells: listOf(words(), 1, MANY) },
  removeColumn: { table, at },
  comment: { at, was: words(), part: maybe(part), text: words(1) },
  uncomment: { id },
  reply: { id, text: words(1) },
  resolve: { id, on: yesOrNo },
  tracked: { at, count: whole(0, MOST_PARAGRAPHS) },
  settle: {
    ...{ at, count: whole(0, MOST_PARAGRAPHS), how: oneOf('accept', 'reject') },
    keep: maybe(listOf(isChange, 0, MANY)),
  },
  select: { at, to: at },
};
/** Whether what a step changes is in the text it is about. */
function fits(step) {
  const { length } = step.was ?? '';
  if (step.do === 'words')
    return step.edits.every(
      ({ from, to }, i) => from <= to && to <= length && from >= (step.edits[i - 1]?.to ?? 0),
    );
  return !step.part || step.part.to <= length;
}
/** The steps with nothing but what is known of them. */
export function checkedSteps(steps) {
  if (!Array.isArray(steps)) throw invalid();
  return steps.map((step) => {
    const kind = Object.hasOwn(KINDS, step?.do) ? KINDS[step.do] : undefined;
    if (!kind || !fields(kind)(step)) throw invalid();
    const own = Object.keys(kind).flatMap((key) =>
      step[key] === undefined ? [] : [[key, step[key]]],
    );
    const checked = { do: step.do, ...Object.fromEntries(own) };
    if (!fits(checked)) throw invalid();
    return checked;
  });
}

/**
 * A list within one of the other kind, such as bullets below a number, is a list of its own in Word
 * and only stands further in. Its items are below that one all the same.
 */
function withNested(paragraphs) {
  let [depth, left] = [0, 0];
  paragraphs.forEach((one, i) => {
    const before = paragraphs[i - 1];
    const own = one.look?.left ?? 0;
    if (!one.item || !before?.item || one.item.depth) return void (depth = 0);
    const isOther = before.item.ordered !== one.item.ordered;
    if (isOther && own >= (before.look?.left ?? 0) + 18)
      [depth, left] = [before.item.depth + 1, own];
    else if (isOther || own !== left) depth = 0;
    if (depth) one.item = { ...one.item, depth };
  });
}
const NOT_DONE = 'Word 没有完成这项操作。';
/**
 * Word for Mac takes a sixtieth of a second for a question, however small it is, and answers many
 * who ask at once as quickly as one. What has to be asked one by one is shared among helpers.
 */
const HELPERS = 8;
/** Less isn't worth a helper of its own, and more takes one too long. */
const [LEAST, MOST] = [4, 60];
async function shared(items, ask, weightOf = () => 1) {
  const total = items.reduce((sum, one) => sum + weightOf(one), 0);
  const size = Math.min(MOST, Math.max(LEAST, Math.ceil(total / HELPERS)));
  const parts = [];
  let left = 0;
  for (const one of items) {
    if (left <= 0) {
      parts.push([]);
      left = size;
    }
    parts[parts.length - 1].push(one);
    left -= weightOf(one);
  }
  const told = parts.map(() => []);
  let next = 0;
  const help = async () => {
    for (let at = next++; at < parts.length; at = next++)
      while (told[at].length < parts[at].length) {
        const some = await ask(parts[at].slice(told[at].length));
        if (!some.length) throw Error(NOT_DONE);
        told[at].push(...some);
      }
  };
  await Promise.all(Array.from({ length: HELPERS }, help));
  return told.flat();
}
/** What one helper found to be too much for it: the tracked changes, the fields and the comments. */
async function gathered(office, guard, { lists, left, paragraphs, comments, ...many }) {
  const { counts, length, words } = many;
  const names = left.map(({ name }) => name);
  const ask = async (numbers, about) =>
    (await office('documentParts', { guard, ...about, numbers })).parts;
  const [from, to] = names.length ? paragraphs : [0, -1];
  const numbers = Array.from({ length: to - from + 1 }, (_, i) => from + i);
  const parts = await shared(numbers, (some) => ask(some, { names }));
  const notes = await shared([...Array(comments).keys()], (some) => ask(some, {}));
  // What goes over several paragraphs is in each of them.
  const unique = (all) => [...new Map(all.map((one) => [JSON.stringify(one), one])).values()];
  const found = left.map(({ name, before, behind }, i) => [
    name,
    unique([...before, ...parts.flatMap((part) => part[i]), ...behind]),
  ]);
  const all = { ...lists, ...Object.fromEntries(found) };
  return { guard, lists: all, counts, length, words, notes };
}

/**
 * Reads the open document, with as many helpers as it takes. `known` is what was found out about
 * the document that was read last: what is still as it was needn't be asked again.
 */
export async function readAll(office, known) {
  let read = await office('document', known ? { known } : {});
  // Somebody may be writing in it meanwhile: then some of it is missing again.
  for (let tries = 0; read.many; tries++) {
    if (tries === 3) throw Error(NOT_DONE);
    read = await office('document', { known: await gathered(office, read.guard, read.many) });
  }
  const { info, stretches, whole, numbers, guard } = read;
  if (stretches) {
    const [looks, { headers, ...besides }] = await Promise.all([
      shared(
        stretches,
        async (some) => (await office('documentLooks', { guard, stretches: some, whole })).looks,
        ({ length }) => length,
      ),
      office('documentBesides', { guard, numbers }),
    ]);
    looks.flat().forEach((look, i) => Object.assign(info.paragraphs[i], look));
    headers.forEach((header, i) => header && Object.assign(info.tables[i], { header }));
    Object.assign(info, besides);
  }
  // On Windows a helper reads as much as it comes to, and the next one goes on.
  for (let { next } = read; next;) {
    const more = await office('document', { from: next });
    if (!isDeepStrictEqual(more.guard, guard)) throw Error(OTHER_DOCUMENT);
    if (!more.info.paragraphs.length) break;
    read.info.paragraphs.push(...more.info.paragraphs);
    ({ next } = more);
  }
  withNested(info.paragraphs);
  return read;
}

/**
 * Carries checked steps out in the document with this guard. When one can't be carried out, those
 * before it are done, and `failed` says why it stopped.
 */
export async function runSteps(office, guard, steps, track, known) {
  const replies = [];
  let failed;
  let tries = 0;
  do {
    let got;
    try {
      const left = steps.slice(replies.length);
      got = await office('documentRun', { guard, steps: left, track, ...(known && { known }) });
      if (got.many) {
        if (++tries > 3) throw Error(NOT_DONE);
        known = await gathered(office, guard, got.many);
        continue;
      }
    } catch (error) {
      // What earlier ones did is there.
      if (!replies.length) throw error;
      failed = error.message;
      known = undefined;
      break;
    }
    replies.push(...got.replies);
    failed = got.failed ?? undefined;
    known = got.known ?? undefined;
    if (!got.replies.length && steps.length) failed ??= NOT_DONE;
  } while (replies.length < steps.length && failed === undefined);
  return { replies, ...(failed !== undefined && { failed }), ...(known && { known }) };
}
