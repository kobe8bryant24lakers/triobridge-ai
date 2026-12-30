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

/** Reads the open document, as many helpers as it takes. */
export async function readAll(office) {
  const read = await office('document', {});
  for (let { next } = read; next;) {
    const more = await office('document', { from: next });
    if (!isDeepStrictEqual(more.guard, read.guard)) throw Error(OTHER_DOCUMENT);
    if (!more.info.paragraphs.length) break;
    read.info.paragraphs.push(...more.info.paragraphs);
    ({ next } = more);
  }
  return read;
}

/**
 * Carries checked steps out in the document with this guard. When one can't be carried out, those
 * before it are done, and `failed` says why it stopped.
 */
export async function runSteps(office, guard, steps, track) {
  const replies = [];
  let failed;
  do {
    let got;
    try {
      got = await office('documentRun', { guard, steps: steps.slice(replies.length), track });
    } catch (error) {
      // What earlier ones did is there.
      if (!replies.length) throw error;
      failed = error.message;
      break;
    }
    replies.push(...got.replies);
    failed = got.failed ?? undefined;
    if (!got.replies.length && steps.length) failed ??= 'Word 没有完成这项操作。';
  } while (replies.length < steps.length && failed === undefined);
  return { replies, ...(failed !== undefined && { failed }) };
}
