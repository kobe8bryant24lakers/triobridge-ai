// The whole document, through Word's scripting. What is done is worked out by the page
// (src/agent/doc): here each step is only carried out. The build puts this behind office-mac.js,
// whose `fail`, `optional`, `documentKey` and `wordDocument` it needs.
//
// Word counts places in characters from the beginning of the text. The end of a cell is one of
// them, though it reads as two. What a tracked change deletes is still there, and the code of a
// field takes room that nobody sees. So the text of a paragraph and the places of its characters
// are worked out together, and a step is only done where both are certain.

const WD_NO_DOCUMENT = '请先在 Word 中打开一个文档。';
const WD_OTHER_DOCUMENT = '当前是另一个文档，没有改动。请回到原来的文档再试。';
const WD_CHANGED = '这段文字已经变了，没有改动。';
const WD_HAS_OBJECTS = '这些文字中间有脚注、图片或域，没有改动。';
const WD_LOCKED = '文档不能编辑。请先允许编辑，再试一次。';
const WD_REFUSED = 'Word 没有接受这项改动。';
// A helper has 95 seconds. It stops in time, and is asked for the rest.
const WD_SECONDS = 40;
const WD_READS = ['tracked', 'select'];

const WD_STYLES = {
  normal: 'style normal',
  title: 'style title',
  subtitle: 'style subtitle',
  quote: 'style quote',
  caption: 'style caption',
  'list bullet': 'style list bullet',
  'list number': 'style list number',
};
for (let level = 1; level <= 9; level++) WD_STYLES['heading ' + level] = 'style heading' + level;
// What they are called where Word answers with a name.
const WD_NAMES = {
  ...{ Normal: 'normal', 正文: 'normal', Title: 'title', 标题: 'title' },
  ...{ Subtitle: 'subtitle', 副标题: 'subtitle', Quote: 'quote', 引用: 'quote' },
  ...{ Caption: 'caption', 题注: 'caption', 'List Bullet': 'list bullet' },
  ...{ 列表项目符号: 'list bullet', 'List Number': 'list number', 列表编号: 'list number' },
};
const WD_LIGHTS = {
  ...{ yellow: 'yellow', 'dark yellow': 'yellow', 'bright green': 'green', green: 'green' },
  ...{ turquoise: 'turquoise', teal: 'turquoise', pink: 'pink', violet: 'pink', blue: 'blue' },
  ...{ 'dark blue': 'blue', red: 'red', 'dark red': 'red', gray25: 'gray', gray50: 'gray' },
};
const WD_PENS = {
  ...{ none: 'no highlight', yellow: 'yellow', green: 'bright green', turquoise: 'turquoise' },
  ...{ pink: 'pink', blue: 'blue', red: 'red', gray: 'gray25' },
};
const WD_ALIGNS = {
  left: 'align paragraph left',
  center: 'align paragraph center',
  right: 'align paragraph right',
  justify: 'align paragraph justify',
};
// Signs in Word's texts that stand for a footnote, a picture, a break and the like, and the one
// that ends a comment.
const WD_SIGNS = /[\u0000-\u0008\u000c\u000e-\u001f\ufffc]/;
const WD_COMMENT = '\u0005';
// Several values at once.
const WD_MIXED = 9999999;

function wordAll(a, q) {
  if (WD_SHARES[q.op]) return WD_SHARES[q.op](a, wdAgain(a, q.guard), q);
  if (!a.documents.length) fail(WD_NO_DOCUMENT);
  const key = documentKey(a.activeDocument);
  const isKnown = q.known && JSON.stringify(q.known.guard) === JSON.stringify(key);
  const open = wordDocumentKeys(a);
  const page = { a, doc: wordDocument(a, key, open), track: q.track };
  // Showing the original, Word tells that as well. What is there by now is what changes are about.
  const { view } = a.activeWindow;
  if (String(optional(() => view.revisionsView(), '')) === 'revisions view original')
    optional(() => (view.revisionsView = 'revisions view final'), null);
  if (isKnown) page.known = q.known;
  // What others were asked for comes as plain lists.
  page.notes = (page.known || {}).notes;
  if (page.notes) page.known.lists = wdWhole(page.known.lists, page.known.counts);
  if (q.op === 'document') return { guard: key, open, ...wdOrShare(page, () => wdRead(page, key)) };
  // The rows of a table can only be added where the cursor is: the document has to be in front.
  if (JSON.stringify(q.guard) !== JSON.stringify(key))
    return { replies: [], failed: WD_OTHER_DOCUMENT };
  const { doc } = page;
  const writes = q.steps.some((step) => !WD_READS.includes(step.do));
  if (writes && wdIsLocked(doc)) return { replies: [], failed: WD_LOCKED };
  const { many } = q.steps.length ? wdOrShare(page, () => wdNow(page)) : {};
  if (many) return { guard: key, many };
  const until = Date.now() + WD_SECONDS * 1000;
  const tracking = Boolean(doc.trackRevisions());
  const replies = [];
  let failed = null;
  if (writes && tracking !== q.track) doc.trackRevisions = q.track;
  try {
    // All tracked changes at once, instead of from one place to another.
    if (q.steps.length === 3 && wdIsAll(page, q.steps) && !wdHasOthers(a, doc)) {
      wdSettleAll(page, q.steps[0].how);
      wdForget(page, 0, page.known.length);
      q.steps.splice(0, 3).forEach(() => replies.push({}));
    }
    for (const step of q.steps) {
      if (replies.length && Date.now() > until) break;
      try {
        replies.push(wdCarry(page, step) || {});
      } catch (error) {
        const message = String(error.message || '');
        failed = /[\u3400-\u9fff]/.test(message) ? message : WD_REFUSED;
        break;
      }
    }
  } finally {
    if (writes && tracking !== q.track) doc.trackRevisions = tracking;
  }
  return { replies, failed, known: optional(() => wdKnown(page, key), null) };
}
/** What the next helper needn't ask for again, as long as the text stays the same. */
function wdKnown({ doc, known }, guard) {
  const { raw, end } = wdSaid(doc.textObject);
  return known && known.length === end ? { ...known, words: wdNameOf(raw), guard } : null;
}
/** Does something with the text, or says what of it others have to ask for before. */
function wdOrShare(page, act) {
  page.most = WD_FEW;
  try {
    return act();
  } catch (error) {
    if (error.many) return { many: error.many };
    throw error;
  } finally {
    page.most = undefined;
  }
}
/** The document that one helper has found, for another, wherever that is by now. */
function wdAgain(a, guard) {
  const doc = a.documents.byName(guard[1]);
  const isSame = optional(() => JSON.stringify(documentKey(doc)) === JSON.stringify(guard), false);
  return isSame ? doc : wordDocument(a, guard);
}
/** What several helpers do at once. */
const WD_SHARES = {
  documentParts: wdParts,
  documentLooks: wdLooks,
  documentBesides: wdBesides,
};
/** What some paragraphs have of the lists with these names, or some of the comments. */
function wdParts(_, doc, { names, numbers }) {
  if (!names) return { parts: numbers.map((i) => wdNote(doc, i)) };
  const ranges = numbers.map((i) => doc.paragraphs[i].textObject);
  return { parts: ranges.map((range) => names.map((name) => wdAllIn(range, name))) };
}
/** How some of the paragraphs look, as far as it gets. */
function wdLooks(a, doc, { stretches, whole }) {
  const until = Date.now() + WD_SECONDS * 1000;
  const looks = [];
  for (const own of stretches) {
    if (looks.length && Date.now() > until) break;
    looks.push(wdLooksOf(a, doc, own, whole));
  }
  return { looks };
}
const wdIsLocked = (doc) =>
  Boolean(optional(() => doc.readOnly(), false)) ||
  !['no document protection', 'allow only revisions'].includes(
    String(optional(() => doc.protectionType(), 'no document protection')),
  );

// What there is.

/**
 * The same of all elements: at once where Word can do that, or else of one after the other. Of what
 * is inside of them it only gives a list of nothing. Of paragraphs, fields and tracked changes
 * nothing is asked at once: the more there are, the longer it takes for each.
 */
function wdEach(all, count, read) {
  if (!count) return [];
  const some = optional(() => read(all), null);
  if (Array.isArray(some) && some.length === count && some.every((one) => one != null)) return some;
  const each = [];
  for (let i = 0; i < count; i++) each.push(optional(() => read(all[i]), null));
  return each;
}
/** Where a range is and what it reads, in one question. */
function wdSaid(range) {
  const { content, startOfContent, endOfContent, ...said } = range.properties();
  return { ...said, start: startOfContent, end: endOfContent, raw: String(content || '') };
}
const WD_ADDED = ['revision insert', 'revision move to', 'revision cell insertion'];
const WD_DELETED = ['revision delete', 'revision move from', 'revision cell deletion'];
/** The end of a cell or a row reads as two signs, and is one. */
const wdSigns = (raw) => raw.match(/\r\u0007|[\s\S]/g) || [];
/**
 * A tracked change by its number in a text: its places are where it begins and ends, and what is
 * behind each mark that it deletes, unless something in it can't be told its place. `marks` says of
 * each what it ends: a paragraph, or a cell or a row.
 */
function wdChange(range, i) {
  const own = range.revisions[i];
  const type = own.revisionType();
  if (type == null) return null;
  const isDeleted = WD_DELETED.includes(String(type));
  const kind = isDeleted ? 'deleted' : WD_ADDED.includes(String(type)) ? 'added' : 'looks';
  const said = optional(() => wdSaid(own.textObject), null);
  if (!said || said.start == null) return { kind, places: [], isOpen: true };
  const { start, end, raw } = said;
  const signs = isDeleted ? wdSigns(raw) : [];
  const isOpen = isDeleted && signs.length !== end - start;
  const ends = signs.flatMap((sign, n) => (sign[0] === '\r' && !isOpen ? [start + n + 1] : []));
  const marks = ends.map((place) => (signs[place - start - 1] === '\r' ? 'p' : 'c')).join('');
  return { kind, places: [start, end, ...ends], marks, ...(isOpen && { isOpen }) };
}
/** A field: its code with the signs around it, and the sign behind what it shows. */
function wdField(range, i) {
  const own = range.fields[i];
  const { start: code } = wdSaid(own.fieldCode);
  const { start, end } = optional(() => wdSaid(own.resultRange), {});
  const isThere = [code, start, end].every((one) => typeof one === 'number');
  return { places: isThere ? [code - 1, start, end, end + 1] : [] };
}
const wdNote = (doc, i) => {
  const own = doc.wordComments[i];
  const { start, end } = optional(() => wdSaid(own.scope), {});
  const isThere = typeof start === 'number';
  return { text: String(own.commentText.content() || ''), places: isThere ? [start, end] : [] };
};

/**
 * What Word only tells of one after the other. By its number in the document that takes the longer
 * the more there are before it, and by its number in its paragraph it is there at once.
 */
const WD_LISTS = {
  changes: { count: (doc) => doc.revisions.length, ask: wdChange },
  fields: { count: (doc) => doc.fields.length, ask: wdField },
};
/** Those of a paragraph. How many there are Word only knows of the whole document. */
function wdAllIn(range, name) {
  const all = [];
  const next = () => optional(() => WD_LISTS[name].ask(range, all.length), null);
  for (let one = next(); one && all.length < WD_MANY; one = next()) all.push(one);
  return all;
}
const WD_MANY = 10000;
/** What several paragraphs have of them. What goes over some of them is in each. */
function wdUnique(all) {
  const seen = new Set();
  return all.filter((one) => {
    const name = JSON.stringify(one);
    return !seen.has(name) && seen.add(name);
  });
}
/** As many paragraphs one helper asks about. More are shared among several. */
const WD_FEW = 12;
const wdMoved = (one, by) => ({ ...one, places: one.places.map((place) => place + by) });
/**
 * Keeps what is known of these lists in step with the text. What is between two places was changed,
 * and what is behind them has moved. `added` is what should be there now: where it isn't, only the
 * `first` ones and the `last` ones are as they were, and what is `open` has to be asked for anew.
 */
function wdTouch(page, start, end, by, added) {
  const { known, notes = [] } = page;
  // So it is with the comments, or all of them are asked for again.
  const isApart = ([from, to]) => from === undefined || to < start || from > end;
  if (!notes.every(({ places }) => isApart(places))) page.notes = undefined;
  else if (page.notes)
    page.notes = notes.map((one) => (one.places[0] > end ? wdMoved(one, by) : one));
  if (!known) return;
  for (const [name, own] of Object.entries(known.lists)) {
    const { all } = own;
    const isBefore = ({ places }) => places.length > 0 && Math.max(...places) < start;
    const isBehind = ({ places }) => places.length > 0 && Math.min(...places) > end;
    const until = all.findIndex((one) => !isBefore(one));
    const first = until < 0 ? all.length : until;
    let last = 0;
    while (last < all.length - first && isBehind(all[all.length - 1 - last])) last++;
    const isFree = first + last === all.length;
    const more = (added || {})[name] || [];
    const behind = all.slice(all.length - last).map((one) => wdMoved(one, by));
    known.lists[name] = {
      all: [...all.slice(0, first), ...more, ...behind],
      ...{ first: Math.min(own.first, first), last: Math.min(own.last, last) },
      ...{ isWhole: own.isWhole && isFree && added !== undefined, count: own.count + more.length },
    };
  }
  const { open } = known;
  const past = open && (open.end >= end ? open.end + by : open.end > start ? end + by : open.end);
  known.open = {
    start: open ? Math.min(open.start, start) : start,
    end: open ? Math.max(past, end + by) : end + by,
  };
  known.length += by;
  known.words = undefined;
}
/** A name for some words. */
function wdNameOf(words) {
  let [one, other] = [0x811c9dc5, 0x1505];
  for (let i = 0; i < words.length; i++) {
    const code = words.charCodeAt(i);
    one = Math.imul(one ^ code, 0x01000193);
    other = (Math.imul(other, 33) + code) | 0;
  }
  return 'c' + [one, other].map((n) => (n >>> 0).toString(16).padStart(8, '0')).join('');
}
/** The first and the last paragraph that touch a part of the text, found by halves. */
function wdAround(doc, { start, end }) {
  const { length } = doc.paragraphs;
  const reach = (place) => {
    let [low, high] = [0, length - 1];
    while (low < high) {
      const at = Math.ceil((low + high) / 2);
      if (doc.paragraphs[at].textObject.startOfContent() <= place) low = at;
      else high = at - 1;
    }
    return low;
  };
  return [Math.max(0, reach(start) - 1), Math.min(length - 1, reach(end) + 1)];
}
/**
 * The tracked changes and the fields. When a helper would have to ask about too many paragraphs for
 * them, it says so, and others do.
 */
function wdLists(page, { raw, end: length }) {
  const { doc, most, notes } = page;
  // The person may have changed something as well: then nothing says where the others went.
  const isKnown = ({ length: was, words }) => was === length && (!words || words === wdNameOf(raw));
  const known = page.known && isKnown(page.known) ? page.known : undefined;
  const [lists, counts, missing] = [{}, {}, []];
  for (const [name, { count }] of Object.entries(WD_LISTS)) {
    counts[name] = Number(optional(() => count(doc), 0)) || 0;
    const own = known && known.lists[name];
    if (!counts[name]) lists[name] = [];
    else if (own && own.isWhole && own.count === counts[name]) lists[name] = own.all;
    else missing.push(name);
  }
  const comments = most && !notes ? Number(optional(() => doc.wordComments.length, 0)) || 0 : 0;
  const isAround = known && known.open;
  const [from, to] = !missing.length
    ? [0, -1]
    : isAround
      ? wdAround(doc, known.open)
      : [0, doc.paragraphs.length - 1];
  // Those that stay stand before and behind the others.
  const left = missing.map((name) => {
    const { all, first, last } = isAround ? known.lists[name] : { all: [], first: 0, last: 0 };
    return { name, before: all.slice(0, first), behind: all.slice(all.length - last) };
  });
  if (most && to - from + 1 + comments > most) {
    const words = wdNameOf(raw);
    const many = { lists, left, counts, paragraphs: [from, to], length, words, comments };
    throw Object.assign(Error('many'), { many });
  }
  const ranges = [];
  for (let i = from; i <= to; i++) ranges.push(doc.paragraphs[i].textObject);
  for (const { name, before, behind } of left) {
    const own = ranges.flatMap((range) => wdAllIn(range, name));
    lists[name] = wdUnique([...before, ...own, ...behind]);
  }
  page.known = { lists: wdWhole(lists, counts), length };
  return { changes: page.known.lists.changes.all, fields: page.known.lists.fields.all };
}
/**
 * One change of a table may be told in two ways: as one of its looks and, by the paragraphs further
 * down in it, as a deletion within another one. Then there are more than Word counts.
 */
function wdOnce(all, count) {
  if (all.length <= count) return all;
  const at = ({ places: [start, end] }) => ({ start, end });
  const isTwin = (one) =>
    one.kind === 'deleted' &&
    all.some(
      ({ kind, places }) =>
        kind === 'looks' && places.slice(0, 2).join() === one.places.slice(0, 2).join(),
    ) &&
    all.some((other) => other !== one && other.kind === 'deleted' && wdHolds(at(other), at(one)));
  const rest = all.filter((one) => !isTwin(one));
  return rest.length < count ? all : rest;
}
const wdWhole = (lists, counts) =>
  Object.fromEntries(
    Object.entries(lists).map(([name, told]) => {
      const all = wdOnce(told, counts[name]);
      const { length } = all;
      return [name, { all, first: length, last: length, isWhole: true, count: counts[name] }];
    }),
  );
const wdChangesOf = (list) =>
  list.map(({ kind, places: [start = null, end = null, ...ends], marks = '', isOpen }) => ({
    ...{ kind, start, end },
    ends: isOpen ? undefined : ends,
    // Only these take a paragraph away: a cell stays until its row is really gone.
    joints: ends.filter((_, i) => marks[i] === 'p'),
    cells: ends.filter((_, i) => marks[i] === 'c'),
  }));
const wdDeleted = (changes) =>
  changes.filter(({ kind, start }) => kind === 'deleted' && start !== null);
/** What of fields nobody sees: their code, and the signs before, between and behind it. */
const wdCodes = (fields) =>
  fields.flatMap(({ places: [start, from, end, last] }) =>
    start === undefined ? [] : [wdFromTo(start, from), wdFromTo(end, last)],
  );
const wdFromTo = (start, end) => ({ start, end });
const wdIsIn = (place, all) => all.some(({ start, end }) => place >= start && place < end);
const wdMeets = ({ start, end }, all) => all.some((one) => one.start < end && one.end > start);

/**
 * The tables, each with its cells and where they are. One within a cell belongs to that cell.
 * `marks` are the places where cells and rows end, where the text has them.
 */
function wdTables(doc, marks = []) {
  const tables = [];
  const { length } = doc.tables;
  for (let i = 0; i < length; i++) {
    const { start, end } = wdSaid(doc.tables[i].textObject);
    const inside = marks.filter((place) => place >= start && place < end);
    const all = wdRegular(doc.tables[i], start, inside) || wdCells(doc.tables[i], start, inside);
    tables.push({
      ...{ start, end },
      cells: all.filter((one) => !all.some((other) => other !== one && wdHolds(other, one))),
    });
  }
  return tables;
}
const wdHolds = (one, other) => one.start <= other.start && one.end >= other.end;
/** The cells of a table whose rows all have as many: no question is needed for them. */
function wdRegular(table, start, marks) {
  const {
    uniform,
    numberOfRows: rows,
    numberOfColumns: columns,
  } = optional(() => table.properties(), {});
  // Behind the last cell of a row there is another mark, that of the row.
  if (!uniform || marks.length !== rows * (columns + 1)) return undefined;
  return marks.flatMap((place, n) => {
    const column = (n % (columns + 1)) + 1;
    if (column > columns) return [];
    const row = Math.floor(n / (columns + 1)) + 1;
    return [{ row, column, start: n ? marks[n - 1] + 1 : start, end: place + 1 }];
  });
}
function wdCells(table, start, marks) {
  const { cells } = table.textObject;
  const count = cells.length;
  const rows = wdEach(cells, count, (one) => one.rowIndex());
  const columns = wdEach(cells, count, (one) => one.columnIndex());
  const isWhole = marks.length === count + new Set(rows).size;
  let from = start;
  let next = 0;
  return rows.map((row, n) => {
    if (!isWhole) {
      const said = wdSaid(cells[n].textObject);
      return { row, column: columns[n], start: said.start, end: said.end };
    }
    const cell = { row, column: columns[n], start: from, end: marks[next++] + 1 };
    from = cell.end;
    if (rows[n + 1] !== row) from = marks[next++] + 1;
    return cell;
  });
}
/** The places up to `end` that are in none of some ranges. */
function wdOutside(end, ranges) {
  const inside = new Uint8Array(end);
  for (const one of ranges) inside.fill(1, Math.max(0, one.start), Math.min(end, one.end));
  const places = [];
  for (let place = 0; place < end; place++) if (!inside[place]) places.push(place);
  return places;
}
/**
 * The paragraphs with their places and what they read, from the text of the whole document: one
 * after the other they take long. Nothing, where the signs of the text can't be told their places.
 */
function wdSplit(a, doc, { raw, end }, count, gone, codes) {
  const signs = wdSigns(raw);
  // Of a table that is deleted, but still there, the ends of the cells may be in the text.
  const bare = gone.flatMap(({ start, end, cells }) =>
    [start, ...cells].map((from, i) => wdFromTo(from, i < cells.length ? cells[i] - 1 : end)),
  );
  // What is deleted and the code of a field may not be in the text, and still have their places.
  for (const hidden of [[], gone, bare, codes, [...gone, ...codes], [...bare, ...codes]]) {
    const places = wdOutside(end, hidden);
    if (places.length !== signs.length) continue;
    const list = wdByMarks(a, doc, count, gone, { places, signs });
    const marks = places.filter((_, i) => signs[i] === '\r\u0007');
    // As many may be hidden for another reason, so Word is asked about two of them, and about what
    // is behind the last table: it may not count the ends of rows.
    const around = [hidden[0], hidden[hidden.length - 1]].filter(Boolean).map((one) => one.start);
    if (around.length && marks.length) around.push(marks[marks.length - 1] + 1);
    const fits = around.every((place) => {
      const own = list && list.find((one) => one.end > place && one.isCounted);
      return own && doc.paragraphs[own.number].textObject.endOfContent() === own.end;
    });
    if (list && fits) return { list, marks };
  }
  return undefined;
}
/**
 * Cuts a text at the marks that end its paragraphs, when that gives as many as there are. One whose
 * mark is deleted Word counts as a part of the next one: here it stays on its own, and its `number`
 * is the one of that.
 */
function wdByMarks(a, doc, count, gone, { places, signs }) {
  const endsBy = (isEnd) => places.filter((_, i) => isEnd(signs[i])).map((place) => place + 1);
  let ends = endsBy((sign) => sign === '\r' || sign === '\r\u0007');
  let joints = new Set();
  // What is deleted may not be in the text.
  const lost = gone.flatMap(({ start, end, ends: own }) => {
    if (own) return own;
    const { paragraphs } = a.createRange(doc, { start, end });
    return Array.from({ length: paragraphs.length }, (_, i) =>
      paragraphs[i].textObject.endOfContent(),
    ).filter((place) => place > start && place <= end);
  });
  const all = [...new Set([...ends, ...lost])].sort((one, other) => one - other);
  const deleted = new Set(gone.flatMap((one) => one.joints));
  if (all.length === count) ends = all;
  else if (all.filter((place) => !deleted.has(place)).length === count)
    [ends, joints] = [all, deleted];
  // A break between sections ends a paragraph as well, and one between pages doesn't.
  const isRight = () => ends.filter((end) => !joints.has(end)).length === count;
  if (!isRight()) ends = endsBy((sign) => /[\r\u000c]/.test(sign));
  if (!isRight()) return undefined;
  let [next, number] = [0, 0];
  return ends.map((end, index) => {
    const from = next;
    while (next < places.length && places[next] < end) next++;
    const isCounted = !joints.has(end);
    return {
      ...{ index, number: isCounted ? number++ : number, isCounted },
      isPart: !isCounted || joints.has(ends[index - 1]),
      ...{ start: index ? ends[index - 1] : 0, end, raw: signs.slice(from, next).join('') },
    };
  });
}
/** The text of a paragraph, or of the part of one that stands for it here. */
const wdParagraph = ({ a, doc }, { number, isPart, start, end }) =>
  isPart ? a.createRange(doc, { start, end }) : doc.paragraphs[number].textObject;

/** Works out what a paragraph reads and where each of its characters is. */
function wdPlace(own, gone, codes) {
  const { start, end, raw } = own;
  // The end of a paragraph, of a cell or of a section.
  const said = raw.replace(/(?:\r\u0007|[\r\u0007\u000c])$/, '');
  const last = end - 1;
  own.isGone = wdIsIn(last, gone);
  own.objects = [];
  own.places = undefined;
  own.known = true;
  const isDeleted = wdMeets(own, gone);
  if (said.length === last - start && !isDeleted && !WD_SIGNS.test(said)) {
    own.text = said;
    return own;
  }
  const all = [];
  for (let place = start; place < last; place++) all.push(place);
  const without = (some, others) => some.filter((place) => !wdIsIn(place, others));
  const hidden = said.length === all.length ? [] : codes.filter((one) => wdMeets(own, [one]));
  // Word may leave out what is deleted, or have it in the text.
  const places = [all, without(all, gone), without(all, hidden)]
    .concat([without(without(all, hidden), gone)])
    .find(({ length }) => length === said.length);
  if (!places) {
    // Nobody can tell where its characters are: it can be read, and goes or stays as a whole.
    own.known = false;
    own.text = [...said].filter((one) => !WD_SIGNS.test(one)).join('');
    return own;
  }
  const kept = places.map((place, i) => ({ place, sign: said[i] }));
  const seen = kept.filter(({ place, sign }) => !wdIsIn(place, gone) && !WD_SIGNS.test(sign));
  own.objects = kept
    .filter(({ sign }) => WD_SIGNS.test(sign) && sign !== WD_COMMENT)
    .map(({ place }) => place)
    .concat(all.filter((place) => wdIsIn(place, hidden)))
    .filter((place) => !wdIsIn(place, gone));
  own.places = seen.map(({ place }) => place);
  own.text = seen.map(({ sign }) => sign).join('');
  return own;
}
/** The main text as it is by now: its paragraphs, in tables as well, and what of it is seen. */
function wdText(page) {
  const { a, doc } = page;
  const all = doc.paragraphs;
  const count = all.length;
  const said = wdSaid(doc.textObject);
  const lists = wdLists(page, said);
  const changes = wdChangesOf(lists.changes);
  const gone = wdDeleted(changes);
  const codes = wdCodes(lists.fields);
  const split = wdSplit(a, doc, said, count, gone, codes);
  const own = split ? split.list : [];
  for (let index = own.length; index < count; index++)
    own.push({ index, number: index, ...wdSaid(all[index].textObject) });
  const tables = wdTables(doc, split ? split.marks : []);
  // Only those that something is hidden in are looked through for it.
  const within = (one, some) => some.filter((other) => wdMeets(one, [other]));
  const list = own.map((one) => wdPlace(one, within(one, gone), within(one, codes)));
  for (const table of tables) {
    const inside = list.filter(({ start }) => start >= table.start && start < table.end);
    for (const one of inside) {
      const cell = table.cells.find(({ start, end }) => one.start >= start && one.start < end);
      if (cell) one.cell = { table, row: cell.row, column: cell.column, start: cell.start };
      else one.endsRow = true;
    }
    // A row is there as long as its end is, whatever is deleted in its cells.
    table.gone = new Set();
    for (const row of new Set(table.cells.map((cell) => cell.row))) {
      const ends = table.cells.filter((cell) => cell.row === row).map(({ end }) => end);
      // Its own mark comes right behind the last cell.
      const isGone = wdIsIn(Math.max(...ends), gone);
      if (isGone || ends.every((end) => wdIsIn(end - 1, gone))) table.gone.add(row);
    }
  }
  for (const one of list) {
    if (one.endsRow) one.hidden = true;
    else if (one.cell)
      one.hidden = one.cell.table.gone.has(one.cell.row) || (one.isGone && !one.text);
    else one.hidden = one.isGone && !one.text;
  }
  // Tables that are deleted as a whole.
  const away = tables.filter(({ cells, gone: rows }) => cells.every(({ row }) => rows.has(row)));
  const isAway = ({ start }) => wdIsIn(start, away);
  for (const one of list) {
    if (one.text || one.cell || one.endsRow || one.isGone) continue;
    const next = list[one.index + 1];
    const others = list.slice(0, one.index);
    const at = others.map(({ hidden }) => !hidden).lastIndexOf(true);
    const before = others[at];
    const between = others.slice(Math.max(0, at));
    // It only ends the words before it, whose own mark is deleted, as all is in between.
    if (before && between.every((other) => other.isGone || isAway(other))) {
      one.hidden = true;
      before.closing = one;
    }
    // The very last mark can't be deleted, and that before a table hardly: with its words it is
    // gone. Behind a table there is always one, whatever was deleted there.
    if (next && !next.cell) continue;
    const isAlone = !before || between.some((other) => other.endsRow || other.cell);
    const isCut = wdMeets({ start: one.start, end: one.end - 1 }, gone);
    const { isGone, endsRow } = others[others.length - 1] || {};
    // It ends an empty paragraph before it in the same way: that one is still there.
    const [first] = between.slice(before ? 1 : 0);
    if (first && first.isGone && first.start === first.end - 1) continue;
    // If nothing else is left, there is still one paragraph.
    if ((isCut || (isAlone && isGone && !endsRow)) && (before || next)) one.hidden = true;
  }
  const text = { said, list, tables, changes, seen: list.filter(({ hidden }) => !hidden) };
  wdCount(text);
  return text;
}
/** Tables and rows as they are seen: one that is deleted isn't counted. */
function wdCount(text) {
  const tables = text.tables.filter(({ cells, gone }) => cells.some(({ row }) => !gone.has(row)));
  text.shown = tables;
  tables.forEach((table, i) => {
    table.number = i + 1;
    table.rows = [...new Set(table.cells.map(({ row }) => row))].filter(
      (row) => !table.gone.has(row),
    );
    table.columns = Math.max(...table.cells.map(({ column }) => column));
  });
}

// How it looks.

const wdRounded = (value) => Math.round(value * 100) / 100;
const wdIsNumber = (value) => typeof value === 'number' && Math.abs(value) < WD_MIXED;
/** Office counts colors to 255 or to 65535. */
function wdBytes(color) {
  if (!Array.isArray(color) || color.length < 3) return undefined;
  const isFine = color.some((one) => one > 255);
  return color
    .slice(0, 3)
    .map((one) => Math.min(255, Math.max(0, Math.round(isFine ? one / 257 : one))));
}
const wdHex = (bytes) =>
  '#' +
  bytes
    .map((one) => one.toString(16).padStart(2, '0'))
    .join('')
    .toUpperCase();
/** What letters call the colors of a theme, by the place that they have in it. */
const WD_THEME = [
  ...['first dark', 'first light', 'second dark', 'second light', 'first accent', 'second accent'],
  ...['third accent', 'fourth accent', 'fifth accent', 'sixth accent', 'hyperlink'],
  'followed hyperlink',
];
const wdThemeColors = {};
/** A color of the theme is only told by its name, and by how much it is lighter or darker. */
function wdThemed(doc, name, [tint, shade]) {
  const own = name
    .replace(/ theme color$/, '')
    .replace(/ text$/, ' dark')
    .replace(/ background$/, ' light');
  const at = WD_THEME.indexOf(own);
  if (at < 0) return undefined;
  wdThemeColors[at] =
    wdThemeColors[at] ||
    optional(() => wdBytes(doc.documentTheme.themeColorScheme.themeColors[at].rgb()), undefined);
  if (!wdThemeColors[at]) return undefined;
  // Lighter and darker are meant of the color as hue, saturation and lightness.
  const parts = wdThemeColors[at].map((one) => one / 255);
  const [most, least] = [Math.max(...parts), Math.min(...parts)];
  const light = (most + least) / 2;
  const now = ((light * shade) / 255) * (tint / 255) + (1 - tint / 255);
  const wide = (one) => 1 - Math.abs(2 * one - 1);
  const by = wide(light) ? wide(now) / wide(light) : 0;
  // It cuts what is left, but not what is only left by the way computers count.
  return parts.map((one) =>
    Math.min(255, Math.max(0, Math.floor((now + (one - light) * by) * 255 + 1e-6))),
  );
}
/**
 * What is said of paragraphs that follow each other, in one go when it is the same of all. Where it
 * isn't, Word answers with nothing, or with a number that is far too large.
 */
function wdAbout(a, doc, own, whole) {
  const [first, last] = [own[0], own[own.length - 1]];
  const [number, start, , , isPart, closing] = first;
  const range =
    own.length > 1
      ? a.createRange(doc, { start, end: last[2] })
      : wdParagraph({ a, doc }, { number, isPart, start, end: first[2] });
  // How it stands is a matter of the mark that ends it.
  const mark = closing ? a.createRange(doc, { start: closing - 1, end: closing }) : range;
  const list = whole.hasNoLists ? {} : optional(() => mark.listFormat.properties(), {});
  const said = {
    ...wdStands(mark),
    ...wdLettersOf(doc, range, whole.letters),
    ...{ list: list.listType, sign: list.listString, depth: list.listLevelNumber },
  };
  // Each number of a list is another one.
  const isPlain = [undefined, 'list no numbering', 'list bullet'].includes(list.listType);
  const { style, align, outline, bold, italic, underline, highlight, size, color, font } = said;
  const same = [style, align, outline, bold, italic, underline, highlight, size, color];
  const numbers = [said.before, said.after, said.line, said.left, said.first];
  said.isSame =
    isPlain && Boolean(font) && same.every((one) => one != null) && numbers.every(wdIsNumber);
  return said;
}
/** How letters look. */
function wdLettersOf(doc, range, whole) {
  const { bold, italic, underline, highlightColorIndex } =
    whole || optional(() => range.properties(), {});
  const font = optional(() => range.fontObject.properties(), {});
  const { colorThemeIndex: theme = '' } = font;
  const bytes = font.colorIndex == null ? undefined : wdBytes(font.color);
  const isThemed = / theme color$/.test(theme) && theme !== 'no theme color';
  return {
    ...{ bold, italic, underline, highlight: highlightColorIndex, strike: font.strikeThrough },
    ...{ size: font.fontSize, font: font.name, asian: font.eastAsianName },
    color: bytes && isThemed ? wdThemed(doc, theme, bytes) : bytes,
  };
}
/** What isn't the same for all of its words is left out. */
function wdLook(said, isHan) {
  const look = {};
  for (const key of ['bold', 'italic', 'strike'])
    if (typeof said[key] === 'boolean') look[key] = said[key];
  if (said.underline) look.underline = String(said.underline) !== 'underline none';
  if (said.color) look.color = wdHex(said.color);
  if (said.highlight) look.highlight = WD_LIGHTS[String(said.highlight)] || 'none';
  if (said.size > 0 && said.size < WD_MIXED) look.size = wdRounded(said.size);
  // A name such as +Body Asian () stands for a font of the document's theme.
  const font = [isHan && said.asian, said.font].find((one) => one && !String(one).startsWith('+'));
  if (font) look.font = String(font);
  const align = Object.keys(WD_ALIGNS).find((one) => WD_ALIGNS[one] === String(said.align));
  if (align) look.align = align;
  for (const key of ['before', 'after', 'left', 'first'])
    if (wdIsNumber(said[key])) look[key] = wdRounded(said[key]);
  // Twelve points are a single line.
  if (said.line > 0 && said.line < WD_MIXED) look.line = wdRounded(said.line / 12);
  return look;
}
/** A style by its name, which Word gives as a constant of its own or as it is called. */
function wdStyleOf(value) {
  const name = String(value || '');
  const [, level] = /^(?:style heading|Heading |标题 )([1-9])$/.exec(name) || [];
  if (level) return { key: 'heading ' + level, style: 'Heading ' + level };
  if (/^(?:style )?toc(?: ?\d| heading)$/i.test(name) || /^(?:目录 ?\d|TOC 标题)$/.test(name))
    return { key: 'contents', style: name.replace(/^style /, '') };
  const key = Object.keys(WD_STYLES).find((one) => WD_STYLES[one] === name) || WD_NAMES[name];
  const own = key && Object.keys(WD_NAMES).find((one) => WD_NAMES[one] === key);
  return { key, style: name.startsWith('style ') ? own || name.slice(6) : name };
}
/** Word's styles for lists: List Bullet 2 is for the items below those of List Bullet. */
const WD_LISTED = /^(List (?:Bullet|Number)|列表项目符号|列表编号)(?: ?([2-5]))?$/;
function wdItem({ list, sign, depth, style }) {
  const type = String(list || 'list no numbering');
  if (type === 'list no numbering' || type === 'list listnum only') return undefined;
  const shown = String(sign || '').replace(/[\ue000-\uf8ff]/g, '•');
  // An outline may be one of bullets. Those of the second level are the letter o.
  const ordered =
    type !== 'list bullet' &&
    type !== 'list picture bullet' &&
    !/^(?:o|[^\p{L}\p{N}]*)$/u.test(shown);
  const [, , level = 1] = WD_LISTED.exec(style || '') || [];
  return { depth: Math.max(Number(depth || 1), Number(level)) - 1, ordered, sign: shown || '•' };
}
/** The style of paragraphs, and how they stand. */
function wdStands(range) {
  const place = optional(() => range.paragraphFormat.properties(), {});
  return {
    // That of the text would be the one of a table around it, or of its letters.
    style: optional(() => range.paragraphFormat.style.nameLocal(), null),
    ...{ align: place.alignment, before: place.spaceBefore, after: place.spaceAfter },
    ...{ line: place.lineSpacing, left: place.paragraphFormatLeftIndent },
    ...{ first: place.firstLineIndent, outline: place.outlineLevel },
  };
}
/** The style, the list and the look of paragraphs that may be alike: of all, or of each. */
function wdLooksOf(a, doc, own, whole) {
  const said = wdAbout(a, doc, own, whole);
  if (!said.isSame && own.length > 1) {
    // They are few: halves of them would hardly be alike.
    return own.flatMap((one) => wdLooksOf(a, doc, [one], whole));
  }
  const { key, style } = wdStyleOf(said.style);
  const [, outline] = /^outline level([1-9])$/.exec(String(said.outline)) || [];
  const [, level = outline] = /^heading (\d)$/.exec(key || '') || [];
  return own.map(([, , , isHan]) => ({
    ...{ style, key: key || null },
    level: level && (!key || key.startsWith('heading')) ? Number(level) : null,
    ...{ item: wdItem(said) || null, look: wdLook(said, isHan) },
  }));
}
const wdIsHan = (text) => (text.match(/[\u3400-\u9fff]/g) || []).length * 3 > text.length;
/** So many paragraphs are asked about in one go, where there are enough for many helpers. */
const WD_STRETCH = 8;
/** Paragraphs that follow each other and could look alike, as far as their words tell. */
function wdStretches(seen) {
  const most = Math.max(1, Math.min(WD_STRETCH, Math.floor(seen.length / 24)));
  const stretches = [];
  let before;
  for (const { number, start, end, text, cell, isPart = false, closing } of seen) {
    const isHan = wdIsHan(text);
    // A heading is short, and doesn't end as a sentence does.
    const isSentence = text.length > 80 || /[.!?:;,。！？：；，]["”’)）]?$/.test(text);
    const kind = [cell ? cell.table.number : isSentence, isHan, isPart && start].join();
    const last = stretches[stretches.length - 1];
    const own = [number, start, end, isHan, isPart, closing ? closing.end : null];
    if (last && kind === before && last.length < most && last[last.length - 1][2] === start)
      last.push(own);
    else stretches.push([own]);
    before = kind;
  }
  return stretches;
}
/** What the whole text has in common needs no question for each paragraph. */
function wdCommon(doc, { said }) {
  const { bold, italic, underline, highlightColorIndex } = said;
  const letters = { bold, italic, underline, highlightColorIndex };
  const isSame = Object.values(letters).every((one) => one != null);
  const list = String(optional(() => doc.textObject.listFormat.listType(), ''));
  return { letters: isSame ? letters : null, hasNoLists: list === 'list no numbering' };
}
/** The document. How its paragraphs look is left to other helpers when there are many. */
function wdRead(page, guard) {
  const { a, doc } = page;
  const text = wdNow(page);
  const paragraphs = text.seen.map((own) => ({
    text: own.text,
    cell: own.cell
      ? {
          table: own.cell.table.number,
          row: own.cell.table.rows.indexOf(own.cell.row) + 1,
          column: own.cell.column,
        }
      : null,
    tracked: wdMeets(own, text.changes) || null,
  }));
  const { shown, tables } = text;
  const info = {
    paragraphs,
    tables: shown.map(({ rows, columns }) => ({ rows: rows.length, columns })),
    comments: wdComments(page).map(({ indexes: _, ...one }) => one),
    selected: wdSelected(a, text),
    // Two changes of looks at one place are told as one.
    tracked: page.known.lists.changes.count,
    // Word can't be told to answer a comment or to close it.
    plainComments: true,
  };
  return {
    info,
    known: { ...page.known, words: wdNameOf(text.said.raw), guard },
    // How its paragraphs look, and what else there is, others ask for.
    ...{ stretches: wdStretches(text.seen), whole: wdCommon(doc, text) },
    numbers: shown.map((one) => tables.indexOf(one)),
  };
}
/** What there is besides its text. `numbers` are those of the tables. */
function wdBesides(a, doc, { numbers }) {
  const count = (read) => Number(optional(read, 0)) || 0;
  const others = Object.entries({
    headers: wdHasMargins(a, doc),
    notes: count(() => doc.footnotes.length) + count(() => doc.endnotes.length),
    pictures: count(() => doc.inlineShapes.length),
    boxes: count(() => doc.shapes.length),
  }).filter(([, value]) => value);
  const isHeader = (i) => optional(() => doc.tables[i].rows[0].headingFormat(), false) === true;
  return {
    name: String(doc.name()),
    headers: numbers.map(isHeader),
    tracking: Boolean(doc.trackRevisions()),
    locked: wdIsLocked(doc) || null,
    besides: others.length ? Object.fromEntries(others) : null,
  };
}
/** Whether there is anything in the header or the footer. */
function wdHasMargins(a, doc) {
  const has = (get) =>
    optional(() => {
      const { textObject } = get(doc.sections[0], { index: 'header footer primary' });
      return /[^\s\u0000-\u001f]/.test(String(textObject.content()));
    }, false);
  return has((...own) => a.getHeader(...own)) || has((...own) => a.getFooter(...own));
}
/** A place in the text as a paragraph that is seen, and how many of its characters are before it. */
function wdSpot({ seen }, place) {
  let at = seen.length - 1;
  while (at > 0 && seen[at].start > place) at--;
  const own = seen[at];
  const isAfter = place >= own.end;
  const before = own.places
    ? own.places.filter((one) => one < place).length
    : Math.min(Math.max(0, place - own.start), own.text.length);
  return { at: at + 1, offset: isAfter ? own.text.length : before };
}
function wdSelected(a, text) {
  const { selection } = a;
  if (String(optional(() => selection.storyType(), '')) !== 'main text story') return null;
  const [start, end] = [selection.selectionStart(), selection.selectionEnd()];
  if (!text.seen.length) return null;
  return { from: wdSpot(text, start), to: wdSpot(text, end) };
}

/**
 * The comments in the main text, by names of their own: by who wrote them when, and what. Those on
 * the same words that follow one are its answers.
 */
function wdComments(page) {
  const { doc } = page;
  const { seen } = wdNow(page);
  const all = doc.wordComments;
  const count = optional(() => all.length, 0);
  const authors = wdEach(all, count, (one) => one.author());
  const dates = wdEach(all, count, (one) => one.dateValue());
  if (!page.notes || page.notes.length !== count)
    page.notes = Array.from({ length: count }, (_, i) => wdNote(doc, i));
  const comments = [];
  const names = new Map();
  for (let i = 0; i < count; i++) {
    const { text: said, places } = page.notes[i];
    const [start, end] = places;
    const at = seen.findIndex((own) => start >= own.start && start < own.end);
    if (start === undefined || at < 0) continue;
    const author = String(authors[i] || '');
    const text = said
      .replace(/\u0005/g, '')
      .replace(/\r/g, '\n')
      .trim();
    const last = comments[comments.length - 1];
    if (last && last.start === start && last.end === end) {
      last.replies.push({ author, text });
      last.indexes.push(i);
      continue;
    }
    const name = wdNameOf([author, Number(dates[i]) || 0, text].join('\n'));
    names.set(name, (names.get(name) || 0) + 1);
    const own = seen[at];
    const on = (own.places || [...own.text].map((_, n) => own.start + n))
      .map((place, n) => (place >= start && place < end ? own.text[n] : ''))
      .join('');
    comments.push({
      ...{ start, end, indexes: [i] },
      id: names.get(name) > 1 ? name + '-' + names.get(name) : name,
      ...{ at: at + 1, on, text, author, replies: [] },
    });
  }
  return comments.map(({ start: _, end: __, ...one }) => one);
}

// Where something is.

const wdNow = (page) => (page.text = page.text || wdText(page));
/** Something was changed between two places, as they were before. `added` is what came about. */
function wdForget(page, start, end, added) {
  page.text = undefined;
  if (!page.known) return;
  const by = page.doc.textObject.endOfContent() - page.known.length;
  wdTouch(page, start, end, by, added && added(by));
}
/** Without tracking, what is written leaves no trace. */
const WD_NOTHING = { changes: [], fields: [] };
const wdRange = (page, { start, end }) => page.a.createRange(page.doc, { start, end });
/** A paragraph as the page has it: without the signs that stand for something else. */
const wdPlain = (text) =>
  [...String(text)]
    .filter((one) => !WD_SIGNS.test(one))
    .join('')
    .replace(/[\r\n]+$/, '');
/** Asks how a paragraph is by now. */
function wdRenew(page, own) {
  const range = wdParagraph(page, own);
  const { start, end, raw } = wdSaid(range);
  Object.assign(own, { start, end, raw, isStale: false });
  const gone = wdDeleted(wdChangesOf(wdAllIn(range, 'changes')));
  wdPlace(own, gone, wdCodes(wdAllIn(range, 'fields')));
}
/** The paragraph with this number, if it still reads as it was to. */
function wdAt(page, number, was) {
  for (let tries = 0; ; tries++) {
    const own = wdNow(page).seen[number - 1];
    if (own && own.isStale) wdRenew(page, own);
    // The person may be writing somewhere before it: then everything has moved.
    const now = own && wdSaid(wdParagraph(page, own));
    const isThere = own && now.start === own.start && now.raw === own.raw;
    if (isThere && (was === undefined || own.text === wdPlain(was))) return own;
    if (tries || !own || isThere) fail(WD_CHANGED);
    Object.assign(page, { text: undefined, known: undefined });
  }
}
/** Where some characters of a paragraph are, or the place between two. */
function wdSpan(own, from, to) {
  if (!own.known) fail(WD_HAS_OBJECTS);
  const { places, start, end, text } = own;
  const at = (offset) => (places ? places[offset] : start + offset);
  if (from === to) {
    const place = from ? at(from - 1) + 1 : text.length ? at(0) : end - 1;
    return { start: place, end: place };
  }
  const span = { start: at(from), end: at(to - 1) + 1 };
  if (own.objects.some((place) => place >= span.start && place < span.end)) fail(WD_HAS_OBJECTS);
  return span;
}
/** Paragraphs that follow each other. */
const wdSeveral = (page, at, was) => was.map((text, i) => wdAt(page, at + i, text));

// Steps.

function wdCarry(page, step) {
  switch (step.do) {
    case 'words':
      return wdWords(page, step);
    case 'add':
      return wdAdd(page, step);
    case 'remove':
      return wdRemove(page, wdSeveral(page, step.at, step.was));
    case 'move':
      return wdMove(page, step);
    case 'dress':
      return wdDress(page, step);
    case 'addTable':
      return wdAddTable(page, step);
    case 'removeTable': {
      const { start } = wdTable(page, step.table);
      wdInTable(page, step.table, ({ own }) => page.a.delete(own));
      return wdLoosen(page, start);
    }
    case 'addRows':
      return wdInTable(page, step.table, (table) => wdAddRows(page, table, step));
    case 'removeRows':
      return wdInTable(page, step.table, (table) => wdRemoveRows(page, table, step));
    case 'addColumn':
      return wdInTable(page, step.table, (table) => wdAddColumn(page, table, step));
    case 'removeColumn':
      return wdInTable(page, step.table, ({ own }) => page.a.delete(own.columns[step.at - 1]));
    case 'comment':
      return wdComment(page, step);
    case 'uncomment':
      return wdUncomment(page, step);
    case 'tracked':
      return {
        tracked: wdTold(page, wdBetween(wdStretch(page, step))).map(({ index: _, ...own }) => own),
      };
    case 'settle':
      return wdSettle(page, step);
    case 'select':
      return wdSelect(page, step);
    default:
      return fail(WD_REFUSED);
  }
}

/** A line break within a paragraph has a sign of its own. */
const wdWritten = (text) => text.replace(/\n/g, '\u000b');
function wdWords(page, { at, was, edits }) {
  const own = wdAt(page, at, was);
  const spans = edits.map(({ from, to }) => wdSpan(own, from, to));
  // From the last to the first: what comes before stays where it is.
  for (let i = edits.length - 1; i >= 0; i--)
    wdRange(page, spans[i]).content = wdWritten(edits[i].text);
  own.isStale = true;
  const by = page.doc.textObject.endOfContent() - page.known.length;
  const added = wdWritings(
    page,
    spans,
    edits.map(({ text }) => text.length),
    by,
  );
  // Whether they are where they should be is looked up once, where there were no others.
  const isFirst = page.track && added && page.isSure === undefined;
  if (isFirst && !wdMeets(own, page.text.changes)) {
    const changes = wdAllIn(wdParagraph(page, { ...own, end: own.end + by }), 'changes');
    page.isSure = JSON.stringify(changes) === JSON.stringify(added.changes);
  }
  wdShift(page, own, by, page.track && !page.isSure ? undefined : added);
  own.end += by;
}
/** The tracked changes that edits leave: what is new stands before what is deleted. */
function wdWritings({ track }, spans, texts, by) {
  if (!track) return WD_NOTHING;
  let moved = 0;
  const changes = spans.flatMap(({ start, end }, i) => {
    const from = start + moved;
    moved += texts[i];
    const to = from + texts[i];
    return [
      ...(texts[i] ? [{ kind: 'added', places: [from, to], marks: '' }] : []),
      ...(end > start ? [{ kind: 'deleted', places: [to, to + end - start], marks: '' }] : []),
    ];
  });
  // Next to each other they are one, and what was new before is really gone.
  const isApart = spans.every(({ start }, i) => !i || spans[i - 1].end < start);
  return isApart && moved === by ? { ...WD_NOTHING, changes } : undefined;
}
/** What comes after a paragraph has moved, and what it is in has another end. */
function wdShift(page, { index, start, end: last }, by, added) {
  wdTouch(page, start, last, by, added);
  if (!by) return;
  const { text } = page;
  for (const one of text.tables.flatMap((table) => [table, ...table.cells])) {
    if (one.start >= last) one.start += by;
    if (one.end >= last) one.end += by;
  }
  const move = (one) => Object.assign(one, { start: one.start + by, end: one.end + by });
  for (const one of text.list) {
    if (one.index <= index) continue;
    move(one);
    if (one.places) one.places = one.places.map((place) => place + by);
    one.objects = one.objects.map((place) => place + by);
  }
}

/**
 * Where a new paragraph can be written: right before another one, or, at the end of a text, behind
 * the words of the one before it. A table has to have a paragraph behind it, so it goes before what
 * is deleted there.
 */
function wdPlaceFor(page, own, side, isTable) {
  const { list, tables } = wdNow(page);
  const { table } = own.cell || {};
  const isAfter = side === 'after';
  const inside = (one) => table && one.start >= table.start && one.start < table.end;
  const next = isAfter
    ? list.find((one) => one.index > own.index && !inside(one))
    : table
      ? list.find(inside)
      : own;
  // Behind a mark that is deleted something new would go on with the words before it: it goes to the
  // mark that ends these by now, or gets one of its own where they go on in other ones.
  const isOpen = isAfter && !table && own.isGone;
  if (isOpen && own.closing && !isTable)
    return { start: own.closing.end - 1, isEnd: true, behind: own };
  // Where all behind it is deleted, only the very last mark is left, and is there for it.
  const last = list[list.length - 1];
  const isLast =
    isAfter && list.every((one) => one.index <= own.index || one.hidden || inside(one));
  if (isLast && !isTable && last !== own && !last.cell && !last.endsRow)
    return { start: last.end - 1, isEmpty: true, isEnd: true, behind: own };
  if (!next || isOpen) return { start: own.end - 1, isEnd: !isOpen, open: isOpen && own };
  if (!next.cell) return { start: next.start, isBefore: true };
  const before = list[next.index - 1];
  if (before && before.hidden && !before.cell && !before.endsRow)
    return { start: before.start, isBefore: true };
  // A table that is split at its first row has an empty paragraph before it. The mark of the one
  // that is there stays what it was.
  optional(
    () => page.a.splitTable(page.doc.tables[tables.indexOf(next.cell.table)], { row: 1 }),
    0,
  );
  wdForget(page, next.start, next.start);
  const empty = wdNow(page).list[next.index];
  if (empty.start === next.start && !empty.cell && !empty.text)
    return { start: empty.start, isEmpty: true };
  if (!before || before.cell || before.endsRow) fail(WD_REFUSED);
  return { start: before.end - 1 };
}
/**
 * A paragraph whose mark is deleted has another one by now, right behind its words, and has to look
 * as it did: its old one is behind all that was written.
 */
function wdEndLike(page, { start, open }, by) {
  if (!open) return;
  const old = start + by;
  wdLikeOther(page, { start: open.start, end: start + 1 }, { start: old, end: old + 1 });
}
/** Writes paragraphs there, and says where each of them is. */
function wdWrite(page, place, texts) {
  const { start, isBefore, isEmpty, open, behind } = place;
  const words = texts.map(wdWritten).join('\r');
  wdRange(page, { start, end: start }).content = [
    ...[isBefore || isEmpty ? '' : '\r', words],
    ...[isBefore || open ? '\r' : ''],
  ].join('');
  // How the mark there looked may be a change as well, which goes to another place then.
  if (behind) wdForget(page, behind.start, start + 1);
  else
    wdForget(page, start, start, (by) => {
      wdEndLike(page, place, by);
      const added = [{ kind: 'added', places: [start, start + by], marks: '' }];
      return { ...WD_NOTHING, changes: page.track ? added : [] };
    });
  let from = isBefore || isEmpty ? start : start + 1;
  return texts.map((text) => {
    const own = { start: from, end: from + text.length + 1 };
    from = own.end;
    return own;
  });
}
function wdAdd(page, { at, side, was, paragraphs }) {
  const place = wdPlaceFor(page, wdAt(page, at, was), side);
  const texts = paragraphs.map(({ parts }) => parts.map(({ text }) => text).join(''));
  const spans = wdWrite(page, place, texts);
  // Those that look alike in one go.
  for (let i = 0; i < spans.length;) {
    const alike = ({ style, item, look }) => JSON.stringify([style, item && item.ordered, look]);
    let last = i;
    while (last + 1 < spans.length && alike(paragraphs[last + 1]) === alike(paragraphs[i])) last++;
    const own = { start: spans[i].start, end: spans[last].end };
    wdDressNew(page, own, paragraphs.slice(i, last + 1), spans.slice(i, last + 1));
    i = last + 1;
  }
  // Links last, and the last one first: each makes room for the code that nobody sees.
  const links = [];
  paragraphs.forEach(({ parts }, i) => {
    let from = spans[i].start;
    for (const { text, look, link } of parts) {
      const own = { start: from, end: from + text.length };
      from = own.end;
      if (!text) continue;
      if (look) wdSetLetters(wdRange(page, own), look, text);
      if (link) links.push({ own, link });
    }
  });
  for (const { own, link } of links.reverse())
    page.a.make({
      ...{ new: 'hyperlinkObject', at: page.doc },
      withProperties: { hyperlinkAddress: link, textObject: wdRange(page, own) },
    });
  // How something new looks is no change of its own, unless its mark was there before.
  if (links.length || place.behind) wdForget(page, spans[0].start, spans[spans.length - 1].end);
}
/** What doesn't come from the paragraph beside which something new was written. */
const WD_BARE = { bold: false, italic: false, underline: false, strike: false, highlight: 'none' };
function wdDressNew(page, own, paragraphs, spans) {
  const [{ style, item, look = {} }] = paragraphs;
  const range = wdRange(page, own);
  wdSetStyle(page, own, style);
  const isPlain = ['normal', 'list bullet', 'list number'].includes(style.key);
  const kind = /^list (bullet|number)$/.exec(style.key || '');
  const wanted = item || (kind ? { depth: 0, ordered: kind[1] === 'number' } : undefined);
  if (wanted) {
    const depths = paragraphs.map((one) => (one.item || wanted).depth);
    const by = wdSetItem(page, own, { ...wanted, depth: Math.min(...depths) });
    // Those that follow each other on a level in one go.
    for (let i = 0; i < spans.length;) {
      const depth = depths[i] - by;
      let last = i;
      while (last + 1 < spans.length && depths[last + 1] === depths[i]) last++;
      // The first of all may stay where it is, and is no reason for the others to do so.
      if (!wdSetDepth(page, { start: spans[i].start, end: spans[last].end }, depth) && last > i)
        wdSetDepth(page, { start: spans[i + 1].start, end: spans[last].end }, depth);
      i = last + 1;
    }
  } else wdNoItem(page, range);
  const text = paragraphs.flatMap((one) => one.parts.map((part) => part.text)).join('');
  // Most of it is as it should be by now: that isn't set again.
  const now = wdLook({ ...wdStands(range), ...wdLettersOf(page.doc, range) }, wdIsHan(text));
  const other = Object.entries({ ...(isPlain && WD_BARE), ...look }).filter(
    ([key, value]) => now[key] !== value,
  );
  wdSetLetters(range, Object.fromEntries(other), text);
  wdSetPlace(range.paragraphFormat, Object.fromEntries(other));
}

// How it looks.

/** Tells Word something in AppleScript: a style's name can't be given to it in any other way. */
function wdSay(words) {
  const own = Application.currentApplication();
  own.includeStandardAdditions = true;
  return own.runScript('tell application "Microsoft Word" to ' + words);
}
const wdQuoted = (text) => '"' + String(text).replace(/[\\"]/g, '\\$&') + '"';
function wdSetStyle(page, { start, end }, style) {
  if (style.key) wdRange(page, { start, end }).style = WD_STYLES[style.key];
  else
    wdSay(
      `set style of (create range active document start ${start} end ${end}) to ${wdQuoted(style.name)}`,
    );
}
/** Sets a color. It is counted to 255 or to 65535: what is there afterwards tells. */
function wdSetColor(font, hex) {
  const own = [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16));
  font.color = own;
  const now = optional(() => font.color(), null);
  if (Array.isArray(now) && String(now) !== String(own)) font.color = own.map((n) => n * 257);
}
function wdSetLetters(range, look, text = '') {
  const font = range.fontObject;
  if (look.bold !== undefined) font.bold = look.bold;
  if (look.italic !== undefined) font.italic = look.italic;
  if (look.underline !== undefined)
    font.underline = look.underline ? 'underline single' : 'underline none';
  if (look.strike !== undefined) font.strikeThrough = look.strike;
  if (look.color !== undefined) wdSetColor(font, look.color);
  if (look.highlight !== undefined) range.highlightColorIndex = WD_PENS[look.highlight];
  if (look.size !== undefined) font.fontSize = look.size;
  if (look.font !== undefined) {
    font.name = look.font;
    // Chinese has a font of its own, and not every font has its signs.
    if (/[\u3400-\u9fff]/.test(text + look.font))
      optional(() => (font.eastAsianName = look.font), null);
  }
}
function wdSetPlace(format, { align, before, after, line, left, first }) {
  if (align !== undefined) format.alignment = WD_ALIGNS[align];
  if (before !== undefined) format.spaceBefore = before;
  if (after !== undefined) format.spaceAfter = after;
  if (line !== undefined) {
    format.lineSpacingRule = 'line space multiple';
    format.lineSpacing = line * 12;
  }
  if (left !== undefined) format.paragraphFormatLeftIndent = left;
  if (first !== undefined) format.firstLineIndent = first;
}
function wdListOf(range) {
  const list = optional(() => range.listFormat.properties(), {});
  return wdItem({ list: list.listType, sign: list.listString, depth: list.listLevelNumber });
}
function wdNoItem(page, range) {
  if (wdListOf(range)) page.a.removeNumbers(range.listFormat);
}
/** As its buttons make them. Else a list has one level, as those of Word 97. */
const WD_LEVELS = { defaultListBehavior: 'word10 list behavior' };
/**
 * Takes items in or out, one level after the other: Word knows no other way. False, if it can't:
 * the first item would take its whole list along.
 */
function wdSetDepth(page, own, depth) {
  const { listFormat, paragraphFormat } = wdRange(page, own);
  const [, name] =
    WD_LISTED.exec(optional(() => paragraphFormat.style.nameLocal(), '') || '') || [];
  const hasLevels = optional(() => listFormat.listTemplate.outlineNumbered(), true);
  if (name && !hasLevels) {
    wdSetStyle(page, own, { name: depth ? `${name} ${Math.min(5, depth + 1)}` : name });
    return true;
  }
  const level = listFormat.listLevelNumber() - 1;
  if (level === depth) return true;
  if (!hasLevels || (!level && listFormat.listValue() === 1)) return false;
  for (let i = level; i < depth; i++) page.a.listIndent(listFormat);
  for (let i = level; i > depth; i--) page.a.listOutdent(listFormat);
  return true;
}
/** What Word makes of plain text in a list. */
const WD_INDENTED = /^(?:List Paragraph|列表段落|列出段落)$/;
/**
 * Puts paragraphs into a list: that of the one before them, unless they are the first of theirs.
 * Then they can't be on a lower level: they stand where it would be. Says how many levels that is.
 */
function wdSetItem(page, own, { depth, ordered, first }) {
  const { a } = page;
  const range = wdRange(page, own);
  const { listFormat } = range;
  const now = wdListOf(range);
  const isSame = now && now.ordered === ordered;
  if (now && !isSame) a.removeNumbers(listFormat);
  const { from = own.start } = own;
  const before = from ? wdRange(page, { start: from - 1, end: from }) : undefined;
  const above = !isSame && !first && before ? wdListOf(before) : undefined;
  const by = isSame || (above && above.ordered === ordered) ? 0 : depth;
  if (!isSame) {
    // What is indented already would go one level further in.
    const style = optional(() => range.paragraphFormat.style.nameLocal(), '');
    if (WD_INDENTED.test(style)) range.style = WD_STYLES.normal;
    if (by) range.paragraphFormat.paragraphFormatLeftIndent = 36 * by;
    // Right below a list of the same kind its buttons go on with that.
    if (ordered) a.applyNumberDefault(listFormat, WD_LEVELS);
    else a.applyBulletDefault(listFormat, WD_LEVELS);
  }
  if (ordered && (first || !isSame)) {
    const goesOn = above && above.ordered;
    const isFirst = listFormat.listValue() === 1 && listFormat.listLevelNumber() === 1;
    if (goesOn && isFirst) range.paragraphFormat = before.paragraphFormat;
    // It may go on with a list further up as well.
    else if (!goesOn && !isFirst)
      a.applyListFormatTemplate(listFormat, {
        ...{ listTemplate: listFormat.listTemplate, continuePreviousList: false },
        // Given to a whole list, it begins at one, whatever it was in.
        applyTo: 'list apply to selection',
      });
  }
  if (!wdSetDepth(page, own, depth - by) && !first) fail(WD_REFUSED);
  return by;
}
function wdDress(page, { at, was, style, item, look, part }) {
  const own = wdAt(page, at, was);
  const { start, end, closing } = own;
  // Tracked, a change of looks is one more tracked change, and the places stay.
  if (page.track) wdTouch(page, start, closing ? closing.end : end, 0);
  if (part) {
    wdSetLetters(wdRange(page, wdSpan(own, part.from, part.to)), look || {}, own.text);
    return;
  }
  const range = wdRange(page, { start, end });
  // How it stands is a matter of the mark that ends it.
  const last = closing ? { start: closing.end - 1, end: closing.end, from: start } : own;
  const mark = closing ? wdRange(page, last) : range;
  if (style) for (const one of closing ? [own, last] : [own]) wdSetStyle(page, one, style);
  if (item === null) wdNoItem(page, mark);
  else if (item) wdSetItem(page, last, item);
  if (look) {
    wdSetLetters(range, look, own.text);
    wdSetPlace(mark.paragraphFormat, look);
  }
}

// What goes and what moves.

/** How a paragraph stands, and in which list. */
const wdStanding = (range) => ({ ...wdStands(range), item: wdListOf(range) });
const wdIsLike = (one, other) =>
  ['style', 'align', 'before', 'after', 'line', 'left', 'first'].every(
    (key) => one[key] === other[key],
  ) && ['depth', 'ordered'].every((key) => (one.item || {})[key] === (other.item || {})[key]);
/** Makes the last paragraph, whose end can't be deleted, look like another one. */
function wdLikeOther(page, last, other) {
  const [to, from] = [last, other].map((own) => wdRange(page, own));
  const wanted = wdStanding(from);
  // Tracked, a change of nothing is one more change to look at.
  if (wdIsLike(wdStanding(to), wanted)) return;
  to.paragraphFormat = from.paragraphFormat;
  // Where a table was deleted, it doesn't take it.
  wdStandAs(page, last, wanted);
}
/** Makes a paragraph stand as another one did, one thing after the other. */
function wdStandAs(page, own, wanted) {
  const range = wdRange(page, own);
  if (wdIsLike(wdStanding(range), wanted)) return;
  const { key, style: name } = wdStyleOf(wanted.style);
  if (wanted.style) wdSetStyle(page, own, key && WD_STYLES[key] ? { key } : { name });
  if (wanted.item) wdSetItem(page, own, wanted.item);
  else wdNoItem(page, range);
  const now = wdLook(wdStands(range));
  const rest = Object.entries(wdLook(wanted)).filter(([one, value]) => now[one] !== value);
  wdSetPlace(range.paragraphFormat, Object.fromEntries(rest));
}
/** Deletes paragraphs. Those before what is deleted already are taken out with it in between. */
function wdRemove(page, own) {
  const [first, last] = [own[0], own[own.length - 1]];
  if (own.some(({ cell }) => cell)) fail(WD_REFUSED);
  wdCut(page, first.start, last.end);
}
/** Deletes whole paragraphs, from one place to another. */
function wdCut(page, start, until) {
  const { list } = wdNow(page);
  // The mark that ends its last words by now goes with them.
  const { closing } = list.find((one) => one.end === until) || {};
  const end = closing ? closing.end : until;
  // Behind it there may only be what a tracked change has deleted.
  const after = list.filter((one) => one.start >= end);
  const isEnd = page.track ? after.every(({ hidden }) => hidden) : !after.length;
  if (isEnd) return wdCutEnd(page, start, list[list.length - 1]);
  const next = after.find((one) => !page.track || !one.hidden || one.cell);
  const isBeforeTable = next && next.cell && next.start === next.cell.table.start;
  const last = isBeforeTable && list[next.index - 1];
  if (last && !last.cell && !last.endsRow) return wdCutEnd(page, start, last);
  const ends = list.filter((one) => one.end > start && one.end <= end);
  const marks = ends.map((one) => (one.cell || one.endsRow ? 'c' : 'p')).join('');
  // Of a table on its own only the words would go.
  const table = wdNow(page).tables.findIndex((one) => one.start === start && one.end === end);
  page.a.delete(table < 0 ? wdRange(page, { start, end }) : page.doc.tables[table]);
  wdForget(page, start, end, (by) => {
    if (!page.track) return WD_NOTHING;
    const places = [start, end, ...ends.map((one) => one.end)];
    return by ? undefined : { ...WD_NOTHING, changes: [{ kind: 'deleted', places, marks }] };
  });
  return table < 0 ? undefined : wdLoosen(page, start);
}
/** Without the table behind it, a paragraph whose words are deleted can lose its mark as well. */
function wdLoosen(page, place) {
  const { list, changes } = wdNow(page);
  const own = list.find((one) => one.end === place);
  const next = own && list[own.index + 1];
  if (!own || own.text || own.cell || own.endsRow || own.isGone || !next || next.cell) return;
  // Words before it that end with this mark would run into those behind it.
  if (list.some(({ closing }) => closing === own)) return;
  if (!wdMeets({ start: own.start, end: own.end - 1 }, wdDeleted(changes))) return;
  // With its words, though these are deleted: on its own, what follows would take its look.
  page.a.delete(wdRange(page, { start: own.start, end: own.end }));
  wdForget(page, own.start, own.end);
}
/**
 * Deletes paragraphs up to one whose mark can't go with its words: the very last of the text, and
 * the one before a table.
 */
function wdCutEnd(page, start, last) {
  const { list, changes } = wdNow(page);
  const first = list.findIndex((one) => one.start >= start);
  // What a tracked change has deleted may be in between.
  const others = list.slice(0, first).reverse();
  const before = others.find((one) => !one.hidden || one.endsRow);
  const mark = before && { start: before.end - 1, end: before.end };
  const length = page.doc.textObject.endOfContent();
  // One that is new itself would really go, and nobody could bring it back.
  const added = changes.filter((one) => one.kind === 'added' && one.start !== null);
  const isNew = page.track && mark && wdMeets(mark, added);
  // Where all of it is new it all goes, and that end is the one of the words before by then.
  const isAllNew = isNew && !wdOutside(last.end - 1, added).some((place) => place >= mark.start);
  if (before && !before.cell && !before.endsRow && (!isNew || isAllNew)) {
    // That mark takes the place of the one before, and has to look like it.
    const wanted = page.track && wdStanding(wdRange(page, before.closing || before));
    if (!page.track) wdLikeOther(page, last, before);
    // From one mark to another one Word would leave that. Without tracking it leaves one of them
    // whatever is between: then the first mark goes on its own, at last.
    const isEmpty = last.start === last.end - 1 && last.start > before.end;
    const tail = isEmpty ? last.start - 1 : last.end - 1;
    const parts = page.track
      ? [wdFromTo(tail, last.end - 1), wdFromTo(mark.start, tail)]
      : [wdFromTo(start, last.end - 1), mark];
    for (const one of parts) if (one.end > one.start) page.a.delete(wdRange(page, one));
    // Tracked, one without words takes the look of the mark that goes before it, so it comes last.
    // What was new itself is really gone, and everything behind has moved.
    const end = last.end + page.doc.textObject.endOfContent() - length;
    if (page.track) wdStandAs(page, { start: end - 1, end, from: before.start }, wanted);
  } else {
    if (last.end - 1 > start) page.a.delete(wdRange(page, { start, end: last.end - 1 }));
    // Without words it can, unless that has to be tracked.
    const isEmpty = !page.track && list[last.index + 1];
    if (isEmpty) page.a.delete(wdRange(page, { start, end: start + 1 }));
  }
  wdForget(page, before ? before.start : start, last.end);
}
function wdMove(page, { at, was, to, side, beside }) {
  const own = wdSeveral(page, at, was);
  const target = wdAt(page, to, beside);
  if (own.includes(target)) fail(WD_REFUSED);
  const { list } = wdNow(page);
  // What is deleted among them stays where it is.
  const groups = [[]];
  for (const one of list.slice(own[0].index, own[own.length - 1].index + 1)) {
    const isTable = one.cell || one.endsRow;
    if (one.hidden && !isTable) groups.push([]);
    else groups[groups.length - 1].push(one);
    // One whose mark is deleted may come without it.
    if (one.isGone && !isTable) groups.push([]);
  }
  // A table goes with the ends of its rows.
  const sources = groups
    .filter((group) => group.length)
    .map((group) => {
      const last = group[group.length - 1];
      const end = last.cell ? last.cell.table.end : last.end;
      const text = group.filter((one) => !one.hidden);
      return { start: group[0].start, end, text, open: last.isGone && !last.cell && last };
    });
  const length = () => page.doc.textObject.endOfContent();
  const first = length();
  const place = wdPlaceFor(page, target, side);
  /** Where something is by now that was there before. */
  const now = (one) => one + (one >= place.start ? length() - first : 0);
  let spot = place.start;
  // An empty paragraph to put them before, for as long as it takes.
  const extra = !place.isBefore;
  if (extra && !place.isEmpty) {
    wdRange(page, { start: spot, end: spot }).content = '\r';
    wdEndLike(page, place, 1);
    spot++;
  }
  for (const source of sources) {
    const from = { start: now(source.start), end: now(source.start) + source.end - source.start };
    const start = length();
    wdRange(page, { start: spot, end: spot }).formattedText = wdRange(page, from).formattedText;
    // What was deleted in it by a tracked change may have come along.
    const isWhole = length() - start === from.end - from.start;
    if (isWhole) wdLeaveOut(page, source, spot);
    const copy = { start: spot, end: spot + length() - start };
    if (source.open && !isWhole) {
      wdRange(page, { start: copy.end, end: copy.end }).content = '\r';
      copy.end++;
      const { end } = source.open.closing || source.open;
      wdLikeOther(page, copy, { start: now(end) - 1, end: now(end) });
    }
    spot = copy.end;
  }
  wdForget(page, place.start, place.start);
  if (extra && place.isEnd) wdEndWith(page, spot);
  else if (extra && !place.open) {
    page.a.delete(wdRange(page, { start: spot, end: spot + 1 }));
    wdForget(page, spot, spot + 1);
  }
  const ends = sources.map(({ start, end }) => ({ start: now(start), size: end - start }));
  for (const { start, size } of ends.reverse()) wdCut(page, start, start + size);
}
/** Takes out of a copy what a tracked change had deleted: words, and rows of tables. */
function wdLeaveOut(page, source, spot) {
  const { a, doc } = page;
  const tables = new Set(source.text.flatMap(({ cell }) => (cell ? [cell.table] : [])));
  for (const table of [...tables].reverse()) {
    if (!table.gone.size) continue;
    const start = spot + table.start - source.start;
    const index = wdTables(doc).findIndex((one) => one.start === start);
    for (const row of [...table.gone].sort((one, other) => other - one))
      if (index >= 0) a.delete(doc.tables[index].rows[row - 1]);
  }
  // The rows that are gone by now were all before or behind these words, or none.
  const gone = [...tables].flatMap(({ cells, gone: rows }) =>
    cells.filter(({ row }) => rows.has(row)).map((cell) => ({ ...cell })),
  );
  for (const { start, end } of wdLeftOut(source).reverse()) {
    const by = gone.filter((cell) => cell.end <= source.start + start);
    const rows = new Set(by.map(({ row }) => row)).size;
    const less = by.reduce((sum, cell) => sum + cell.end - cell.start, 0) + rows;
    a.delete(wdRange(page, { start: spot + start - less, end: spot + end - less }));
  }
}
/** What a source has besides the words that are seen: where that is, from its beginning. */
function wdLeftOut({ start, text }) {
  const left = [];
  for (const own of text) {
    if (!own.places) continue;
    const kept = new Set([...own.places, ...own.objects]);
    for (let place = own.start; place < own.end - 1; place++) {
      if (kept.has(place)) continue;
      const last = left[left.length - 1];
      if (last && last.end === place - start) last.end++;
      else left.push({ start: place - start, end: place - start + 1 });
    }
  }
  return left;
}
/** Ends the paragraph before an empty one with the mark of that. Behind a table it stays. */
function wdEndWith(page, start) {
  const { list } = wdNow(page);
  const empty = list.find((one) => one.start === start);
  const before = empty && list[empty.index - 1];
  if (before && !before.cell && !before.endsRow) {
    wdLikeOther(page, empty, before);
    page.a.delete(wdRange(page, { start: before.end - 1, end: before.end }));
    wdForget(page, before.start, empty.end);
  }
}

// Tables.

/** A table by the number it is seen with. */
function wdTable(page, number) {
  const text = wdNow(page);
  const table = text.shown[number - 1];
  if (!table) fail(WD_CHANGED);
  return { ...table, own: page.doc.tables[text.tables.indexOf(table)] };
}
/** Does something to a table, and what is in it has to be asked for anew. */
function wdInTable(page, number, act) {
  const table = wdTable(page, number);
  act(table);
  wdForget(page, table.start, table.end);
}
const wdFill = (page, own, row, column, text) => {
  if (text) page.a.getCellFromTable(own, { row, column }).textObject.content = wdWritten(text);
};
/** Does something where the cursor has to be in a cell, and puts the cursor back. */
function wdAtCell(page, table, { row, column }, act) {
  const { a, doc } = page;
  const cell = table.cells.find((one) => one.row === row && one.column === column);
  if (!cell) fail(WD_REFUSED);
  const { selection } = a;
  const [start, end] = [selection.selectionStart(), selection.selectionEnd()];
  const isText = String(optional(() => selection.storyType(), '')) === 'main text story';
  const length = doc.textObject.endOfContent();
  wdCursorAt(selection, cell.start, cell.start);
  act(selection);
  const by = doc.textObject.endOfContent() - length;
  if (!isText) return;
  const now = (place) => (place > cell.start ? place + by : place);
  optional(() => wdCursorAt(selection, now(start), now(end)), null);
}
/** With the start first, what is selected in a table would only become more. */
function wdCursorAt(selection, start, end) {
  selection.selectionEnd = end;
  selection.selectionStart = start;
  selection.selectionEnd = end;
}
function wdAddTable(page, { at, side, was, rows }) {
  const own = wdAt(page, at, was);
  const text = wdNow(page);
  const place = wdPlaceFor(page, own, side, true);
  const { list } = wdNow(page);
  // Two tables that touch are one: a paragraph has to be between them, and one behind the last.
  const next = place.isBefore && list.find((one) => one.start === place.start);
  const isBehindTable = next && next.index > 0 && list[next.index - 1].endsRow;
  let { start } = place;
  if (!place.isEmpty && (!place.isBefore || isBehindTable)) {
    wdRange(page, { start, end: start }).content = '\r';
    wdEndLike(page, place, 1);
    start++;
  }
  page.a.make({
    ...{ new: 'table', at: page.doc },
    withProperties: {
      textObject: wdRange(page, { start, end: start }),
      numberOfRows: rows.length,
      numberOfColumns: rows[0].length,
    },
  });
  wdForget(page, place.start, place.start);
  const { tables } = wdNow(page);
  const index = tables.findIndex((one) => one.start >= start - 1 && one.start <= start + 1);
  if (index < 0) fail(WD_REFUSED);
  const table = page.doc.tables[index];
  // Its cells have the style of the paragraph where it was made.
  optional(() => (table.textObject.style = WD_STYLES.normal), null);
  // From the last cell to the first: what comes before stays where it is.
  for (let row = rows.length; row > 0; row--)
    for (let column = rows[0].length; column > 0; column--)
      wdFill(page, table, row, column, rows[row - 1][column - 1]);
  const other = text.tables.length ? page.doc.tables[index ? 0 : 1] : undefined;
  const style = other && optional(() => other.style.nameLocal(), '');
  optional(() => {
    if (style && !/^(?:Table Normal|普通表格)$/.test(style))
      wdSay(`set style of table ${index + 1} of active document to ${wdQuoted(style)}`);
    else table.borderOptions.enableBorders = true;
  }, null);
  optional(() => (table.rows[0].headingFormat = true), null);
  optional(() => (table.rows[0].textObject.fontObject.bold = true), null);
  wdForget(page, tables[index].start, tables[index].end);
  // There is always a paragraph behind it. At the end of a text that one is new, and plain.
  const now = wdNow(page);
  const { end } = now.tables[index];
  const behind = now.list.filter((one) => one.start >= end);
  if (!place.isEnd && !(place.open && behind.every(({ hidden }) => hidden))) return;
  const last = now.list[now.list.length - 1].end;
  optional(() => wdSetStyle(page, { start: last - 1, end: last }, { key: 'normal' }), null);
  wdForget(page, end, last);
}
function wdAddRows(page, table, { at, side, rows }) {
  // They look like the row where the cursor is: rather like the next one than like the heading.
  const next = side === 'after' ? table.rows[at] : table.rows[at - 1];
  const row = next || table.rows[at - 1];
  if (!row) fail(WD_CHANGED);
  const { column } = table.cells.find((cell) => cell.row === row);
  wdAtCell(page, table, { row, column }, (selection) =>
    page.a.insertRows(selection, {
      position: next ? 'above' : 'below',
      numberOfRows: rows.length,
    }),
  );
  const first = next ? row : row + 1;
  for (let i = rows.length - 1; i >= 0; i--) {
    for (let own = rows[i].length; own > 0; own--)
      wdFill(page, table.own, first + i, own, rows[i][own - 1]);
    if (table.rows.length > 1 || side !== 'after') continue;
    optional(() => (table.own.rows[first + i - 1].textObject.fontObject.bold = false), null);
  }
}
function wdRemoveRows(page, table, { at, count }) {
  const rows = table.rows.slice(at - 1, at - 1 + count);
  if (rows.length < count) fail(WD_CHANGED);
  for (const row of rows.reverse()) page.a.delete(table.own.rows[row - 1]);
}
function wdAddColumn(page, table, { at, side, cells }) {
  // Word understands the one for the right side, and the other for the left.
  wdAtCell(page, table, { row: table.rows[0], column: at }, (selection) =>
    side === 'after'
      ? page.a.insertColumns(selection, { position: 'insert on the right' })
      : page.a.insertCells(selection, { shiftCells: 'insert cells entire column' }),
  );
  const column = side === 'after' ? at + 1 : at;
  // A row that is deleted, but still there, has a cell as well.
  for (let i = table.rows.length - 1; i >= 0; i--)
    wdFill(page, table.own, table.rows[i], column, cells[i] || '');
}

// Comments and tracked changes.

function wdComment(page, { at, was, part, text }) {
  const own = wdAt(page, at, was);
  const span = part
    ? wdSpan(own, part.from, part.to)
    : { start: own.start, end: Math.max(own.end - 1, own.start) };
  const names = new Set(wdComments(page).map(({ id }) => id));
  page.a.make({
    ...{ new: 'wordComment', at: wdRange(page, span) },
    withProperties: { commentText: text },
  });
  const { notes, known } = page;
  const { length } = known;
  wdForget(page, span.start, span.end);
  // They are in the order of their places: where the new one is, needn't be asked of all.
  const next = notes.filter(({ places }) => places[0] <= span.start).length;
  const note = optional(() => wdNote(page.doc, next), {});
  const isThere = known.length === length && note.text === text && note.places[0] === span.start;
  if (isThere) page.notes = [...notes.slice(0, next), note, ...notes.slice(next)];
  const added = wdComments(page).find(({ id }) => !names.has(id));
  return added ? { id: added.id } : {};
}
function wdUncomment(page, { id }) {
  const own = wdComments(page).find((one) => one.id === id);
  if (!own) fail(WD_REFUSED);
  // Its answers go with it, the last one first.
  for (const i of [...own.indexes].reverse()) page.a.delete(page.doc.wordComments[i]);
  const { start, end } = wdNow(page).seen[own.at - 1];
  wdForget(page, start, end);
}
/** From where to where some paragraphs are, or, with a count of 0, what is right before one. */
function wdStretch(page, { at, count }) {
  const { seen } = wdNow(page);
  if (seen.some((one) => one.isStale)) page.text = undefined;
  const text = wdNow(page);
  if (count) {
    const [first, last] = [text.seen[at - 1], text.seen[at + count - 2]];
    if (!first || !last) fail(WD_CHANGED);
    // A row goes with its end.
    const end = last.cell ? wdRowEnd(text, last) : last.end;
    return { page, start: first.start, end };
  }
  const start = at > 1 ? wdRowEnd(text, text.seen[at - 2]) : 0;
  const next = text.seen[at - 1];
  return { page, start, end: next ? next.start : text.list[text.list.length - 1].end };
}
/** Where a paragraph ends, or the row it is the last one of. */
function wdRowEnd({ list }, own) {
  if (!own) fail(WD_CHANGED);
  const next = list[own.index + 1];
  return next && next.endsRow ? next.end : own.end;
}
/** The numbers of the tracked changes between two places. */
const wdBetween = ({ page, start, end }) =>
  wdNow(page).changes.flatMap((own, i) =>
    own.start !== null && end > start && wdMeets(own, [{ start, end }]) ? [i] : [],
  );
/**
 * A tracked change by its paragraph: by its number in the document it takes far longer. Nothing, if
 * it isn't there any more.
 */
function wdRevision(page, index) {
  const { changes, list } = wdNow(page);
  const { start, end } = changes[index];
  const own = list.find((one) => one.end > start) || list[list.length - 1];
  const before = changes.slice(0, index).filter((one) => wdMeets(one, [own])).length;
  const near = wdParagraph(page, own).revisions[before];
  const other = page.doc.revisions[index];
  const place = (one) => optional(() => wdSaid(one.textObject), {});
  const isIt = (said) => said.start === start && said.end === end;
  if (isIt(place(near))) return near;
  const said = place(other);
  // Of some Word doesn't say where they are.
  return isIt(said) || (said.start == null && index < page.doc.revisions.length) ? other : null;
}
/** What tracked changes are about, and who made them. */
function wdTold(page, numbers) {
  const { changes } = wdNow(page);
  return numbers.map((index) => {
    const { kind } = changes[index];
    const own = wdRevision(page, index);
    const said = kind === 'looks' ? '' : String(optional(() => own.textObject.content(), '') || '');
    const text = wdPlain(said.replace(/\r\u0007?/g, '\n').replace(/\n+$/, ''));
    return { index, kind, text, author: String(optional(() => own.author(), '') || '') };
  });
}
const wdSettleOne = ({ a }, how, own) => (how === 'accept' ? a.accept(own) : a.reject(own));
function wdSettleAll(page, how) {
  const { a, doc } = page;
  if (how === 'accept') a.acceptAllRevisions(doc);
  else a.rejectAllRevisions(doc);
  // How the very last mark looked before only comes back on its own.
  for (let left = doc.revisions.length, last = left + 1; left && left < last;) {
    wdSettleOne(page, how, doc.revisions[0]);
    [last, left] = [left, doc.revisions.length];
  }
}
function wdSettle(page, step) {
  const { a, doc } = page;
  const { how, keep } = step;
  const count = () => doc.revisions.length;
  const length = () => doc.textObject.endOfContent();
  const { start: from, end: to } = wdStretch(page, step);
  let behind;
  // Something that was moved goes at both places at once: then the others have other numbers.
  for (let isDone = false; !isDone;) {
    let all = wdBetween({ page, start: from, end: behind === undefined ? to : length() - behind });
    const { changes } = wdNow(page);
    if (!all.length) return;
    const start = Math.min(...all.map((i) => changes[i].start));
    const end = Math.max(...all.map((i) => changes[i].end));
    if (all.length === changes.length && !(keep && keep.length) && !wdHasOthers(a, doc)) {
      wdSettleAll(page, how);
      wdForget(page, start, end);
      return;
    }
    const kept = [...(keep || [])];
    if (kept.length)
      all = wdTold(page, all)
        .filter(({ kind, text }) => {
          const at = kept.findIndex((one) => one.kind === kind && one.text === text);
          if (at >= 0) kept.splice(at, 1);
          return at < 0;
        })
        .map(({ index }) => index);
    // What is behind the stretch stays that far from the end, whatever comes back or goes.
    if (behind === undefined) behind = length() - to;
    // The last one first: those before it keep their numbers.
    const before = count();
    let left = before;
    const missing = [];
    isDone = all.reverse().every((index) => {
      const own = wdRevision(page, index);
      if (!own) return missing.push(index);
      wdSettleOne(page, how, own);
      return count() === --left;
    });
    wdForget(page, start, end);
    // Some go together with others, and some were none of their own.
    if (missing.length) isDone = missing.length === all.length;
    if (!isDone && count() >= before) fail(WD_REFUSED);
  }
}
/** Whether steps settle all there is, which one of them does on its own. */
function wdIsAll(page, steps) {
  const [first] = steps;
  if (first.do !== 'settle' || steps.some((one) => one.how !== first.how || one.keep)) return false;
  const { length } = wdNow(page).seen;
  const all = [
    [length + 1, 0],
    [1, length],
    [1, 0],
  ];
  return JSON.stringify(steps.map(({ at, count }) => [at, count])) === JSON.stringify(all);
}
/** Whether there may be tracked changes besides those in the main text. */
const wdHasOthers = (a, doc) =>
  wdHasMargins(a, doc) ||
  ['footnotes', 'endnotes', 'shapes'].some((name) => optional(() => doc[name].length, 0) > 0);
function wdSelect(page, { at, to }) {
  const [first, last] = [wdAt(page, at), wdAt(page, to)];
  const { selection } = page.a;
  wdCursorAt(selection, first.start, Math.max(first.start, last.end - 1));
}
