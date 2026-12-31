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
  if (!a.documents.length) fail(WD_NO_DOCUMENT);
  const key = documentKey(a.activeDocument);
  if (q.op === 'document') {
    const doc = wordDocument(a, key);
    return { guard: key, open: wordDocumentKeys(a), ...wdRead(a, doc, q.from || 0) };
  }
  // The rows of a table can only be added where the cursor is: the document has to be in front.
  if (JSON.stringify(q.guard) !== JSON.stringify(key))
    return { replies: [], failed: WD_OTHER_DOCUMENT };
  const doc = wordDocument(a, key);
  const writes = q.steps.some((step) => !WD_READS.includes(step.do));
  if (writes && wdIsLocked(doc)) return { replies: [], failed: WD_LOCKED };
  const until = Date.now() + WD_SECONDS * 1000;
  const page = { a, doc, track: q.track };
  const tracking = Boolean(doc.trackRevisions());
  const replies = [];
  let failed = null;
  if (writes && tracking !== q.track) doc.trackRevisions = q.track;
  try {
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
  return { replies, failed };
}
const wdIsLocked = (doc) =>
  Boolean(optional(() => doc.readOnly(), false)) ||
  !['no document protection', 'allow only revisions'].includes(
    String(optional(() => doc.protectionType(), 'no document protection')),
  );

// What there is.

/**
 * The same of all elements: at once where Word can do that, or else of one after the other. Of what
 * is inside of them, such as the text of all paragraphs, it only gives a list of nothing.
 */
function wdEach(all, count, read) {
  if (!count) return [];
  const some = optional(() => read(all), null);
  if (Array.isArray(some) && some.length === count && some.every((one) => one != null)) return some;
  const each = [];
  for (let i = 0; i < count; i++) each.push(optional(() => read(all[i]), null));
  return each;
}
const WD_ADDED = ['revision insert', 'revision move to', 'revision cell insertion'];
const WD_DELETED = ['revision delete', 'revision move from', 'revision cell deletion'];
/** The tracked changes in a range, in order. */
function wdChanges(range) {
  const all = range.revisions;
  const count = optional(() => all.length, 0);
  return wdEach(all, count, (one) => one.revisionType()).map((type, i) => ({
    kind: WD_ADDED.includes(String(type))
      ? 'added'
      : WD_DELETED.includes(String(type))
        ? 'deleted'
        : 'looks',
    ...wdSaid(all[i].textObject),
  }));
}
/** Where a range is and what it reads, in one question. */
function wdSaid(range) {
  const { content, startOfContent, endOfContent, ...said } = range.properties();
  return { ...said, start: startOfContent, end: endOfContent, raw: String(content || '') };
}
const wdDeleted = (changes) => changes.filter(({ kind }) => kind === 'deleted');
const wdIsIn = (place, all) => all.some(({ start, end }) => place >= start && place < end);
const wdMeets = ({ start, end }, all) => all.some((one) => one.start < end && one.end > start);
/** What of fields nobody sees: their code, and the signs before, between and behind it. */
function wdCodes(range) {
  const { fields } = range;
  const count = optional(() => fields.length, 0);
  const codes = wdEach(fields, count, (one) => one.fieldCode.startOfContent());
  const starts = wdEach(fields, count, (one) => one.resultRange.startOfContent());
  const ends = wdEach(fields, count, (one) => one.resultRange.endOfContent());
  return codes.flatMap((code, i) =>
    code === null || starts[i] === null || ends[i] === null
      ? []
      : [
          { start: code - 1, end: starts[i] },
          { start: ends[i], end: ends[i] + 1 },
        ],
  );
}
/**
 * The tables, each with its cells and where they are. One within a cell belongs to that cell.
 * `marks` are the places where cells and rows end, where the text has them.
 */
function wdTables(doc, marks = []) {
  const tables = [];
  const { length } = doc.tables;
  for (let i = 0; i < length; i++) {
    const own = doc.tables[i].textObject;
    const { cells } = own;
    const count = cells.length;
    const rows = wdEach(cells, count, (one) => one.rowIndex());
    const columns = wdEach(cells, count, (one) => one.columnIndex());
    const [start, end] = [own.startOfContent(), own.endOfContent()];
    const inside = marks.filter((place) => place >= start && place < end);
    // Behind the last cell of a row there is another mark, that of the row.
    const isWhole = inside.length === count + new Set(rows).size;
    let from = start;
    let next = 0;
    const all = rows.map((row, n) => {
      if (!isWhole) {
        const said = wdSaid(cells[n].textObject);
        return { row, column: columns[n], start: said.start, end: said.end };
      }
      const cell = { row, column: columns[n], start: from, end: inside[next++] + 1 };
      from = cell.end;
      if (rows[n + 1] !== row) from = inside[next++] + 1;
      return cell;
    });
    tables.push({
      ...{ start, end },
      cells: all.filter((one) => !all.some((other) => other !== one && wdHolds(other, one))),
    });
  }
  return tables;
}
const wdHolds = (one, other) => one.start <= other.start && one.end >= other.end;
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
function wdSplit(a, doc, count, gone, codes) {
  const { raw, end } = wdSaid(doc.textObject);
  // The end of a cell or a row reads as two signs, and is one.
  const signs = raw.match(/\r\u0007|[\s\S]/g) || [];
  // What is deleted and the code of a field may not be in the text, and still have their places.
  for (const get of [() => [], () => gone, codes, () => [...gone, ...codes()]]) {
    const hidden = get();
    const places = wdOutside(end, hidden);
    if (places.length !== signs.length) continue;
    const list = wdByMarks(a, doc, count, gone, { places, signs });
    // As many may be hidden for another reason, so Word is asked about two of them.
    const around = [hidden[0], hidden[hidden.length - 1]].filter(Boolean);
    const fits = around.every(({ start }) => {
      const own = list && list.find((one) => one.end > start);
      return own && doc.paragraphs[own.index].textObject.endOfContent() === own.end;
    });
    if (list && fits) return { list, marks: places.filter((_, i) => signs[i] === '\r\u0007') };
  }
  return undefined;
}
/** Cuts a text at the marks that end its paragraphs, when that gives as many as there are. */
function wdByMarks(a, doc, count, gone, { places, signs }) {
  const endsBy = (isEnd) => places.filter((_, i) => isEnd(signs[i])).map((place) => place + 1);
  let ends = endsBy((sign) => sign === '\r' || sign === '\r\u0007');
  if (ends.length < count) {
    // The mark of a paragraph that is deleted may not be in the text.
    const lost = gone.flatMap(({ start, end }) => {
      const { paragraphs } = a.createRange(doc, { start, end });
      return Array.from({ length: paragraphs.length }, (_, i) =>
        paragraphs[i].textObject.endOfContent(),
      ).filter((place) => place > start && place <= end);
    });
    ends = [...new Set([...ends, ...lost])].sort((one, other) => one - other);
  }
  // A break between sections ends a paragraph as well, and one between pages doesn't.
  if (ends.length !== count) ends = endsBy((sign) => /[\r\u000c]/.test(sign));
  if (ends.length !== count) return undefined;
  let next = 0;
  return ends.map((end, index) => {
    const from = next;
    while (next < places.length && places[next] < end) next++;
    return {
      index,
      start: index ? ends[index - 1] : 0,
      end,
      raw: signs.slice(from, next).join(''),
    };
  });
}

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
  const hidden = said.length === all.length ? [] : codes();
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
function wdText(a, doc) {
  const all = doc.paragraphs;
  const count = all.length;
  const changes = wdChanges(doc);
  const gone = wdDeleted(changes);
  let known;
  const codes = () => (known = known || wdCodes(doc));
  const split = wdSplit(a, doc, count, gone, codes);
  const own = split ? split.list : [];
  for (let index = own.length; index < count; index++)
    own.push({ index, ...wdSaid(all[index].textObject) });
  const tables = wdTables(doc, split ? split.marks : []);
  const list = own.map((one) => wdPlace(one, gone, codes));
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
  const last = list[count - 1];
  for (const one of list) {
    if (one.endsRow) one.hidden = true;
    else if (one.cell)
      one.hidden = one.cell.table.gone.has(one.cell.row) || (one.isGone && !one.text);
    else one.hidden = one.isGone && !one.text;
  }
  // The very last mark can't be deleted. Without words of its own it ends the paragraph before it
  // when the mark of that one is.
  if (last && !last.text && !last.cell) {
    const at = list.map((one) => one !== last && !one.hidden).lastIndexOf(true);
    const before = list[at];
    // Behind a table there is always a paragraph: its words are gone, and that is all that can be.
    const isBehindTable = list.slice(at, -1).some((one) => one.endsRow || one.cell);
    const isCut = wdMeets({ start: last.start, end: last.end - 1 }, gone);
    last.hidden = Boolean(before && (isBehindTable ? isCut : before.isGone));
  }
  const text = { list, tables, changes, seen: list.filter(({ hidden }) => !hidden) };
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

/** What Word tells of all paragraphs at once. */
const WD_PLAIN = {
  ...{ outline: 'outlineLevel', align: 'alignment', before: 'spaceBefore', after: 'spaceAfter' },
  ...{ line: 'lineSpacing', left: 'paragraphLeftIndent', first: 'firstLineIndent' },
};
const wdRounded = (value) => Math.round(value * 100) / 100;
/** #RRGGBB. Office counts to 255 or to 65535. */
function wdHex(color, isFine) {
  if (!Array.isArray(color) || color.length < 3) return undefined;
  return (
    '#' +
    color
      .slice(0, 3)
      .map((one) => Math.min(255, Math.max(0, Math.round(isFine ? one / 257 : one))))
      .map((one) => one.toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase()
  );
}
/** What isn't the same for all of its words is left out. */
function wdLook(said, text, isFine) {
  const look = {};
  for (const key of ['bold', 'italic', 'strike'])
    if (typeof said[key] === 'boolean') look[key] = said[key];
  if (said.underline) look.underline = String(said.underline) !== 'underline none';
  const color = wdHex(said.color, isFine);
  if (color) look.color = color;
  if (said.highlight) look.highlight = WD_LIGHTS[String(said.highlight)] || 'none';
  if (said.size > 0 && said.size < WD_MIXED) look.size = wdRounded(said.size);
  const isHan = (text.match(/[\u3400-\u9fff]/g) || []).length * 3 > text.length;
  // A name such as +Body Asian () stands for a font of the document's theme.
  const font = [isHan && said.asian, said.font].find((one) => one && !String(one).startsWith('+'));
  if (font) look.font = String(font);
  const align = Object.keys(WD_ALIGNS).find((one) => WD_ALIGNS[one] === String(said.align));
  if (align) look.align = align;
  for (const key of ['before', 'after', 'left', 'first'])
    if (typeof said[key] === 'number' && Math.abs(said[key]) < WD_MIXED)
      look[key] = wdRounded(said[key]);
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
/** So many paragraphs are asked about in one go. */
const WD_STRETCH = 64;
/**
 * The style, the letters and the lists of paragraphs that follow each other: of all in one go when
 * they are the same, or else of one half after the other. Word says when they differ, but for
 * letters that are struck out.
 */
function wdLetters(a, doc, own) {
  const [first, last] = [own[0], own[own.length - 1]];
  const range =
    own.length > 1
      ? a.createRange(doc, { start: first.start, end: last.end })
      : doc.paragraphs[first.index].textObject;
  const {
    bold,
    italic,
    underline,
    highlightColorIndex: highlight,
  } = optional(() => range.properties(), {});
  const font = optional(() => range.fontObject.properties(), {});
  const list = optional(() => range.listFormat.properties(), {});
  // That of the text would be the one of a table around it, or of its letters.
  const style = optional(() => range.paragraphFormat.style.nameLocal(), null);
  const isNumbered = !['list no numbering', 'list bullet'].includes(String(list.listType));
  const differ =
    [style, bold, italic, underline, highlight, font.fontSize, font.colorIndex].some(
      (one) => one == null,
    ) ||
    !font.name ||
    isNumbered;
  if (differ && own.length > 1) {
    const half = Math.ceil(own.length / 2);
    return [...wdLetters(a, doc, own.slice(0, half)), ...wdLetters(a, doc, own.slice(half))];
  }
  const said = {
    ...{ style, bold, italic, underline, highlight, strike: font.strikeThrough },
    ...{ color: font.colorIndex == null ? null : font.color, size: font.fontSize, font: font.name },
    ...{ asian: font.eastAsianName, list: list.listType },
    ...{ sign: list.listString, depth: list.listLevelNumber },
  };
  return own.map(() => said);
}
/** The document from a paragraph on, as far as it gets, and where the next one begins. */
function wdRead(a, doc, from) {
  const until = Date.now() + WD_SECONDS * 1000;
  const text = wdText(a, doc);
  const { seen, list, changes } = text;
  const all = doc.paragraphs;
  const plain = Object.entries(WD_PLAIN).map(([key, name]) => [
    key,
    wdEach(all, list.length, (one) => one[name]()),
  ]);
  const plainly = (own) => Object.fromEntries(plain.map(([key, said]) => [key, said[own.index]]));
  const some = [];
  let next = from;
  while (next < seen.length && (next === from || Date.now() < until)) {
    // Those that follow each other and look alike so far are asked about together.
    const alike = JSON.stringify(plainly(seen[next]));
    const own = [];
    while (next < seen.length && own.length < WD_STRETCH) {
      const [one, last] = [seen[next], own[own.length - 1]];
      if (last && (one.index !== last.index + 1 || JSON.stringify(plainly(one)) !== alike)) break;
      own.push(one);
      next++;
    }
    some.push(
      ...wdLetters(a, doc, own).map((said, i) => ({
        own: own[i],
        said: { ...plainly(own[i]), ...said },
      })),
    );
  }
  const isFine = some.some(
    ({ said }) => Array.isArray(said.color) && said.color.some((n) => n > 255),
  );
  const paragraphs = some.map(({ own, said }) => {
    const { key, style } = wdStyleOf(said.style);
    const [, outline] = /^outline level([1-9])$/.exec(String(said.outline)) || [];
    const [, level = outline] = /^heading (\d)$/.exec(key || '') || [];
    return {
      text: own.text,
      style,
      key: key || null,
      level: level && (!key || key.startsWith('heading')) ? Number(level) : null,
      item: wdItem(said) || null,
      cell: own.cell
        ? {
            table: own.cell.table.number,
            row: own.cell.table.rows.indexOf(own.cell.row) + 1,
            column: own.cell.column,
          }
        : null,
      look: wdLook(said, own.text, isFine),
      tracked: wdMeets(own, changes) || null,
    };
  });
  const info = { paragraphs };
  if (!from) Object.assign(info, wdBesides(a, doc, text));
  return { info, next: next < seen.length ? next : null };
}
function wdBesides(a, doc, text) {
  const { shown, changes } = text;
  const count = (read) => Number(optional(read, 0)) || 0;
  const margin = (get) =>
    optional(
      () =>
        /[^\s\u0000-\u001f]/.test(
          String(get(doc.sections[0], { index: 'header footer primary' }).textObject.content()),
        ),
      false,
    );
  const besides = {
    headers: margin((...own) => a.getHeader(...own)) || margin((...own) => a.getFooter(...own)),
    notes: count(() => doc.footnotes.length) + count(() => doc.endnotes.length),
    pictures: count(() => doc.inlineShapes.length),
    boxes: count(() => doc.shapes.length),
  };
  const others = Object.entries(besides).filter(([, value]) => value);
  return {
    name: String(doc.name()),
    tables: shown.map((table, i) => ({
      rows: table.rows.length,
      columns: table.columns,
      header:
        optional(() => doc.tables[text.tables.indexOf(shown[i])].rows[0].headingFormat(), false) ===
          true || null,
    })),
    comments: wdComments(doc, text).map(({ indexes: _, ...one }) => one),
    selected: wdSelected(a, text),
    tracking: Boolean(doc.trackRevisions()),
    tracked: changes.length,
    locked: wdIsLocked(doc) || null,
    besides: others.length ? Object.fromEntries(others) : null,
    // Word can't be told to answer a comment or to close it.
    plainComments: true,
  };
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

/** A name for a comment, which has none: by who wrote it when, and what. */
function wdNameOf(words) {
  let [one, other] = [0x811c9dc5, 0x1505];
  for (let i = 0; i < words.length; i++) {
    const code = words.charCodeAt(i);
    one = Math.imul(one ^ code, 0x01000193);
    other = (Math.imul(other, 33) + code) | 0;
  }
  return 'c' + [one, other].map((n) => (n >>> 0).toString(16).padStart(8, '0')).join('');
}
/** The comments in the main text. Those on the same words that follow one are its answers. */
function wdComments(doc, { seen }) {
  const all = doc.wordComments;
  const count = optional(() => all.length, 0);
  const authors = wdEach(all, count, (one) => one.author());
  const texts = wdEach(all, count, (one) => one.commentText.content());
  const dates = wdEach(all, count, (one) => one.dateValue());
  const starts = wdEach(all, count, (one) => one.scope.startOfContent());
  const ends = wdEach(all, count, (one) => one.scope.endOfContent());
  const comments = [];
  const names = new Map();
  for (let i = 0; i < count; i++) {
    const [start, end] = [starts[i], ends[i]];
    const at = seen.findIndex((own) => start >= own.start && start < own.end);
    if (start === null || at < 0) continue;
    const author = String(authors[i] || '');
    const text = String(texts[i] || '')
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

const wdNow = (page) => (page.text = page.text || wdText(page.a, page.doc));
function wdForget(page) {
  page.text = undefined;
}
const wdRange = (page, { start, end }) => page.a.createRange(page.doc, { start, end });
/** A paragraph as the page has it: without the signs that stand for something else. */
const wdPlain = (text) =>
  [...String(text)]
    .filter((one) => !WD_SIGNS.test(one))
    .join('')
    .replace(/[\r\n]+$/, '');
/** Asks how a paragraph is by now. */
function wdRenew(page, own) {
  const range = page.doc.paragraphs[own.index].textObject;
  const [start, end] = [range.startOfContent(), range.endOfContent()];
  const by = end - own.end;
  Object.assign(own, { start, end, raw: String(range.content() || ''), isStale: false });
  wdPlace(own, wdDeleted(wdChanges(range)), () => wdCodes(range));
  return by;
}
/** The paragraph with this number, if it still reads as it was to. */
function wdAt(page, number, was) {
  for (let tries = 0; ; tries++) {
    const own = wdNow(page).seen[number - 1];
    if (own && own.isStale) wdRenew(page, own);
    // The person may be writing somewhere before it: then everything has moved.
    const range = own && page.doc.paragraphs[own.index].textObject;
    const isThere =
      own && range.startOfContent() === own.start && String(range.content() || '') === own.raw;
    if (isThere && (was === undefined || own.text === wdPlain(was))) return own;
    if (tries || !own || isThere) fail(WD_CHANGED);
    wdForget(page);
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
    case 'removeTable':
      page.a.delete(wdTable(page, step.table).own);
      return wdForget(page);
    case 'addRows':
      return wdAddRows(page, step);
    case 'removeRows':
      return wdRemoveRows(page, step);
    case 'addColumn':
      return wdAddColumn(page, step);
    case 'removeColumn':
      page.a.delete(wdTable(page, step.table).own.columns[step.at - 1]);
      return wdForget(page);
    case 'comment':
      return wdComment(page, step);
    case 'uncomment':
      return wdUncomment(page, step);
    case 'tracked':
      return {
        tracked: wdTold(wdStretch(page, step)).map(({ kind, text, author }) => ({
          kind,
          text,
          author,
        })),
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
  const { end } = own;
  const range = page.doc.paragraphs[own.index].textObject;
  own.isStale = true;
  wdShift(page, own.index, end, range.endOfContent() - end);
}
/** What comes after a paragraph has moved, and what it is in has another end. */
function wdShift({ text }, index, last, by) {
  if (!by) return;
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
 * the words of the one before it.
 */
function wdPlaceFor(page, own, side) {
  const { list, tables } = wdNow(page);
  const { table } = own.cell || {};
  const isAfter = side === 'after';
  const inside = (one) => table && one.start >= table.start && one.start < table.end;
  const next = isAfter
    ? list.find((one) => one.index > own.index && !inside(one))
    : table
      ? list.find(inside)
      : own;
  // Behind a mark that is deleted something new would go on with the words before it.
  const isOpen = isAfter && !table && own.isGone;
  if (!next || isOpen) return { start: own.end - 1, isEnd: true };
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
  wdForget(page);
  const empty = wdNow(page).list[next.index];
  if (empty.start === next.start && !empty.cell && !empty.text)
    return { start: empty.start, isEmpty: true };
  if (!before || before.cell || before.endsRow) fail(WD_REFUSED);
  return { start: before.end - 1 };
}
/** Writes paragraphs there, and says where each of them is. */
function wdWrite(page, { start, isBefore, isEmpty }, texts) {
  const words = texts.map(wdWritten).join('\r');
  wdRange(page, { start, end: start }).content = isEmpty
    ? words
    : isBefore
      ? words + '\r'
      : '\r' + words;
  let place = isBefore || isEmpty ? start : start + 1;
  wdForget(page);
  return texts.map((text) => {
    const own = { start: place, end: place + text.length + 1 };
    place = own.end;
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
}
/** What doesn't come from the paragraph beside which something new was written. */
const WD_BARE = { bold: false, italic: false, underline: false, strike: false, highlight: 'none' };
function wdDressNew(page, own, paragraphs, spans) {
  const [{ style, item, look = {}, parts }] = paragraphs;
  const range = wdRange(page, own);
  wdSetStyle(page, own, style);
  const isPlain = ['normal', 'list bullet', 'list number'].includes(style.key);
  const kind = /^list (bullet|number)$/.exec(style.key || '');
  const wanted = item || (kind ? { depth: 0, ordered: kind[1] === 'number' } : undefined);
  if (wanted) {
    wdSetItem(page, own, { ...wanted, depth: 0 });
    // Those that follow each other on a level in one go.
    for (let i = 0; i < spans.length;) {
      const { depth } = paragraphs[i].item || wanted;
      let last = i;
      while (last + 1 < spans.length && (paragraphs[last + 1].item || wanted).depth === depth)
        last++;
      // The first of all may stay where it is, and is no reason for the others to do so.
      if (!wdSetDepth(page, { start: spans[i].start, end: spans[last].end }, depth) && last > i)
        wdSetDepth(page, { start: spans[i + 1].start, end: spans[last].end }, depth);
      i = last + 1;
    }
  } else wdNoItem(page, range);
  const text = paragraphs.flatMap((one) => one.parts.map((part) => part.text)).join('');
  wdSetLetters(
    range,
    { ...(isPlain && WD_BARE), ...look },
    text || parts.map((p) => p.text).join(''),
  );
  wdSetPlace(range.paragraphFormat, look);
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
  if (Array.isArray(now) && wdHex(now, false) !== hex.toUpperCase())
    font.color = own.map((n) => n * 257);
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
    // Chinese has a font of its own.
    if (/[\u3400-\u9fff]/.test(text + look.font)) font.eastAsianName = look.font;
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
const wdListOf = (range) =>
  wdItem({
    list: optional(() => range.listFormat.listType(), null),
    sign: optional(() => range.listFormat.listString(), ''),
    depth: optional(() => range.listFormat.listLevelNumber(), 1),
  });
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
/** Puts paragraphs into a list: that of the one before them, unless they are the first of theirs. */
function wdSetItem(page, own, { depth, ordered, first }) {
  const { a } = page;
  const range = wdRange(page, own);
  const { listFormat } = range;
  const join = (listTemplate) =>
    a.applyListFormatTemplate(listFormat, {
      // Given to a whole list, it begins at one again.
      ...{ listTemplate, continuePreviousList: !first, applyTo: 'list apply to selection' },
    });
  const now = wdListOf(range);
  const isSame = now && now.ordered === ordered;
  if (now && !isSame) a.removeNumbers(listFormat);
  if (!isSame) {
    const before = own.start ? wdRange(page, { start: own.start - 1, end: own.start }) : undefined;
    const above = before && wdListOf(before);
    if (above && above.ordered === ordered) join(before.listFormat.listTemplate);
    else if (ordered) a.applyNumberDefault(listFormat, WD_LEVELS);
    else a.applyBulletDefault(listFormat, WD_LEVELS);
  } else if (first && ordered && listFormat.listValue() !== 1) join(listFormat.listTemplate);
  // That a new list begins one level down can't be, and is no reason to have none.
  if (!wdSetDepth(page, own, depth) && isSame && !first) fail(WD_REFUSED);
}
function wdDress(page, { at, was, style, item, look, part }) {
  const own = wdAt(page, at, was);
  if (part) {
    wdSetLetters(wdRange(page, wdSpan(own, part.from, part.to)), look || {}, own.text);
    return;
  }
  const { start, end } = own;
  const range = wdRange(page, { start, end });
  if (style) wdSetStyle(page, own, style);
  if (item === null) wdNoItem(page, range);
  else if (item) wdSetItem(page, own, item);
  if (look) {
    wdSetLetters(range, look, own.text);
    wdSetPlace(range.paragraphFormat, look);
  }
  // Tracked, a change of looks is one more tracked change, and the places stay.
}

// What goes and what moves.

/** Makes the last paragraph, whose end can't be deleted, look like another one. */
function wdLikeOther(page, last, other) {
  const [to, from] = [last, other].map((own) => page.doc.paragraphs[own.index]);
  const about = (one) => {
    const { depth, ordered } = wdListOf(one.textObject) || {};
    const own = Object.values(WD_PLAIN).map((name) => optional(() => one[name](), null));
    return JSON.stringify([...own, optional(() => one.style.nameLocal(), null), depth, ordered]);
  };
  // Tracked, a change of nothing is one more change to look at.
  if (about(to) !== about(from)) to.textObject.paragraphFormat = from.textObject.paragraphFormat;
}
/** Deletes paragraphs. Those before what is deleted already are taken out with it in between. */
function wdRemove(page, own) {
  const [first, last] = [own[0], own[own.length - 1]];
  if (own.some(({ cell }) => cell)) fail(WD_REFUSED);
  wdCut(page, first.start, last.end);
}
/** Deletes whole paragraphs, from one place to another. */
function wdCut(page, start, end) {
  // Behind it there may only be what a tracked change has deleted.
  const after = wdNow(page).list.filter((one) => one.start >= end);
  const isEnd = page.track ? after.every(({ hidden }) => hidden) : !after.length;
  if (isEnd && !after.some((one) => one.cell || one.endsRow)) wdCutEnd(page, start);
  else page.a.delete(wdRange(page, { start, end }));
  wdForget(page);
}
/** Deletes what a text ends with, from a paragraph on. Its very last mark stays. */
function wdCutEnd(page, start) {
  const { list } = wdNow(page);
  const last = list[list.length - 1];
  const first = list.findIndex((one) => one.start >= start);
  // What a tracked change has deleted may be in between.
  const before = list
    .slice(page.track ? 0 : Math.max(0, first - 1), first)
    .reverse()
    .find((one) => !one.hidden || one.endsRow);
  if (before && !before.cell && !before.endsRow) {
    // That mark takes the place of the one before, and has to look like it.
    wdLikeOther(page, last, before);
    page.a.delete(wdRange(page, { start: before.end - 1, end: last.end - 1 }));
  } else if (last.end - 1 > start) page.a.delete(wdRange(page, { start, end: last.end - 1 }));
  wdForget(page);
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
  }
  // A table goes with the ends of its rows.
  const sources = groups
    .filter((group) => group.length)
    .map((group) => {
      const last = group[group.length - 1];
      const end = last.cell ? last.cell.table.end : last.end;
      return { start: group[0].start, end, text: group.filter((one) => !one.hidden) };
    });
  const length = () => page.doc.textObject.endOfContent();
  const first = length();
  const place = wdPlaceFor(page, target, side);
  /** Where something is by now that was there before. */
  const now = (one) => one + (one >= place.start ? length() - first : 0);
  let spot = place.start;
  // An empty paragraph to put them before, for as long as it takes.
  const extra = !place.isBefore;
  if (extra && !place.isEmpty) wdRange(page, { start: spot, end: spot }).content = '\r';
  if (extra && !place.isEmpty) spot++;
  for (const source of sources) {
    const from = { start: now(source.start), end: now(source.start) + source.end - source.start };
    const start = length();
    wdRange(page, { start: spot, end: spot }).formattedText = wdRange(page, from).formattedText;
    // What was deleted in it by a tracked change may have come along.
    if (length() - start === from.end - from.start) wdLeaveOut(page, source, spot);
    spot += length() - start;
  }
  if (extra && place.isEnd) wdEndWith(page, spot);
  else if (extra) page.a.delete(wdRange(page, { start: spot, end: spot + 1 }));
  const ends = sources.map(({ start, end }) => ({ start: now(start), size: end - start }));
  for (const { start, size } of ends.reverse()) {
    wdForget(page);
    wdCut(page, start, start + size);
  }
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
  wdForget(page);
  const { list } = wdNow(page);
  const empty = list.find((one) => one.start === start);
  const before = empty && list[empty.index - 1];
  if (before && !before.cell && !before.endsRow) {
    wdLikeOther(page, empty, before);
    page.a.delete(wdRange(page, { start: before.end - 1, end: before.end }));
  }
  wdForget(page);
}

// Tables.

/** A table by the number it is seen with. */
function wdTable(page, number) {
  const text = wdNow(page);
  const table = text.shown[number - 1];
  if (!table) fail(WD_CHANGED);
  return { ...table, own: page.doc.tables[text.tables.indexOf(table)] };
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
  selection.selectionStart = cell.start;
  selection.selectionEnd = cell.start;
  act(selection);
  const by = doc.textObject.endOfContent() - length;
  wdForget(page);
  if (!isText) return;
  const now = (place) => (place > cell.start ? place + by : place);
  optional(() => {
    selection.selectionEnd = now(end);
    selection.selectionStart = now(start);
    selection.selectionEnd = now(end);
  }, null);
}
function wdAddTable(page, { at, side, was, rows }) {
  const own = wdAt(page, at, was);
  const text = wdNow(page);
  const place = wdPlaceFor(page, own, side);
  const { list } = wdNow(page);
  // Two tables that touch are one: a paragraph has to be between them, and one behind the last.
  const next = place.isBefore && list.find((one) => one.start === place.start);
  const isBehindTable = next && next.index > 0 && list[next.index - 1].endsRow;
  let { start } = place;
  if (!place.isEmpty && (!place.isBefore || isBehindTable)) {
    wdRange(page, { start, end: start }).content = '\r';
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
  wdForget(page);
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
  wdForget(page);
}
function wdAddRows(page, { table: number, at, side, rows }) {
  const table = wdTable(page, number);
  const row = table.rows[at - 1];
  if (!row) fail(WD_CHANGED);
  const { column } = table.cells.find((cell) => cell.row === row);
  wdAtCell(page, table, { row, column }, (selection) =>
    page.a.insertRows(selection, {
      position: side === 'after' ? 'below' : 'above',
      numberOfRows: rows.length,
    }),
  );
  const first = side === 'after' ? row + 1 : row;
  for (let i = rows.length - 1; i >= 0; i--)
    for (let own = rows[i].length; own > 0; own--)
      wdFill(page, table.own, first + i, own, rows[i][own - 1]);
  wdForget(page);
}
function wdRemoveRows(page, { table: number, at, count }) {
  const table = wdTable(page, number);
  const rows = table.rows.slice(at - 1, at - 1 + count);
  if (rows.length < count) fail(WD_CHANGED);
  for (const row of rows.reverse()) page.a.delete(table.own.rows[row - 1]);
  wdForget(page);
}
function wdAddColumn(page, { table: number, at, side, cells }) {
  const table = wdTable(page, number);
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
  wdForget(page);
}

// Comments and tracked changes.

function wdComment(page, { at, was, part, text }) {
  const own = wdAt(page, at, was);
  const span = part
    ? wdSpan(own, part.from, part.to)
    : { start: own.start, end: Math.max(own.end - 1, own.start) };
  const names = new Set(wdComments(page.doc, wdNow(page)).map(({ id }) => id));
  page.a.make({
    ...{ new: 'wordComment', at: wdRange(page, span) },
    withProperties: { commentText: text },
  });
  wdForget(page);
  const added = wdComments(page.doc, wdNow(page)).find(({ id }) => !names.has(id));
  return added ? { id: added.id } : {};
}
function wdUncomment(page, { id }) {
  const own = wdComments(page.doc, wdNow(page)).find((one) => one.id === id);
  if (!own) fail(WD_REFUSED);
  // Its answers go with it, the last one first.
  for (const i of [...own.indexes].reverse()) page.a.delete(page.doc.wordComments[i]);
  wdForget(page);
}
/** From where to where some paragraphs are, or, with a count of 0, what is right before one. */
function wdStretch(page, { at, count }) {
  const { seen } = wdNow(page);
  for (const one of seen) if (one.isStale) wdForget(page);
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
/** The tracked changes between two places, with what they are about. */
function wdTold({ page, start, end }) {
  if (end <= start) return [];
  const range = wdRange(page, { start, end });
  const all = range.revisions;
  const changes = wdChanges(range);
  const count = changes.length;
  const texts = wdEach(all, count, (one) => one.textObject.content());
  const authors = wdEach(all, count, (one) => one.author());
  return changes.flatMap(({ kind, ...place }, i) => {
    if (!wdMeets(place, [{ start, end }]) && place.start !== null) return [];
    const words = String(texts[i] || '')
      .replace(/\r\u0007?/g, '\n')
      .replace(/\n+$/, '');
    return [
      {
        ...{ kind, index: i, revision: () => all[i] },
        text: kind === 'looks' ? '' : wdPlain(words),
        author: String(authors[i] || ''),
      },
    ];
  });
}
function wdSettle(page, step) {
  const { how, keep = [] } = step;
  const kept = [...(keep || [])];
  const all = wdTold(wdStretch(page, step)).filter(({ kind, text }) => {
    const at = kept.findIndex((one) => one.kind === kind && one.text === text);
    if (at >= 0) kept.splice(at, 1);
    return at < 0;
  });
  // The last one first: those before it keep their numbers.
  for (const { revision } of all.reverse()) {
    if (how === 'accept') page.a.accept(revision());
    else page.a.reject(revision());
  }
  wdForget(page);
}
function wdSelect(page, { at, to }) {
  const [first, last] = [wdAt(page, at), wdAt(page, to)];
  const { selection } = page.a;
  selection.selectionStart = first.start;
  selection.selectionEnd = Math.max(first.start, last.end - 1);
}
