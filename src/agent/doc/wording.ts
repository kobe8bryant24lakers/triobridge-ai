// What the person reads of a request: its changes, its steps and why it asks.
import { duration, t } from '../../i18n';
import { editsBetween } from '../../document/edits';
import type { Every } from '../../document/kinds';
import type { Highlight, Look, StyleName } from '../../document/types';
import type { Why } from './checks';
import type { DocChange, TextChange } from './desk';
import { placeOf, placesOf } from './map';
import { isShort, MOST_QUOTED, previewOf, type Preview } from './preview';
import type { Issue } from './review';
import type { Asks, Step, TurnState } from './turn';

const some = (n: number, noun: string) =>
  `${n.toLocaleString('en-US')} ${noun}${n === 1 ? '' : 's'}`;
const colon = () => t('：', ': ');
const comma = () => t('、', ', ');
const capital = (text: string) => text.charAt(0).toUpperCase() + text.slice(1);
/** “…”, with spaces that would otherwise not be seen. */
function quoted(text: string): string {
  const own = text.replace(/\s+/g, ' ');
  const shown = own.trim() ? own.trim() : '␣'.repeat(text.length);
  return `“${shown.length > MOST_QUOTED ? `${shown.slice(0, MOST_QUOTED).trimEnd()}…` : shown}”`;
}
const before = (words: string) =>
  `${words.length > 40 ? `${words.slice(0, 40).trimEnd()}…` : words}${colon()}`;
/** The heading that a change is under. */
const under = ({ place }: DocChange) => (place?.heading ? before(place.heading) : '');
/** The same, or the heading itself where the change is in one. */
const inside = (change: DocChange) =>
  change.place?.isHeading && change.ids.length === 1 ? before(change.place.words) : under(change);

const STYLES: Record<string, () => string> = {
  normal: () => t('正文', 'Normal'),
  title: () => t('文档标题', 'Title'),
  subtitle: () => t('副标题', 'Subtitle'),
  quote: () => t('引用', 'Quote'),
  caption: () => t('题注', 'Caption'),
  'list bullet': () => t('项目符号列表', 'List Bullet'),
  'list number': () => t('编号列表', 'List Number'),
};
function styleText(style: StyleName): string {
  if ('name' in style) return t(`“${style.name}”样式`, `the style “${style.name}”`);
  const [, level] = /^heading (\d)$/.exec(style.key) ?? [];
  return level ? t(`标题 ${level}`, `Heading ${level}`) : STYLES[style.key]();
}
const LIGHTS: Record<Highlight, () => string> = {
  none: () => t('去掉突出显示', 'not highlighted'),
  yellow: () => t('黄色突出显示', 'highlighted in yellow'),
  green: () => t('绿色突出显示', 'highlighted in green'),
  turquoise: () => t('青色突出显示', 'highlighted in turquoise'),
  pink: () => t('粉色突出显示', 'highlighted in pink'),
  blue: () => t('蓝色突出显示', 'highlighted in blue'),
  red: () => t('红色突出显示', 'highlighted in red'),
  gray: () => t('灰色突出显示', 'highlighted in gray'),
};
/** What is set on words or paragraphs. */
function looks(look: Look): string {
  const { size, font, before, after, line } = look;
  const LOOKS: [keyof Look, () => string][] = [
    ['bold', () => (look.bold ? t('加粗', 'bold') : t('不加粗', 'not bold'))],
    ['italic', () => (look.italic ? t('斜体', 'italic') : t('不斜体', 'not italic'))],
    [
      'underline',
      () => (look.underline ? t('下划线', 'underlined') : t('无下划线', 'not underlined')),
    ],
    [
      'strike',
      () => (look.strike ? t('删除线', 'struck through') : t('无删除线', 'not struck through')),
    ],
    ['size', () => t(`字号 ${size}`, `${size} pt`)],
    ['font', () => t(`字体 ${font}`, font!)],
    ['color', () => t('文字颜色', 'text color')],
    ['highlight', () => LIGHTS[look.highlight!]()],
    [
      'align',
      () =>
        ({
          left: t('左对齐', 'left'),
          center: t('居中', 'centered'),
          right: t('右对齐', 'right'),
          justify: t('两端对齐', 'justified'),
        })[look.align!],
    ],
    ['before', () => t(`段前 ${before} 磅`, `${before} pt above`)],
    ['after', () => t(`段后 ${after} 磅`, `${after} pt below`)],
    ['line', () => t(`行距 ${line}`, `line spacing ${line}`)],
    ['left', () => t('缩进', 'indent')],
    ['first', () => t('首行缩进', 'first line indent')],
  ];
  return LOOKS.flatMap(([key, say]) => (look[key] === undefined ? [] : [say()])).join(comma());
}

const EVERY: Record<Every, (n: number) => string> = {
  amount: (n) => t(`${n} 处金额`, some(n, 'amount')),
  date: (n) => t(`${n} 处日期`, some(n, 'date')),
  percentage: (n) => t(`${n} 处百分比`, some(n, 'percentage')),
  number: (n) => t(`${n} 处数字`, some(n, 'number')),
};

type Words = { segment(text: string): Iterable<{ segment: string; index: number }> };
const { Segmenter } = Intl as {
  Segmenter?: new (language: string, options: { granularity: 'word' }) => Words;
};
/**
 * How far a word goes on around a place in a text, on each side. Chinese has no spaces: what of it
 * is one word only a dictionary knows, and the browser has one.
 */
function wordAround(text: string, from: number, to: number): [before: number, after: number] {
  if (!/[\u3400-\u9fff]/.test(text) || !Segmenter) return [0, 0];
  const start = Math.max(0, from - 12);
  const near = text.slice(start, to + 12);
  const words = [...new Segmenter('zh', { granularity: 'word' }).segment(near)].filter(
    ({ index, segment }) =>
      start + index < to && start + index + segment.length > from && /[\p{L}\p{N}]/u.test(segment),
  );
  if (!words.length) return [0, 0];
  const last = words[words.length - 1];
  return [
    Math.max(0, from - start - words[0].index),
    Math.max(0, start + last.index + last.segment.length - to),
  ];
}
/** Which words become which, where that is short enough to be told. */
function inPlace(texts: TextChange[]): string | undefined {
  if (texts.length !== 1) return undefined;
  const [{ was, now }] = texts;
  const edits = editsBetween(was, now);
  if (!edits.length || edits.length > 2) return undefined;
  let moved = 0;
  const said = edits.map(({ from, to, text: added }) => {
    // A single character is hard to tell: 客戶 → 客户 says more than 戶 → 户.
    const [before, after] =
      to - from === added.length && added.length < 3
        ? wordAround(now, from + moved, from + moved + added.length)
        : [0, 0];
    moved += added.length - (to - from);
    const gone = was.slice(from - before, to + after);
    const text = was.slice(from - before, from) + added + was.slice(to, to + after);
    if (!isShort(gone) || !isShort(text)) return undefined;
    if (!text.trim() && gone.trim()) return t(`去掉${quoted(gone)}`, `${quoted(gone)} deleted`);
    if (!gone.trim() && text.trim()) return t(`加上${quoted(text)}`, `${quoted(text)} added`);
    if (!text) return t(`去掉${quoted(gone)}`, `${quoted(gone)} deleted`);
    if (!gone) return t(`加上${quoted(text)}`, `${quoted(text)} added`);
    return `${quoted(gone)} → ${quoted(text)}`;
  });
  return said.every((one) => one !== undefined) ? said.join(comma()) : undefined;
}

/** A change in a line, for the person. */
export function changeText(change: DocChange): string {
  const { ids, place } = change;
  const n = ids.length;
  switch (change.kind) {
    case 'words': {
      const { what, texts, term, table } = change;
      const count = texts.length;
      if (term)
        return `${quoted(term.from)} → ${quoted(term.to)}${t(`，共 ${term.count} 处`, `, ${term.count === 1 ? 'once' : some(term.count, 'time')}`)}`;
      if (what === 'tidy') return t(`整理 ${count} 段`, `${some(count, 'paragraph')} tidied`);
      if (what === 'renumber')
        return t(`${count} 个标题重新编号`, `${some(count, 'heading')} renumbered`);
      const where =
        what === 'cells' ? `${t(`表 ${table}`, `Table ${table}`)}${colon()}` : inside(change);
      const words = inPlace(texts);
      // A heading that is new as a whole is named by that.
      if (words && place?.isHeading && words.includes(quoted(place.words))) return words;
      if (words) return where + words;
      if (what === 'cells') return where + t(`改了 ${count} 格`, `${some(count, 'cell')} changed`);
      return (
        where +
        (count > 1
          ? t(`改写 ${count} 段`, `${some(count, 'paragraph')} rewritten`)
          : t('改写一段', 'a paragraph rewritten'))
      );
    }
    case 'add': {
      const { made } = change;
      const tables = made.filter((one) => 'rows' in one);
      const paragraphs = made.flatMap((one) => ('rows' in one ? [] : [one]));
      const first = paragraphs[0];
      const isHeading = first && 'key' in first.style && /^(?:heading|title)/.test(first.style.key);
      if (isHeading) {
        const title = quoted(first.parts.map(({ text }) => text).join(''));
        const rest = paragraphs.length - 1;
        const zh = [rest > 0 && `${rest} 段`, tables.length > 0 && `${tables.length} 个表格`];
        const en = [
          rest > 0 && some(rest, 'paragraph'),
          tables.length > 0 && some(tables.length, 'table'),
        ];
        const and = t(zh.filter(Boolean).join('、'), en.filter(Boolean).join(' and '));
        return t(`新增${title}${and && `，${and}`}`, `New: ${title}${and && ` with ${and}`}`);
      }
      const what = [
        ...(paragraphs.length === 1 ? [t('1 段', 'a new paragraph')] : []),
        ...(paragraphs.length > 1
          ? [t(`${paragraphs.length} 段`, some(paragraphs.length, 'new paragraph'))]
          : []),
        ...tables.map((one) =>
          'rows' in one
            ? t(
                `1 个 ${one.rows.length} 行的表格`,
                `a new table with ${some(one.rows.length, 'row')}`,
              )
            : '',
        ),
      ];
      return `${under(change)}${t('新增 ', '')}${what.join(t('、', ' and '))}`;
    }
    case 'remove': {
      const texts = change.texts.filter((text) => text.trim());
      if (change.section !== undefined)
        return t(`删除“${change.section}”一节`, `The section ${quoted(change.section)} deleted`);
      if (change.empty || (!texts.length && !change.table))
        return t(`删除 ${n} 个空段落`, `${some(n, 'empty paragraph')} deleted`);
      if (!texts.length) return under(change) + t('删除表格', 'the table deleted');
      return (
        under(change) +
        (texts.length === 1
          ? t(`删除${quoted(texts[0])}`, `${quoted(texts[0])} deleted`)
          : t(`删除 ${texts.length} 段`, `${some(texts.length, 'paragraph')} deleted`))
      );
    }
    case 'move': {
      const { section, texts, side } = change;
      const what =
        section !== undefined
          ? t(`${quoted(section)}一节`, `The section ${quoted(section)}`)
          : texts.length === 1
            ? quoted(texts[0])
            : t(`${texts.length} 段`, some(texts.length, 'paragraph'));
      const to = place?.beside ? quoted(place.beside) : t('别处', 'another place');
      return side === 'after'
        ? t(`${what}移到${to}之后`, `${what} moved to after ${to}`)
        : t(`${what}移到${to}之前`, `${what} moved to before ${to}`);
    }
    case 'dress': {
      const { style, list, look, words, like, every, count = 0 } = change;
      const what = every
        ? EVERY[every](count)
        : words !== undefined
          ? quoted(words)
          : n === 1 && place?.words
            ? quoted(place.words)
            : place?.table
              ? t(`${n} 格`, some(n, 'cell'))
              : place?.isHeading
                ? t(`${n} 个标题`, some(n, 'heading'))
                : t(`${n} 段`, some(n, 'paragraph'));
      const cells = place?.table
        ? `${t(`表 ${place.table}`, `Table ${place.table}`)}${colon()}`
        : undefined;
      if (list) {
        const made = {
          bullets: t('项目符号列表', 'a bulleted list'),
          numbers: t('编号列表', 'a numbered list'),
          none: t('普通段落', 'plain text'),
        }[list];
        return under(change) + t(`${what}设为${made}`, `${made} from ${what}`);
      }
      if (style)
        return (
          under(change) + t(`${what}设为${styleText(style)}`, `${styleText(style)} for ${what}`)
        );
      if (like !== undefined)
        return (
          under(change) +
          (like === 'most'
            ? t(`${what}改成和多数段落一样`, `${what} made to look like most others`)
            : t(`${what}改成和另一段一样`, `${what} made to look like another paragraph`))
        );
      // “…” bold; for whole paragraphs the heading says where they are.
      const own = looks(look ?? {});
      const isNamed = words === undefined && !every && n === 1 && !cells && inside(change);
      return isNamed ? isNamed + own : `${cells ?? under(change)}${what}${colon()}${own}`;
    }
    case 'rows': {
      const { added, removed } = change;
      const parts = [
        added.length && t(`新增 ${added.length} 行`, some(added.length, 'new row')),
        removed.length && t(`删除 ${removed.length} 行`, `${some(removed.length, 'row')} deleted`),
      ].filter(Boolean);
      return `${t(`表 ${change.table}`, `Table ${change.table}`)}${colon()}${parts.join(comma())}`;
    }
    case 'columns': {
      const own =
        change.added === undefined
          ? t(`删除“${change.removed}”列`, `column “${change.removed}” deleted`)
          : t(`新增“${change.added}”列`, `new column “${change.added}”`);
      return `${t(`表 ${change.table}`, `Table ${change.table}`)}${colon()}${own}`;
    }
    case 'comment':
      return t(
        `批注${quoted(change.on)}：${change.text}`,
        `Comment on ${quoted(change.on)}: ${change.text}`,
      );
    case 'reply':
      return t(
        `回复${quoted(change.on)}：${change.text}`,
        `Answer to ${quoted(change.on)}: ${change.text}`,
      );
    case 'resolve':
      return t(
        `关闭 ${change.comments.length} 条批注`,
        `${some(change.comments.length, 'comment')} closed`,
      );
    case 'uncomment': {
      const { comments } = change;
      return comments.length === 1
        ? t(
            `删除批注${quoted(comments[0].text)}`,
            `The comment ${quoted(comments[0].text)} deleted`,
          )
        : t(`删除 ${comments.length} 条批注`, `${some(comments.length, 'comment')} deleted`);
    }
    case 'settle':
      return change.how === 'accept'
        ? t(`接受 ${change.count} 处修订`, `${some(change.count, 'tracked change')} accepted`)
        : t(`拒绝 ${change.count} 处修订`, `${some(change.count, 'tracked change')} rejected`);
    case 'undo':
      return t(
        change.requests > 1 ? `撤销前 ${change.requests} 次要求的改动` : '撤销上一次要求的改动',
        `The changes of the last ${change.requests > 1 ? `${change.requests} requests` : 'request'} taken back`,
      );
  }
}

/** A change as it is listed. */
export interface ChangeLine {
  /** The changes it stands for. */
  ids: string[];
  text: string;
  preview?: Preview;
  /** The text names all of the words: the preview only has what is around them. */
  told?: boolean;
  /** It has a place in the document to be shown. */
  goes: boolean;
}
/** What makes paragraphs or words look alike, if that is all a change does. */
const lookIn = (change: DocChange) =>
  change.kind === 'dress'
    ? JSON.stringify([
        ...[change.style, change.list, change.look, change.like, change.words, change.every],
      ])
    : undefined;
/** Two changes that do the same to different paragraphs, as one. */
function both(one: DocChange, other: DocChange): DocChange | undefined {
  if (one.kind !== 'dress' || other.kind !== 'dress' || lookIn(one) !== lookIn(other))
    return undefined;
  const { heading, isHeading, ...place } = one.place ?? { at: 0, words: '' };
  return {
    ...{ ...one, ids: [...one.ids, ...other.ids], texts: [...one.texts, ...other.texts] },
    ...(one.count !== undefined && { count: one.count + (other.count ?? 0) }),
    place: {
      ...place,
      ...(heading && heading === other.place?.heading && { heading }),
      ...(isHeading && other.place?.isHeading && { isHeading }),
    },
  };
}
export function changeLines(changes: DocChange[]): ChangeLine[] {
  const lines: (ChangeLine & { op: number; only?: DocChange })[] = [];
  for (const change of changes) {
    const { id, ids, op } = change;
    const text = changeText(change);
    const last = lines[lines.length - 1];
    // A model that says it paragraph by paragraph does one thing all the same.
    const all = last?.only && last.op !== op && both(last.only, change);
    if (all) {
      last.ids.push(id);
      Object.assign(last, { op, only: all, text: asLine(all) });
      continue;
    }
    if (last?.op === op) {
      // What comes with an operation, such as other numbers for the headings after a new one.
      last.ids.push(id);
      last.text += `${t('；', '; ')}${text}`;
      last.only = undefined;
      continue;
    }
    const preview = previewOf(change);
    const told = change.kind === 'words' && !change.term && inPlace(change.texts) !== undefined;
    lines.push({
      ...{ op, ids: [id], goes: ids.length > 0, only: change, text: asLine(change) },
      ...(told && { told }),
      ...(preview && { preview }),
    });
  }
  return lines.map(({ op: _, only: __, ...line }) => line);
}
/** A heading that is quoted begins with its own letters. */
function asLine(change: DocChange): string {
  const [text, where] = [changeText(change), inside(change)];
  return where && text.startsWith(where) ? text : capital(text);
}

/** Something that doesn't look right after the changes. */
export function issueText(issue: Issue): string {
  switch (issue.kind) {
    case 'differs':
      return t(
        `¶${issue.at} 和要改成的内容不一样，请检查`,
        `¶${issue.at} doesn’t read as it was to. Please check it`,
      );
    case 'flaw':
      return t(`¶${issue.at} 里有“${issue.words}”`, `¶${issue.at} has “${issue.words}”`);
    case 'numbers':
      return t(
        `${placesOf(issue.at)} 的标题编号不连续`,
        `The numbers of the headings are out of order at ${placesOf(issue.at)}`,
      );
    case 'headings':
      return t(
        `${placesOf(issue.at)} 像标题，但还是普通文字`,
        `${placesOf(issue.at)} reads like a heading, and is plain text`,
      );
    case 'levels':
      return t(
        `${placesOf(issue.at)} 跳过了一级标题`,
        `A heading level is left out at ${placesOf(issue.at)}`,
      );
    case 'uneven':
      return t(
        `${placesOf(issue.at)} 和同一组编号的其他标题级别不一样`,
        `${placesOf(issue.at)}: other heading levels than those counted with them`,
      );
    case 'term':
      return t(
        `${placesOf(issue.at)} 里还有“${issue.from}”`,
        `“${issue.from}” is still in ${placesOf(issue.at)}`,
      );
  }
}

/** Why changes went back to the model. */
export function reason(why: Why, figures: string[] = []): string {
  const some = figures.slice(0, 5).join(comma());
  const reasons: Record<Why, () => string> = {
    cannot: () => t('有的改动做不到', 'something can’t be done'),
    beyond: () => t('改到了选中的文字以外', 'it went beyond the selected text'),
    lost: () => t(`会丢掉 ${some}`, `${some} would get lost`),
    unknown: () => t(`${some} 找不到出处`, `no source for ${some}`),
    gone: () => t('会删掉没说要删的内容', 'it would delete what nobody asked to delete'),
    language: () => t('新内容用了另一种语言', 'the new text was in another language'),
    much: () => t('改得太多，不只是纠正错误', 'it wrote anew what only had to be corrected'),
    terms: () => t('还有没换掉的词', 'the old term would still be there'),
    compound: () => t('会改到包含它的长词', 'longer words would change with it'),
    place: () => t('没有放在要求的位置', 'it wasn’t where it was to be'),
    elsewhere: () => t('改到了没说要改的地方', 'it changed what wasn’t meant'),
    misfit: () => t('文字和段落对不上', 'its texts were for other paragraphs'),
    meta: () => t('正文里混进了说明', 'a remark had got into the text'),
    lumped: () => t('几条意见挤在一条批注里', 'several remarks were in one comment'),
    left: () => t('还有没翻译的段落', 'some paragraphs weren’t translated'),
    unanswered: () => t('批注还没有回复', 'the comments had no answer yet'),
    empty: () => t('没有给出改动', 'it gave no changes'),
    needless: () => t('没有需要改的地方', 'there is nothing to change'),
    question: () => t('没有回答问题', 'it didn’t answer the question'),
  };
  return reasons[why]();
}

/** A step of the thought process in a line. What the model thought goes under it. */
export function stepText(step: Step): string {
  switch (step.kind) {
    case 'read': {
      const { paragraphs, words, selected, only } = step;
      const count = words.toLocaleString('en-US');
      if (only)
        return t(
          `只读了选中的文字，${count} 字`,
          `Read only the selected text, ${some(words, 'word')}`,
        );
      const read = t(
        `读了 ${paragraphs.toLocaleString('en-US')} 段，${count} 字`,
        `Read ${some(paragraphs, 'paragraph')}, ${some(words, 'word')}`,
      );
      return selected
        ? `${read}${t(`，选中的是 ${placeOf(selected)}`, `; ${placeOf(selected)} selected`)}`
        : read;
    }
    case 'part':
      return step.part === 1
        ? t(`分成约 ${step.parts} 部分来看`, `Went through it in about ${step.parts} parts`)
        : t(
            `接着看第 ${step.part} 部分，共约 ${step.parts} 部分`,
            `Went on to part ${step.part} of about ${step.parts}`,
          );
    case 'looked':
      return t(`查看了 ${step.count} 处`, `Looked ${some(step.count, 'thing')} up`);
    case 'noted':
      return t('记下了这一部分的要点', 'Noted what matters in this part');
    case 'thought':
      return t(`思考了 ${duration(step.seconds)}`, `Thought for ${duration(step.seconds)}`);
    case 'returned': {
      const why = step.why.map((one) => reason(one, step.figures)).join(t('；', '; '));
      return t(`重新考虑：${why}`, `Thought again: ${why}`);
    }
    case 'misread':
      return t(
        '回答读不出来，请模型重写',
        'The answer couldn’t be read, so the model wrote it again',
      );
    case 'undone':
      return t(
        step.requests > 1 ? `撤销了前 ${step.requests} 次要求的改动` : '撤销了上一次要求的改动',
        `Took back the changes of the last ${step.requests > 1 ? `${step.requests} requests` : 'request'}`,
      );
    case 'made': {
      const { changes, issues } = step;
      const seen = issues
        ? t(`有 ${issues} 处不对`, `${some(issues, 'thing')} look${issues === 1 ? 's' : ''} wrong`)
        : t('没有发现问题', 'nothing looks wrong');
      return t(
        `做了 ${changes} 项改动，检查结果：${seen}`,
        `Made ${some(changes, 'change')} and checked the result: ${seen}`,
      );
    }
  }
}

/** What a turn is doing right now. */
export function phaseLabel({
  phase,
  progress,
  part,
}: Pick<TurnState, 'phase' | 'progress' | 'part'>): string {
  switch (phase) {
    case 'reading':
      return t('正在读取文档', 'Reading the document');
    case 'looking':
      return t('正在查看原文', 'Looking things up');
    case 'checking':
      return t('正在检查结果', 'Checking the result');
    case 'changing':
      return progress && progress.all > 1
        ? t(
            `正在修改 ${Math.min(progress.done + 1, progress.all)}/${progress.all}`,
            `Making change ${Math.min(progress.done + 1, progress.all)} of ${progress.all}`,
          )
        : t('正在修改', 'Making the change');
    default:
      return part
        ? t(
            `正在思考，第 ${part.part} 部分，共约 ${part.parts} 部分`,
            `Thinking, part ${part.part} of about ${part.parts}`,
          )
        : t('正在思考', 'Thinking');
  }
}

/** Why it asks before it changes anything, where it otherwise wouldn't. */
export function whyAsked(asks: Asks): string {
  switch (asks.kind) {
    case 'question':
      return t(
        '你问的是问题，所以没有直接改。要改就点“应用”。',
        'You asked a question, so nothing was changed. Apply this if you want it.',
      );
    case 'gone':
      return t(
        '这样会删掉内容，而你没有这样要求，所以还没有改。确定要删就点“应用”。',
        'This would delete something you didn’t ask to delete, so nothing was changed yet. Apply it if you want that.',
      );
    case 'unknown': {
      const { figures } = asks;
      const own = figures.slice(0, 5).join(comma());
      const more = figures.length - 5;
      return t(
        `${own}${more > 0 ? ` 等 ${figures.length} 个数字` : ''} 在文档、资料和对话里都找不到，所以还没有改。核对后再点“应用”。`,
        `${own}${more > 0 ? ` and ${more} more` : ''} ${figures.length > 1 ? 'are' : 'is'} in none of the paragraphs, files and messages, so nothing was changed yet. Check before you apply it.`,
      );
    }
    case 'language':
      return t(
        '新内容和文档不是同一种语言，而你没有要求翻译，所以还没有改。确定要这样改就点“应用”。',
        'The new text is in another language than the document, and you didn’t ask for a translation, so nothing was changed yet. Apply it if you want that.',
      );
    case 'settled':
      return t(
        `这样会处理 ${asks.count} 处已有的修订，之后无法撤销，所以还没有改。确定就点“应用”。`,
        `This would settle ${some(asks.count, 'tracked change')} that ${asks.count === 1 ? 'was' : 'were'} there before, which can’t be undone, so nothing was changed yet. Apply it if you are sure.`,
      );
  }
}

/** What wasn't taken back. */
export function whatStays({ left, stays }: NonNullable<TurnState['undone']>): string {
  const texts = left
    ? t(
        `有 ${left} 处你后来改过，保持原样。`,
        `${left === 1 ? '1 place was' : `${left} places were`} changed since and stay${left === 1 ? 's' : ''}.`,
      )
    : '';
  const settled = stays.includes('settled')
    ? t(
        '已接受或拒绝的修订没法恢复。',
        'Tracked changes that were accepted or rejected can’t be brought back.',
      )
    : '';
  const comments = stays.includes('comments')
    ? t(
        '删掉的批注已经加回来，但会显示为你写的。',
        'The comments that were deleted are back, but under your name.',
      )
    : '';
  return [texts, settled, comments].filter(Boolean).join(t('', ' '));
}

const isGone = () => t('它需要的内容不在了。', 'What it needs isn’t there any more.');
/** What the person is told besides what the model says. */
export const noteText = {
  gone: isGone,
  unchanged: () => t('这次没有改动文档。', 'Nothing was changed in the document.'),
  asBefore: () => t('文档和那之前一样。', 'The document is as it was before that.'),
  onlyAnswered: () =>
    t('这次只是回答，没有改动文档。', 'This is only an answer: the document wasn’t changed.'),
  unfinished: () =>
    t(
      '这次先做到这里，还没有全部做完。说“继续”就接着做。',
      'That is as far as this goes at once, and not everything is done. Say “go on” to continue.',
    ),
  outside: (n: number) =>
    t(
      `只改选中的文字，没有采用对其他内容的 ${n} 项改动。`,
      `Only the selected text. ${some(n, 'change')} to anything else ${n > 1 ? 'were' : 'was'} left out.`,
    ),
  impossible: () =>
    t(
      '模型给出的改动做不到。换个说法再试一次，或者换一个模型。',
      'The model’s changes can’t be made. Put it another way, or try another model.',
    ),
  leftOut: (n: number) =>
    t(
      `有 ${n} 项改动做不到，已略过。`,
      `${some(n, 'change')} couldn’t be made and ${n > 1 ? 'were' : 'was'} left out.`,
    ),
  claimed: () =>
    t(
      '模型说做好了，却没有给出改动。再试一次，或者换一个模型。',
      'The model says it is done, but gave no changes. Try again, or try another model.',
    ),
  same: () =>
    t('已经是这样，没有需要改的地方。', 'It is like that already: there was nothing to change.'),
  unknown: (figures: string[]) => {
    const [own, more] = [figures.slice(0, 5).join(comma()), figures.length - 5];
    return t(
      `请核对：${own}${more > 0 ? ` 等 ${figures.length} 个数字` : ''} 在文档、资料和对话里都找不到。`,
      `Please check: ${own}${more > 0 ? ` and ${more} more` : ''} ${figures.length > 1 ? 'are' : 'is'} nowhere in the document, the files or the conversation.`,
    );
  },
  lost: (figures: string[]) =>
    t(
      `改写后少了这些数字：${figures.slice(0, 5).join('、')}。`,
      `The new text no longer has ${figures.slice(0, 5).join(', ')}.`,
    ),
  remark: () =>
    t(
      '请看一下新内容：里面可能混进了说明文字。',
      'Please look at the new text: a remark about it may have got into it.',
    ),
};
/** A change that Word or the document didn't allow. */
export const notMade = (place: string, why: string, halfway = false): string =>
  (halfway
    ? t(`只改了一部分：${place}。${why}`, `Done only in part: ${place}. ${why}`)
    : t(`没有改成：${place}。${why}`, `Not done: ${place}. ${why}`)
  ).trim();
/** Why something couldn't be worked out once more, for the person. */
export const whyNot = (why: string): string =>
  /in the meantime/.test(why)
    ? t('你在这期间改过这里。', 'You changed it in the meantime.')
    : /operation before this one/.test(why)
      ? t('它需要没有勾选的改动。', 'It needs a change that you left out.')
      : isGone();
