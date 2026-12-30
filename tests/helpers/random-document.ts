// Documents and requests by chance, the same ones for the same number.
import type { Given, MemoryDocument } from '../../src/document/memory';

/** The same numbers every time. */
export function random(seed: number) {
  let state = seed * 7919 + 17;
  const next = () => (state = (state * 1103515245 + 12345) % 2147483648) / 2147483648;
  const upTo = (most: number) => Math.floor(next() * most);
  return { next, upTo, one: <T>(all: T[]): T => all[upTo(all.length)] };
}
export type Random = ReturnType<typeof random>;
const WORDS =
  'alpha beta gamma delta we open shops north south money rain plan 客户 预算 三月'.split(' ');
const sentence = ({ upTo, one }: Random, n: number) =>
  `${Array.from({ length: 2 + upTo(7) }, () => one(WORDS)).join(' ')} ${n}.`;

export function documentOf(own: Random): Given[] {
  const given: Given[] = [];
  const count = 4 + own.upTo(12);
  for (let i = 0; i < count; i++) {
    const text = sentence(own, i);
    const kind = own.upTo(10);
    if (kind < 2) given.push(`${'#'.repeat(1 + own.upTo(2))} ${text}`);
    else if (kind < 4) given.push(`${own.one(['- ', '1. '])}${text}`);
    else if (kind === 4 && !Array.isArray(given[given.length - 1]))
      given.push(
        Array.from({ length: 2 + own.upTo(3) }, (_, r) => ['x', 'y'].map((c) => `${c}${r}${i}`)),
      );
    else if (kind === 5) given.push('');
    else if (kind === 6) given.push({ text, look: { font: 'Arial', bold: own.upTo(2) === 1 } });
    else given.push(text);
  }
  return [...given, 'The end.'];
}
export function operationsOn(doc: MemoryDocument, own: Random): object[] {
  const { paragraphs, tables } = doc.info();
  const texts = paragraphs.flatMap(({ text, cell }, i) => (text && !cell ? [i + 1] : []));
  const headings = paragraphs.flatMap(({ level }, i) => (level ? [i + 1] : []));
  if (!texts.length) return [];
  const p = () => own.one(texts);
  const makers = [
    () => {
      const at = p();
      const words = paragraphs[at - 1].text.split(' ');
      return {
        op: 'edit',
        p: at,
        find: words.slice(0, 2).join(' '),
        with: `${own.one(WORDS)} new`,
        all: true,
      };
    },
    () => ({ op: 'rewrite', p: p(), text: sentence(own, 90 + own.upTo(9)) }),
    () => ({
      op: 'insert',
      after: p(),
      text: `# ${own.one(WORDS)}\n\n${sentence(own, 70)}\n\n- one\n- two`,
    }),
    () => ({ op: 'insert', before: p(), text: sentence(own, 60 + own.upTo(9)) }),
    () => ({ op: 'insert', after: p(), text: '| a | b |\n| --- | --- |\n| 1 | 2 |' }),
    () => ({ op: 'delete', p: p() }),
    () => ({ op: 'move', p: p(), after: p() }),
    () => ({ op: 'style', p: p(), style: own.one(['Heading 2', 'Quote', 'Normal']) }),
    () => ({ op: 'list', p: p(), kind: own.one(['bullets', 'numbers', 'none']) }),
    () => ({ op: 'format', p: p(), size: 9 + own.upTo(6), align: own.one(['center', 'right']) }),
    () => ({ op: 'replace', find: own.one(WORDS), with: 'omega' }),
    ...(headings.length
      ? [
          () => ({ op: 'delete', section: own.one(headings) }),
          () => ({ op: 'move', section: own.one(headings), before: p() }),
        ]
      : []),
    ...(tables.length
      ? [
          () => ({ op: 'rows', table: 1, after: 1, rows: [['new', 'row']] }),
          () => ({ op: 'rows', table: 1, delete: 2 }),
          () => ({ op: 'columns', table: 1, after: 1, name: 'z', values: ['1', '2'] }),
          () => ({ op: 'cells', table: 1, row: 1, column: 1, text: 'head' }),
          () => ({ op: 'delete', table: 1 }),
        ]
      : []),
  ];
  const all = Array.from(
    { length: 1 + own.upTo(5) },
    () => own.one(makers)() as { table?: number },
  );
  // Nobody changes a table and deletes it at once.
  return all.filter((one, i) => !one.table || all.findIndex(({ table }) => table) === i);
}
