// New text as a model writes it, in Markdown, as paragraphs and tables of a document. Nothing of
// a page comes along: no markup, no pictures, and only links to web addresses.
import MarkdownIt from 'markdown-it/browser';
import type { Look, Part } from './types';

// “[start]:[end]” is a blank to be filled in, and defines no link.
const markdown = new MarkdownIt({ html: false, linkify: false, typographer: false }).disable(
  'reference',
);
type Token = ReturnType<typeof markdown.parse>[number];

export type Role = 'heading' | 'body' | 'quote' | 'item';
export type Block =
  | {
      kind: 'paragraph';
      role: Role;
      /** 1 to 6 for a heading. */
      level?: number;
      item?: { depth: number; ordered: boolean };
      parts: Part[];
    }
  /** Its first row is the heading. */
  | { kind: 'table'; rows: string[][] };

function webAddress(value: unknown): string | undefined {
  if (typeof value !== 'string' || !/^https?:\/\//i.test(value)) return undefined;
  try {
    const { href, username, password } = new URL(value);
    return username || password ? undefined : href;
  } catch {
    return undefined;
  }
}

const isSame = (one: Part, other: Part) =>
  one.link === other.link && JSON.stringify(one.look) === JSON.stringify(other.look);
/** The words of a line, line by line where it has breaks. */
function lines(tokens: Token[]): Part[][] {
  const all: Part[][] = [[]];
  const on = { bold: 0, italic: 0, strike: 0 };
  let link: string | undefined;
  const add = (text: string) => {
    if (!text) return;
    const look: Look = {
      ...(on.bold > 0 && { bold: true }),
      ...(on.italic > 0 && { italic: true }),
      ...(on.strike > 0 && { strike: true }),
    };
    const part: Part = {
      text,
      ...(Object.keys(look).length > 0 && { look }),
      ...(link && { link }),
    };
    const line = all[all.length - 1];
    const last = line[line.length - 1];
    if (last && isSame(last, part)) last.text += text;
    else line.push(part);
  };
  for (const token of tokens) {
    const { type, content, nesting, children } = token;
    if (type.startsWith('strong_')) on.bold += nesting;
    else if (type.startsWith('em_')) on.italic += nesting;
    else if (type.startsWith('s_')) on.strike += nesting;
    else if (type === 'link_open') link = webAddress(token.attrGet('href'));
    else if (type === 'link_close') link = undefined;
    else if (type === 'softbreak' || type === 'hardbreak') all.push([]);
    else if (type === 'image') add(children?.map((one) => one.content).join('') || content);
    else add(content);
  }
  return all;
}
const textOf = (parts: Part[]) => parts.map(({ text }) => text).join('');
/** The lines of a paragraph as one. */
const joined = (all: Part[][]): Part[] =>
  all.reduce((one, line) => [
    ...one,
    ...(one.length && line.length ? [{ text: ' ' }] : []),
    ...line,
  ]);
function trimmed(parts: Part[]): Part[] {
  const own = parts.map((part) => ({ ...part }));
  if (own.length) {
    own[0].text = own[0].text.trimStart();
    own[own.length - 1].text = own[own.length - 1].text.trimEnd();
  }
  return own.filter(({ text }) => text);
}

/** The words of one paragraph: bold, italic and struck ones, and links. */
export const partsOf = (text: string): Part[] =>
  joined(lines(markdown.parseInline(text, {})[0]?.children ?? []));

/** Text that a model put into a fence as a whole. */
function unwrapped(text: string): string {
  const [first, ...others] = markdown.parse(text, {});
  const isAll = first?.type === 'fence' && !others.length;
  return isAll && /^(?:markdown|md)$/i.test(first.info.trim()) ? first.content : text;
}
/** A number that no list begins with: a year. */
const MOST_ITEMS = 100;

/** Paragraphs and tables. Every line is a paragraph of its own. */
export function blocksOf(text: string): Block[] {
  const blocks: Block[] = [];
  const lists: { ordered: boolean }[] = [];
  let quotes = 0;
  let level: number | undefined;
  /** What stands before the next paragraph: the sign of its item, or a number that is none. */
  let item: { depth: number; ordered: boolean } | undefined;
  let number = '';
  let rows: string[][] | undefined;
  const add = (parts: Part[], role: Role) => {
    const own = trimmed(parts);
    if (textOf(own).trim())
      blocks.push({
        ...{ kind: 'paragraph', role, parts: own },
        ...(role === 'heading' && { level }),
        ...(role === 'item' && { item }),
      } as Block);
  };
  for (const token of markdown.parse(unwrapped(text), {})) {
    const { type, content, children } = token;
    if (type === 'heading_open') level = Number(token.tag.slice(1));
    else if (type === 'heading_close') level = undefined;
    else if (type === 'bullet_list_open' || type === 'ordered_list_open')
      lists.push({ ordered: type === 'ordered_list_open' });
    else if (type === 'bullet_list_close' || type === 'ordered_list_close') lists.pop();
    else if (type === 'blockquote_open') quotes++;
    else if (type === 'blockquote_close') quotes--;
    else if (type === 'list_item_open') {
      const { ordered } = lists[lists.length - 1];
      const isList = !ordered || Number(token.info) < MOST_ITEMS;
      item = isList ? { depth: lists.length - 1, ordered } : undefined;
      number = isList ? '' : `${token.info}${token.markup} `;
    } else if (type === 'table_open') rows = [];
    else if (type === 'tr_open') rows!.push([]);
    else if (type === 'table_close') {
      const width = rows![0].length;
      blocks.push({
        kind: 'table',
        rows: rows!.map((row) => Array.from({ length: width }, (_, i) => row[i] ?? '')),
      });
      rows = undefined;
    } else if (type === 'fence' || type === 'code_block')
      for (const line of content.split('\n')) add([{ text: line }], 'body');
    else if (type === 'inline') {
      const all = lines(children ?? []);
      if (rows) rows[rows.length - 1].push(textOf(joined(all)).trim());
      // A heading is bold by itself.
      else if (level) add([{ text: textOf(joined(all)) }], 'heading');
      else if (item) add(joined(all), 'item');
      else
        all.forEach((line, i) =>
          add(i || !number ? line : [{ text: number }, ...line], quotes ? 'quote' : 'body'),
        );
      // What follows in the same item has no sign.
      item = undefined;
      number = '';
    }
  }
  return blocks;
}
