/** Styles that every Word has, whatever its language calls them. */
export const STYLE_KEYS = [
  ...(['normal', 'title', 'subtitle', 'quote', 'caption', 'list bullet', 'list number'] as const),
  ...(['heading 1', 'heading 2', 'heading 3', 'heading 4', 'heading 5'] as const),
  ...(['heading 6', 'heading 7', 'heading 8', 'heading 9'] as const),
];
export type StyleKey = (typeof STYLE_KEYS)[number];
/** A style of Word's own, or one of the document's by its name. */
export type StyleName = { key: StyleKey } | { name: string };

/**
 * How words and the paragraph they are in look. Of a paragraph that is read, what isn't said
 * differs within it.
 */
export interface Look {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  /** #RRGGBB. Black is also what Word calls automatic. */
  color?: string;
  highlight?: Highlight;
  /** In points. */
  size?: number;
  font?: string;
  align?: 'left' | 'center' | 'right' | 'justify';
  /** The room above and below, in points. */
  before?: number;
  after?: number;
  /** The height of its lines: 1, 1.5, 2. */
  line?: number;
  /** How far it is moved in, and its first line once more, in points. */
  left?: number;
  first?: number;
}
export type LookKey = keyof Look;
/** What only a whole paragraph can have. */
export const PARAGRAPH_LOOKS = ['align', 'before', 'after', 'line', 'left', 'first'] as const;
export const HIGHLIGHTS = [
  ...(['none', 'yellow', 'green', 'turquoise', 'pink', 'blue', 'red', 'gray'] as const),
];
export type Highlight = (typeof HIGHLIGHTS)[number];

/** A line of a list: how deep it is from 0, and what stands before it. */
export interface Item {
  depth: number;
  ordered: boolean;
  sign: string;
}
export interface Paragraph {
  /** Its words as they read now, without what a tracked change takes out. */
  text: string;
  /** The name of its style, as Word shows it. */
  style: string;
  /** What that is, unless it is a style of the document's own. */
  key?: StyleKey | 'contents';
  /** 1 to 9 where it is a heading, by a style of the document's own as well. */
  level?: number;
  item?: Item;
  /** The cell of a table it is in, each number from 1. */
  cell?: { table: number; row: number; column: number };
  look: Look;
  /** Some of its words are tracked changes. */
  tracked?: boolean;
}
export interface TableInfo {
  rows: number;
  columns: number;
  /** Its first row is a heading. */
  header?: boolean;
}
export interface CommentInfo {
  id: string;
  /** The paragraph it is in, and the words it is on. */
  at: number;
  on: string;
  text: string;
  author: string;
  resolved?: boolean;
  replies: { author: string; text: string }[];
}
/** A place in the text: a paragraph, counted from 1, and how many characters into it. */
export interface Spot {
  at: number;
  offset: number;
}
export interface DocumentInfo {
  /** Tells the document apart from others that are open. */
  id: string;
  name: string;
  /** The main text. One whose words are all deleted by a tracked change isn't there any more. */
  paragraphs: Paragraph[];
  tables: TableInfo[];
  comments: CommentInfo[];
  /** What is selected, or where the cursor is: nothing where that isn't in the main text. */
  selected?: { from: Spot; to: Spot };
  /** Word tracks changes by itself. */
  tracking: boolean;
  /** How many tracked changes there are. */
  tracked: number;
  /** It can't be changed. */
  locked?: boolean;
  /** Comments can be written and taken out, but neither answered nor closed. */
  plainComments?: boolean;
  /** What there is besides the main text, which isn't read. */
  besides?: { headers?: boolean; notes?: number; pictures?: number; boxes?: number };
}

/** Words that take the place of others in a paragraph; from = to only adds. */
export interface Edit {
  from: number;
  to: number;
  text: string;
}
/** Words that look alike. */
export interface Part {
  text: string;
  look?: Look;
  link?: string;
}
export interface NewParagraph {
  parts: Part[];
  style: StyleName;
  item?: { depth: number; ordered: boolean };
  /** What its style doesn't give it. */
  look?: Look;
}
export type Side = 'before' | 'after';
/** Something somebody changed while Word tracked it. */
export interface TrackedChange {
  kind: 'added' | 'deleted' | 'looks';
  text: string;
  author?: string;
}

/**
 * What a connection to Word can do, one step at a time. Paragraphs, tables and rows are counted
 * from 1, as they are when the step comes. `was` is what a paragraph has to read then: where it
 * doesn't, the step isn't done.
 */
export type Step =
  | { do: 'words'; at: number; was: string; edits: Edit[] }
  /** Before or after a paragraph; where that is in a table, before or after the table. */
  | { do: 'add'; at: number; side: Side; was: string; paragraphs: NewParagraph[] }
  /** Paragraphs that follow each other, none of them in a table. */
  | { do: 'remove'; at: number; was: string[] }
  | { do: 'move'; at: number; was: string[]; to: number; side: Side; beside: string }
  /** The look of a paragraph, or of some of its words. No item takes it out of its list. */
  | {
      do: 'dress';
      at: number;
      was: string;
      style?: StyleName;
      item?: { depth: number; ordered: boolean; first?: boolean } | null;
      look?: Look;
      part?: { from: number; to: number };
    }
  /** The first row is its heading. */
  | { do: 'addTable'; at: number; side: Side; was: string; rows: string[][] }
  | { do: 'removeTable'; table: number }
  | { do: 'addRows'; table: number; at: number; side: Side; rows: string[][] }
  | { do: 'removeRows'; table: number; at: number; count: number }
  | { do: 'addColumn'; table: number; at: number; side: Side; cells: string[] }
  | { do: 'removeColumn'; table: number; at: number }
  | {
      do: 'comment';
      at: number;
      was: string;
      part?: { from: number; to: number };
      text: string;
    }
  | { do: 'uncomment'; id: string }
  | { do: 'reply'; id: string; text: string }
  | { do: 'resolve'; id: string; on: boolean }
  /**
   * Says which tracked changes there are in some paragraphs, or, with a count of 0, in what is
   * deleted right before one.
   */
  | { do: 'tracked'; at: number; count: number }
  /** Accepts or rejects them, but for those to be kept: as many of each kind and text as given. */
  | {
      do: 'settle';
      at: number;
      count: number;
      how: 'accept' | 'reject';
      keep?: TrackedChange[];
    }
  | { do: 'select'; at: number; to: number };
export type StepKind = Step['do'];

/** What a step answers; most say nothing. */
export interface Reply {
  /** The comment that was added. */
  id?: string;
  tracked?: TrackedChange[];
}
export interface DocumentAccess {
  overview(): Promise<DocumentInfo>;
  /**
   * Carries out steps, one after the other, in the document with this id, as tracked changes or
   * not. When one can't be carried out, those before it are done, and `failed` says why it stopped.
   */
  run(
    steps: Step[],
    document: string,
    track: boolean,
  ): Promise<{ replies: Reply[]; failed?: string }>;
}
