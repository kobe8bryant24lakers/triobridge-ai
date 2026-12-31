export type HostKind = 'word' | 'excel' | 'powerpoint';
export type OutputKind = 'text' | 'formula' | 'outline' | 'document' | 'table';
export type WriteKind = 'replace' | 'insert' | 'formula' | 'slides' | 'document' | 'table';

export type ModelApiFormat = 'openai' | 'anthropic';
export type CompletionPurpose = 'presentation-deck' | 'presentation-pro';

export interface ModelProfile {
  id: string;
  name: string;
  baseUrl: string;
  /** Profiles created before format selection use OpenAI Chat Completions. */
  apiFormat?: ModelApiFormat;
  model: string;
  apiKey: string;
  timeoutSeconds: number;
  rememberKey: boolean;
}

export type ProfileDetails = Pick<
  ModelProfile,
  'id' | 'name' | 'baseUrl' | 'apiFormat' | 'model' | 'timeoutSeconds'
>;

/** Saved shared credentials never enter the browser's profile state. */
export interface SharedModelProfile extends ProfileDetails {
  kind: 'shared';
  hasKey: boolean;
  revision: number;
}

export type RuntimeModelProfile = ModelProfile | SharedModelProfile;

export interface TaskSpec {
  id: string;
  /** Its one name: in the starters, the action menu, the message and 换成…. */
  label: string;
  /** The name the model is sent, where it differs: part of the tuned prompt, so it stays. */
  promptName?: string;
  /** A few words on what it does, beside its starter. */
  description: string;
  instruction: string;
  needsSource: boolean;
  needsInstruction?: boolean;
  output: OutputKind;
}

export interface SelectionSnapshot {
  text: string;
  label: string;
  warning?: string;
  /** A snapshot owns its tracked Office range until it is disposed. */
  replace?: (text: string) => Promise<void>;
  dispose?: () => Promise<void>;
}

/** One way to make a write, offered in the confirmation dialog. */
export interface WriteChoice {
  id: string;
  label: string;
  detail?: string;
  warning?: string;
}
export interface WritePlan {
  label: string;
  before: string;
  warning?: string;
  /** Ways to make the write; the first is the default, and its id reaches `commit`. */
  choices?: WriteChoice[];
  /** A formula write: the target cell already holds a value or formula that it replaces. */
  overwrites?: boolean;
  /** Resolves with a warning to show, or `done` saying what was written where, such as the
      range a formula filled, in the interface language. */
  commit: (
    text: string,
    choice?: string,
  ) => Promise<{ warning?: string; done?: () => string } | void>;
  dispose?: () => Promise<void>;
}

/** The cell a formula is generated for, and the table around it that the model reads. */
export interface FormulaTarget {
  /** The cell, e.g. "Sheet1!E2": the one selected when the formula was generated. */
  address: string;
  /** Excel's worksheet ID, so the write finds the cell even after the selection moves. */
  worksheetId: string;
  /** JSON: { target, sheet, table, rows, columns, values, displayValues }. */
  context: string;
  /** "Sheet1!E2 · 表格 A1:D13", shown with the result. */
  label: string;
}

/** A file in Office: its name, and where it is, however that app writes it. */
export interface OpenFile {
  name: string;
  place?: string;
}
export interface HostBridge {
  presentation?: import('../presentation/types').PresentationAccess;
  /** The whole workbook, where this connection to Excel can read and change it. */
  workbook?: import('../workbook/types').WorkbookAccess;
  /** The whole document, where this connection to Word can read and change it. */
  document?: import('../document/types').DocumentAccess;
  host: HostKind;
  mode: 'office' | 'demo';
  /** Which file the conversation is about: the one read last, or the one in front. */
  file?: () => Promise<OpenFile | undefined>;
  /** Where conversations are kept, if they can be. */
  kept?: import('./kept').KeptClient;
  /** Excel: captures the selected cell as a formula's target, with the table around it. */
  formulaTarget?: () => Promise<FormulaTarget>;
  capabilities: {
    read: boolean;
    replace: boolean;
    insert: boolean;
    formula: boolean;
    slides: boolean;
    document?: boolean;
    table?: boolean;
  };
  readSelection: () => Promise<SelectionSnapshot>;
  prepareWrite: (
    kind: WriteKind,
    source?: SelectionSnapshot,
    output?: string,
    /** A formula's captured target; the write goes there instead of the current selection. */
    target?: FormulaTarget,
  ) => Promise<WritePlan>;
  dispose?: () => void;
}

export interface SlideContent {
  title: string;
  bullets: string[];
}
export interface ReportSection {
  heading: string;
  paragraphs: string[];
  bullets: string[];
  table?: { headers: string[]; rows: string[][] };
  /** Names of the files the section draws on, cited under it and in the references. */
  sources?: string[];
}
export interface ReportContent {
  title: string;
  sections: ReportSection[];
}
export type TableCell = string | number | boolean | null | { formula: string };
export type ColumnFormat = 'general' | 'text' | 'integer' | 'number' | 'percent';
/** A column's total in the table's totals row. */
export type TableTotal = 'sum' | 'average' | 'count';
export interface TableContent {
  name: string;
  headers: string[];
  rows: TableCell[][];
  formats: ColumnFormat[];
  /** One per column; absent when no column has a total. */
  totals?: (TableTotal | null)[];
  /** One per column: the values a dropdown offers; absent when no column has one. */
  options?: (string[] | null)[];
}
export interface ChatMessage {
  role: 'system' | 'user' | 'assistant';
  content: string | ChatContentPart[];
}
export type ChatContentPart =
  | { type: 'text'; text: string }
  | { type: 'image_url'; image_url: { url: string; detail: 'low' | 'high' | 'auto' } };

export interface TextChatMessage {
  role: 'system' | 'user';
  content: string;
}
