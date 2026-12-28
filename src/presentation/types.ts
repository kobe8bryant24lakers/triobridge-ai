import type { Arrangement } from './layout-optimization';
export type ChartKind = 'column' | 'bar' | 'line' | 'pie' | 'doughnut';
export interface ChartData {
  categories: string[];
  series: { name: string; values: (number | null)[] }[];
}
export type BackgroundFill =
  | { kind: 'master' }
  | { kind: 'solid'; color: string }
  | { kind: 'gradient'; from: string; to: string }
  | { kind: 'image'; imageId: string; transparency: number };
export type SlideBackground = BackgroundFill | { kind: 'other'; label: string };
export type PageEdit =
  | {
      kind: 'background';
      slideId: string;
      fill: BackgroundFill | { kind: 'reference'; sourceId: string };
    }
  | { kind: 'chart'; slideId: string; shapeId: string; data: ChartData }
  | {
      kind: 'insert';
      slideId: string;
      title: string;
      body: string;
      chart?: { kind: ChartKind; data: ChartData; unit: string };
    }
  | { kind: 'split'; slideId: string; shapeId: string; at: number; title: string };
export interface MaterialTable {
  id: string;
  name: string;
  headers: string[];
  rows: (string | number | boolean | null)[][];
}
export interface Material {
  id: string;
  name: string;
  kind: 'text' | 'document' | 'spreadsheet' | 'presentation' | 'pdf' | 'image';
  text: string;
  tables: MaterialTable[];
  image?: { data: string; modelData: string; width: number; height: number };
  warning?: string;
}
export interface MaterialIssue {
  name: string;
  message: string;
}
export interface MaterialContext {
  materials: Material[];
  includeImages: boolean;
}

export type SlideLayout =
  | 'cover'
  | 'bullets'
  | 'twoColumn'
  | 'metrics'
  | 'process'
  | 'chart'
  | 'image'
  | 'table'
  | 'closing'
  /** One key message or a quote: the title in large type, the subtitle as its source. */
  | 'statement'
  /** The deck's sections as numbered rows, from `bullets`. */
  | 'agenda'
  /** Opens a part of the deck: its number, the title and an optional subtitle. */
  | 'section'
  /** Two or three options as cards, from `columns`, one of them optionally `recommended`. */
  | 'comparison'
  /** Key figures as cards over a chart, with takeaways beside it. Only a redesign asks for it. */
  | 'dashboard';
export interface DeckSlide {
  arrangement?: Arrangement;
  background?: BackgroundFill;
  title: string;
  layout: SlideLayout;
  subtitle?: string;
  bullets?: string[];
  columns?: { heading: string; bullets: string[] }[];
  /** On a comparison slide, the 0-based index of the recommended option. */
  recommended?: number;
  metrics?: { label: string; value: string; detail: string }[];
  steps?: { title: string; detail: string }[];
  chart?: { type: ChartKind; tableId: string; category: number; series: number[]; unit?: string };
  imageId?: string;
  tableId?: string;
  notes: string;
  sources: string[];
}
export interface DeckContent {
  title: string;
  slides: DeckSlide[];
}
/** How a deck decorates its slides: today's look, accent-filled covers, or no bands. */
export type DeckStyle = 'classic' | 'bold' | 'minimal';
export interface PresentationTheme {
  /** Decoration of covers, section slides, title marks and cards; classic when absent. */
  style?: DeckStyle;
  headingFont?: string;
  secondary?: string;
  font: string;
  accent: string;
  ink: string;
  background: string;
  fill?: BackgroundFill;
  /** Chart colours after the accent and secondary colour (a template's accents 3–6). */
  palette?: string[];
  /** East Asian fonts for text that contains CJK characters (from a template). */
  fontEa?: string;
  headingFontEa?: string;
  /** Title text colour (a template's title style); otherwise titles follow the theme. */
  titleInk?: string;
  /**
   * The last line of slides that join a presentation: their neighbours' footer, or nothing.
   * Without it, slides say their sources, a reminder to check them, and their number.
   */
  footer?: string;
  /**
   * Where content goes when the deck is built inside a template, in fractions of the page: the
   * template's title and body area, and its title slide's title and subtitle with their text
   * colours (as the title slide shows them, e.g. white on a dark picture).
   */
  frame?: {
    content: { x: number; y: number; w: number; h: number };
    cover?: TemplatePlaceholders;
    /** The template's Section Header layout, for section slides. */
    section?: TemplatePlaceholders;
  };
}
/** A presentation's own colours as #RRGGBB: its accents in order, and its light and dark. */
export interface ThemeColors {
  accents: string[];
  light: string;
  dark: string;
}
/** A template layout's title and subtitle placeholders, in page fractions, and their colours. */
export interface TemplatePlaceholders {
  title: { x: number; y: number; w: number; h: number };
  subtitle?: { x: number; y: number; w: number; h: number };
  titleColor?: string;
  subtitleColor?: string;
}
export interface PageSize {
  width: number;
  height: number;
}
export interface ShapeState {
  id: string;
  name: string;
  type: string;
  /** Embedded image part in a local working copy, used only for previews. */
  picturePart?: string;
  left: number;
  top: number;
  width: number;
  height: number;
  text?: string;
  role?: 'title' | 'body' | 'footer';
  font?: { name: string | null; size: number | null; color: string | null; bold: boolean | null };
  alignment?: string | null;
  chart?: { kind: ChartKind; data: ChartData };
  /**
   * The colors it is filled and outlined with: #RRGGBB, 'none', or null for a gradient, a picture
   * or several colors. Absent when it can't have one, or PowerPoint can't say.
   */
  fill?: string | null;
  line?: string | null;
}
export interface SlideState {
  id: string;
  index: number;
  title: string;
  shapes: ShapeState[];
  background?: SlideBackground;
  effectiveBackground?: SlideBackground;
  masterBackground?: SlideBackground;
  backgroundStamp?: string;
  comments?: { id: string; text: string; shapeId?: string }[];
  /** Read quickly: its texts and places are there, not their fonts and colors. */
  brief?: boolean;
}
export interface PresentationSnapshot {
  scope: 'selected' | 'all';
  slides: SlideState[];
  slideIds: string[];
  selectedShapeIds: string[];
  /** Only the cursor, or a piece of its text, is selected in the one object that is. */
  typing?: boolean;
  size: PageSize | null;
  skipped: number;
}
/** What a read leaves out, for slides that are made again: their tables' cells, and the
    presentation's own colours. */
export interface SlideDetails {
  tables: { slideId: string; shapeId: string; rows: string[][] }[];
  colors?: ThemeColors;
}
export interface PresentationInsertTarget {
  slideIds: string[];
  size: PageSize | null;
  /** Bound to a single selected slide only when selection-based insertion was requested. */
  afterSlideId?: string;
}
export interface ShapePatch {
  slideId: string;
  shapeId: string;
  text?: string;
  fontName?: string;
  fontSize?: number;
  fontColor?: string;
  bold?: boolean;
  alignment?: 'Left' | 'Center' | 'Right';
  /** #RRGGBB or 'none'. */
  fillColor?: string;
  lineColor?: string;
  left?: number;
  top?: number;
  width?: number;
  height?: number;
}
export interface EditProposal {
  summary: string;
  changes: ShapePatch[];
  actions?: PageEdit[];
  /** A permutation of the scoped slide IDs. Unselected slide positions stay fixed. */
  slideOrder?: string[];
}
/** A change that wasn't made: to an object or, without one, to a slide's background. */
export interface LeftChange {
  slideId: string;
  shapeId?: string;
  /** It was changed or deleted since the slides were read, or PowerPoint refused. */
  why: 'changed' | 'deleted' | 'refused';
}
/** A value that came out differently from the one asked for, as PowerPoint set it. */
export interface DifferentValue {
  slideId: string;
  shapeId: string;
  key: string;
  now: unknown;
}
/** What became of a proposal. */
export interface AppliedEdit {
  /** The slides as they are now, when the next change can start from them. */
  snapshot?: PresentationSnapshot;
  left: LeftChange[];
  differs: DifferentValue[];
}
/** A text box that is put on a slide. */
export interface NewText {
  /** What it is called in PowerPoint, by which it is found again. */
  name: string;
  text: string;
  left: number;
  top: number;
  width: number;
  height: number;
  /** The font of the presentation, without one. */
  fontName?: string;
  fontSize: number;
  fontColor: string;
  bold?: boolean;
  alignment: 'Left' | 'Center' | 'Right';
}
export interface PresentationAccess {
  capabilities: {
    read: boolean;
    selected: boolean;
    reorder: boolean;
    insert: boolean;
    create: boolean;
    thumbnail: boolean;
    backup: boolean;
    backgrounds?: boolean;
    /** 'picture' preserves both colors in hosts without editable gradient stops. */
    gradient?: boolean | 'picture';
    pictureBackground?: boolean;
    structure?: boolean;
    charts?: boolean;
  };
  read: (scope: 'selected' | 'all') => Promise<PresentationSnapshot>;
  /**
   * The whole deck, quickly, for a PowerPoint that takes long to say how texts look: the
   * selected slides in full and the others briefly. What is selected comes with it.
   */
  overview?: () => Promise<{ snapshot: PresentationSnapshot; selected: string[] }>;
  /** A quick read with these slides in full. */
  complete?: (snapshot: PresentationSnapshot, slideIds: string[]) => Promise<PresentationSnapshot>;
  /** What the read of these slides left out, where this PowerPoint can say. */
  details?: (snapshot: PresentationSnapshot, slideIds: string[]) => Promise<SlideDetails>;
  /** The speaker notes of slides that have some, by ID. They stay on this computer. */
  notes?: (snapshot: PresentationSnapshot, slideIds: string[]) => Promise<Record<string, string>>;
  /** For a desktop workbench that can switch between open presentations: whether a read is of the
      same one as another read, or as a place to insert. */
  sameDocument?: (
    read: PresentationSnapshot,
    other: PresentationSnapshot | PresentationInsertTarget,
  ) => boolean;
  /** Makes the changes that can be made, and says which couldn't. It rejects when none could. */
  apply: (
    snapshot: PresentationSnapshot,
    proposal: EditProposal,
    images?: Record<string, string>,
  ) => Promise<AppliedEdit>;
  focus?: (slideId: string, shapeId?: string) => Promise<void>;
  prepareInsert: (position?: 'selected') => Promise<PresentationInsertTarget>;
  /** After a slide, at the end without one, or at the front with null. */
  insert: (
    base64: string,
    count: number,
    target: PresentationInsertTarget,
    afterSlideId?: string | null,
  ) => Promise<void>;
  /** Puts an exact copy of a slide after another one, or at the front with null. */
  copy?: (
    slideId: string,
    afterSlideId: string | null,
    read: PresentationSnapshot,
  ) => Promise<void>;
  /**
   * Takes slides out of the presentation `read` is of. What it returns puts them back where they
   * were, and says which IDs they have then.
   */
  remove?: (
    slideIds: string[],
    read: PresentationSnapshot,
  ) => Promise<() => Promise<Record<string, string>>>;
  /** Takes out slides that were made here, for good. */
  discard?: (slideIds: string[], read: PresentationSnapshot) => Promise<void>;
  /** Puts text boxes on slides, above everything else. */
  write?: (boxes: { slideId: string; box: NewText }[], read: PresentationSnapshot) => Promise<void>;
  /** Deletes objects for good. Each is named twice, so that it isn't another one that goes. */
  erase?: (
    objects: { slideId: string; shapeId: string; name: string }[],
    read: PresentationSnapshot,
  ) => Promise<void>;
  create: (base64: string) => Promise<void>;
  thumbnail: (id: string) => Promise<string>;
  backup: () => Promise<Blob>;
}
