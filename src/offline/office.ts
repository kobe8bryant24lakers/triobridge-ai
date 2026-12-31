import { uiMessage } from '../i18n-errors';
import { EMPTY_RANGE, NO_SELECTION } from '../office/bridge';
import type { HostBridge, OpenFile, SelectionSnapshot, WriteKind } from '../core/types';
import type { DocumentAccess, DocumentInfo, Reply as DocumentReply } from '../document/types';
import type { BookInfo, Reply, WorkbookAccess } from '../workbook/types';
import { keptBy } from '../core/kept';
import { parseFormula, parseOutline } from '../core/output';
import { parseReport, parseTable, tableMatrix, NUMBER_FORMATS } from '../core/structured-output';
import { inBreaksOf, nothingTaken, outcome, shapeOf } from '../presentation/apply-check';
import { forWindow } from '../presentation/package-background';
import { bytes64 } from '../presentation/package-xml';
import { FixedSlideError, validateEdit } from '../presentation/editing';
import type {
  LeftChange,
  PresentationInsertTarget,
  PresentationSnapshot,
  SlideDetails,
  SlideState,
} from '../presentation/types';
import type { NativeWorkbench } from './transport';

interface BoundSlides {
  token: string;
  documentId: string;
  snapshot: PresentationSnapshot;
}
/** What the helper left out, and the slides afterwards: with a token while they are still the ones
    selected, and only to look at otherwise. */
interface EditResult extends Partial<BoundSlides> {
  left?: LeftChange[];
  after?: PresentationSnapshot;
}
interface BoundPlace {
  token: string;
  documentId: string;
  target: PresentationInsertTarget;
}

interface Target {
  token: string;
  label: string;
  text: string;
  writable: boolean;
  warning?: string;
}

/** What the helpers say of a slide that Undo couldn't bring back as it is. */
export const FIXED_SLIDE = /没法原样恢复这一页/;

// How the helpers send an empty cell: macOS joins its value and formula as text ('', or the
// formula after "公式" when the value is missing), and Windows serializes Value2 and Formula as
// JSON (null and ""). Anything else is a cell a formula would overwrite.
const EMPTY_CELL = new Set(['', '\n公式\n', 'null\n公式\n""']);

/**
 * A selection with nothing in it. Excel cells arrive as their values, then "公式" and the
 * formulas when the two differ: a formula counts as content even when its value is empty.
 */
function emptySelection(excel: boolean, text: string): boolean {
  if (!excel) return !text.trim();
  const [values, formulas = ''] = text.split('\n公式\n');
  return !formulas.includes('=') && !values.replace(/null|""|[[\],\s]/g, '');
}
export function createNativeBridge(native: NativeWorkbench): HostBridge {
  const host = native.host;
  const word = host === 'word',
    excel = host === 'excel',
    ppt = host === 'powerpoint';
  // PowerPoint for Mac takes about a tenth of a second to say how one text looks.
  const slow = ppt && !navigator.platform.startsWith('Win');
  const slideTokens = new WeakMap<PresentationSnapshot, BoundSlides>();
  const insertTokens = new WeakMap<PresentationInsertTarget, BoundPlace>();
  async function call<T>(action: string, data?: unknown): Promise<T> {
    const result = await native.office(action, data);
    if (!result.ok) {
      const { message = '' } = result;
      if (FIXED_SLIDE.test(message)) throw new FixedSlideError(message);
      throw new Error(message || 'Office 未完成操作，请检查当前文档。');
    }
    return result.value as T;
  }
  async function release(token: string) {
    await call('release', { token });
  }
  // The window does one thing at a time, and a click on a cell can come while it works.
  let last: Promise<unknown> = Promise.resolve();
  function inTurn<T>(act: () => Promise<T>): Promise<T> {
    const next = last.then(act, act);
    last = next;
    return next;
  }
  const workbook: WorkbookAccess = {
    overview: () => inTurn(() => call<BookInfo>('workbook')),
    run: (steps, id) =>
      inTurn(() => call<{ replies: Reply[]; failed?: string }>('workbookRun', { id, steps })),
  };
  const document: DocumentAccess = {
    overview: () => inTurn(() => call<DocumentInfo>('document')),
    run: (steps, id, track) =>
      inTurn(() =>
        call<{ replies: DocumentReply[]; failed?: string }>('documentRun', { id, steps, track }),
      ),
  };
  function prepareValue(kind: WriteKind, text: string) {
    if (kind === 'document') return parseReport(text);
    if (kind === 'table') {
      const table = parseTable(text);
      return {
        name: table.name,
        matrix: tableMatrix(table),
        formats: table.formats.map((f) => NUMBER_FORMATS[f]),
      };
    }
    if (kind === 'formula') return parseFormula(text);
    if (kind === 'slides') return parseOutline(text);
    return text;
  }
  return {
    host,
    mode: 'office',
    file: async () => (await call<OpenFile | null>('file')) ?? undefined,
    kept: keptBy((action, data) => native.kept(action, data)),
    capabilities: {
      read: true,
      replace: word,
      insert: word,
      document: word,
      formula: excel,
      table: excel,
      slides: ppt,
    },
    async readSelection(): Promise<SelectionSnapshot> {
      const target = await call<Target>('selection');
      if (emptySelection(excel, target.text)) {
        await release(target.token).catch(() => {});
        throw new Error(excel ? EMPTY_RANGE : NO_SELECTION);
      }
      return {
        text: target.text,
        label: target.label,
        warning: target.warning,
        ...(target.writable && word
          ? {
              replace: async (text: string) => {
                await call('write', { token: target.token, value: text });
              },
            }
          : {}),
        dispose: () => release(target.token),
      };
    },
    async prepareWrite(kind, source, output) {
      if (kind === 'replace' && source?.replace)
        return {
          label: source.label,
          before: source.text,
          warning: '替换会改变选区内的文字和格式，请核对预览。',
          commit: source.replace,
        };
      prepareValue(kind, output || '');
      const target = await call<Target>('target', { kind });
      return {
        label: target.label,
        before: kind === 'table' || kind === 'slides' ? uiMessage(target.text) : target.text,
        warning: target.warning,
        ...(kind === 'formula' && { overwrites: !EMPTY_CELL.has(target.text) }),
        dispose: () => release(target.token),
        commit: async (text) => {
          await call('write', { token: target.token, value: prepareValue(kind, text) });
        },
      };
    },
    ...(excel && { workbook }),
    ...(word && { document }),
    presentation: ppt
      ? {
          capabilities: {
            read: true,
            selected: true,
            reorder: true,
            insert: true,
            create: true,
            thumbnail: false,
            backup: true,
            backgrounds: true,
            gradient: true,
          },
          async read(scope) {
            const result = await call<BoundSlides>('presentation', { scope });
            slideTokens.set(result.snapshot, result);
            return result.snapshot;
          },
          ...(slow && {
            async overview() {
              const { selected, ...bound } = await call<BoundSlides & { selected: string[] }>(
                'presentationOverview',
              );
              slideTokens.set(bound.snapshot, bound);
              return { snapshot: bound.snapshot, selected };
            },
            async complete(snapshot: PresentationSnapshot, ids: string[]) {
              const bound = slideTokens.get(snapshot);
              const { slides } = await call<{ slides: SlideState[] }>('presentationSlides', {
                token: bound?.token,
                ids,
              });
              const full = new Map(slides.map((slide) => [slide.id, slide]));
              const next = {
                ...snapshot,
                slides: snapshot.slides.map((slide) => full.get(slide.id) ?? slide),
              };
              if (bound) slideTokens.set(next, { ...bound, snapshot: next });
              return next;
            },
          }),
          details(snapshot, ids) {
            return call<SlideDetails>('presentationDetails', {
              token: slideTokens.get(snapshot)?.token,
              ids,
            });
          },
          async notes(snapshot, ids) {
            const found: Record<string, string> = {};
            for (let i = 0; i < ids.length; i += 5) {
              const { notes = {} } = await call<{ notes?: Record<string, string> }>(
                'presentationDetails',
                {
                  token: slideTokens.get(snapshot)?.token,
                  ids: ids.slice(i, i + 5),
                  notes: true,
                },
              );
              for (const [id, text] of Object.entries(notes))
                found[id] = text.replace(/\r\n?|\v/g, '\n').trim();
            }
            return found;
          },
          sameDocument(read, other) {
            const id = slideTokens.get(read)?.documentId;
            const bound = 'slides' in other ? slideTokens.get(other) : insertTokens.get(other);
            return read === other || (!!id && id === bound?.documentId);
          },
          async apply(snapshot, proposal) {
            const checked = validateEdit(proposal, snapshot);
            // Here PowerPoint's paragraphs end in \r.
            const changes = checked.changes.map((patch) =>
              patch.text === undefined
                ? patch
                : {
                    ...patch,
                    text: inBreaksOf(shapeOf(snapshot, patch)?.text ?? '', patch.text, '\r'),
                  },
            );
            const next = await call<EditResult | null>('edit', {
              token: slideTokens.get(snapshot)?.token,
              proposal: { ...checked, changes },
              refresh: true,
            });
            if (next?.snapshot) slideTokens.set(next.snapshot, next as BoundSlides);
            const left = [...(next?.left ?? [])];
            const after = next?.snapshot ?? next?.after;
            const out = new Set(left.map(({ slideId, shapeId }) => `${slideId}/${shapeId}`));
            const written = changes.filter((p) => !out.has(`${p.slideId}/${p.shapeId}`));
            const made = after && outcome(written, snapshot, after);
            if (made) left.push(...made.left);
            const asked =
              changes.length + (checked.actions?.length ?? 0) + (checked.slideOrder ? 1 : 0);
            if (asked && left.length === asked) throw nothingTaken();
            return { snapshot: next?.snapshot, left, differs: made?.differs ?? [] };
          },
          async prepareInsert(position) {
            const result = await call<BoundPlace>(
              'presentationTarget',
              position ? { position } : undefined,
            );
            insertTokens.set(result.target, result);
            return result.target;
          },
          async insert(file, count, target, afterSlideId) {
            // Here PowerPoint drops what the slides have behind them.
            const { base64, backgrounds } = forWindow(file);
            await call('append', {
              token: insertTokens.get(target)?.token,
              base64,
              count,
              backgrounds,
              ...(afterSlideId !== undefined && { afterSlideId }),
            });
          },
          async copy(id, after, read) {
            await call('duplicate', { documentId: slideTokens.get(read)?.documentId, id, after });
          },
          async write(boxes, read) {
            await call('writeTexts', {
              documentId: slideTokens.get(read)?.documentId,
              // Here PowerPoint's paragraphs end in \r.
              boxes: boxes.map(({ slideId, box }) => ({
                slideId,
                box: { ...box, text: box.text.replace(/\r?\n/g, '\r') },
              })),
            });
          },
          async erase(objects, read) {
            await call('eraseShapes', {
              documentId: slideTokens.get(read)?.documentId,
              objects,
            });
          },
          async remove(ids, read) {
            const { token } = await call<{ token: string }>('remove', {
              documentId: slideTokens.get(read)?.documentId,
              ids,
            });
            return async () =>
              (await call<{ ids: Record<string, string> }>('restore', { token })).ids;
          },
          async discard(ids, read) {
            const { documentId } = slideTokens.get(read) ?? {};
            await call('remove', { documentId, ids, keep: false });
          },
          async create(base64) {
            await call('create', { base64 });
          },
          async thumbnail() {
            throw Error('此入口无法预览页面缩略图。');
          },
          async backup() {
            return new Blob([bytes64(await call<string>('presentationCopy'))], {
              type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
            });
          },
        }
      : undefined,
  };
}
