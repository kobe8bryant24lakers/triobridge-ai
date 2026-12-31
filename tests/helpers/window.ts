import { createOfficeSession } from '../../offline/app/office-session.mjs';
import { createNativeBridge } from '../../src/offline/office';
import type { HostBridge, HostKind } from '../../src/core/types';
import type { MemoryDocument } from '../../src/document/memory';
import type { Step as DocumentStep } from '../../src/document/types';
import type { MemoryWorkbook } from '../../src/workbook/memory';
import type { Step } from '../../src/workbook/types';

const sent = <T>(value: T): T => JSON.parse(JSON.stringify(value));
interface Request {
  op: string;
  guard?: string;
  steps?: Step[];
}
/**
 * The separate window beside a workbook in memory: the page's own connection and the session behind
 * it, with the workbook in the place of the helper. What goes between them is text.
 */
export function windowOn(book: MemoryWorkbook, { name = 'Shop.xlsx' } = {}) {
  const asked: Request[] = [];
  const state = { name, open: [name] };
  const session = createOfficeSession('excel', '/nowhere', {
    run: async (_root: string, request: Request) => {
      asked.push(sent(request));
      const { op, guard, steps = [] } = request;
      if (op === 'workbook') {
        const { id: _, ...info } = book.info();
        return sent({ guard: state.name, open: state.open, info });
      }
      if (op !== 'workbookRun') throw new Error(`The helper doesn’t know ${op}.`);
      if (guard !== state.name)
        throw new Error('当前是另一个工作簿，没有改动。请回到原来的工作簿再试。');
      const { replies, failed = null } = await book.run(sent(steps), 'book');
      return sent({ replies, failed });
    },
  });
  const bridge = pageOf('excel', session);
  return { asked, bridge, access: bridge.workbook!, state };
}
const pageOf = (host: HostKind, session: ReturnType<typeof createOfficeSession>): HostBridge =>
  createNativeBridge({
    host,
    model: () => Promise.reject(new Error('Nobody asks a model here.')),
    cancel: () => undefined,
    office: async (action, data) => sent(await session.invoke(action, sent(data ?? {}))),
    app: () => Promise.resolve(undefined),
    kept: () => Promise.resolve(undefined),
  });

/** The same for Word: a document in memory in the place of the helper, which reads it in parts. */
export function windowOnDocument(doc: MemoryDocument, { atOnce = 40 } = {}) {
  const guard = ['Lease.docx', 'Disk:Lease.docx'];
  const session = createOfficeSession('word', '/nowhere', {
    run: async (
      _root: string,
      request: { op: string; from?: number; steps?: DocumentStep[]; track?: boolean },
    ) => {
      const { op, from = 0, steps = [], track = false } = request;
      if (op === 'document') {
        const { id: _, paragraphs, ...info } = doc.info();
        const some = paragraphs.slice(from, from + atOnce);
        const next = from + some.length < paragraphs.length ? from + some.length : null;
        return sent({ guard, open: [guard], info: { ...info, paragraphs: some }, next });
      }
      if (op !== 'documentRun') throw new Error(`The helper doesn’t know ${op}.`);
      const { replies, failed = null } = await doc.run(
        sent(steps.slice(0, atOnce)),
        doc.info().id,
        track,
      );
      return sent({ replies, failed });
    },
  });
  const bridge = pageOf('word', session);
  return { bridge, access: bridge.document! };
}
