import { createOfficeSession } from '../../offline/app/office-session.mjs';
import { createNativeBridge } from '../../src/offline/office';
import type { HostBridge } from '../../src/core/types';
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
  const bridge: HostBridge = createNativeBridge({
    host: 'excel',
    model: () => Promise.reject(new Error('Nobody asks a model here.')),
    cancel: () => undefined,
    office: async (action, data) => sent(await session.invoke(action, sent(data ?? {}))),
    app: () => Promise.resolve(undefined),
  });
  return { asked, bridge, access: bridge.workbook!, state };
}
