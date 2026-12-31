import type { NamedCells } from '../../../agent/book/map';
import type { Preview } from '../../../agent/book/preview';
import { bookShown } from '../../../agent/book/shown';
import type { TurnState } from '../../../agent/book/turn';
import type { ShownLine } from '../../../agent/shared/shown';
import { t } from '../../../i18n';
import type { Area } from '../../../workbook/refs';
import { ChatAnswer, type ChatActions, type ChatLine, type ChatRunning } from '../chat/ChatAnswer';
import { CellText } from './CellText';

/** What was in a cell, where only the eye can’t tell it from what is there now. */
function before({ was = '', now, text }: NonNullable<Preview['cells']>[number]): string {
  if (text) return t(`${was}（文字）`, `${was} (text)`);
  if (was.replace(/\s+/g, ' ').trim() !== now) return was;
  return was.replace(/^\s+|\s+$|\s{2,}/g, (spaces) => '␣'.repeat(spaces.length));
}
/** What is in the first cells of a change, before and after it. */
function Cells({ cells, count }: Preview) {
  const shown = cells ?? [];
  const more = count - shown.length;
  return (
    <details className="chat-answer__values">
      <summary>{t('查看改动', 'Show changes')}</summary>
      <dl className="chat-answer__cells">
        {shown.map(({ at, now, ...rest }) => (
          <div key={at}>
            <dt>{at}</dt>
            <dd>
              {rest.was && <del>{before({ at, now, ...rest })}</del>}
              {now ? <ins>{now}</ins> : <span>{t('（空）', '(empty)')}</span>}
            </dd>
          </div>
        ))}
      </dl>
      {more > 0 && (
        <p className="field-help">
          {t(`还有 ${more} 格`, `and ${more} more cell${more > 1 ? 's' : ''}`)}
        </p>
      )}
    </details>
  );
}
/** The first rows of something new. */
function Rows({ rows = [], count, name }: Preview & { name: string }) {
  const [head, ...body] = rows;
  if (!head) return null;
  const more = count - rows.length;
  return (
    <div className="chat-answer__sheet">
      <table aria-label={name}>
        <thead>
          <tr>
            {head.map((cell, i) => (
              <th key={i} scope="col">
                {cell}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {body.map((row, r) => (
            <tr key={r}>
              {row.map((cell, i) => (
                <td key={i}>{cell}</td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
      {more > 0 && (
        <p className="field-help">
          {t(`还有 ${more} 行`, `and ${more} more row${more > 1 ? 's' : ''}`)}
        </p>
      )}
    </div>
  );
}

/** What is to be seen of a change: the first rows of something new, or cells before and after. */
export function Changed({ preview, name }: { preview: Preview; name: string }) {
  if (preview.rows) return <Rows {...preview} name={name} />;
  return preview.cells ? <Cells {...preview} /> : null;
}

export interface BookAnswerProps extends ChatActions, ChatRunning {
  state: TurnState;
  cellsIn: (words: string) => NamedCells[];
  onGoTo: (area: Area) => void;
}

/** An answer about the workbook. */
export function BookAnswer({ state, cellsIn, onGoTo, ...rest }: BookAnswerProps) {
  const { say, earlier, done, proposal, ...shown } = bookShown(state);
  const lineOf = ({ ids, text, more, place }: ShownLine<Preview, Area>): ChatLine => ({
    ...{ ids, text },
    ...(place && { onGo: () => onGoTo(place) }),
    more: more && <Changed preview={more} name={text} />,
  });
  const words = (text: string, className: string, key?: number) => (
    <CellText key={key} text={text} className={className} cellsIn={cellsIn} onGoTo={onGoTo} />
  );
  return (
    <ChatAnswer
      {...rest}
      {...shown}
      earlier={
        earlier.length > 0 && earlier.map((text, i) => words(text, 'chat-answer__earlier', i))
      }
      say={say && words(say, 'chat-answer__say')}
      done={done.map((lines) => ({ lines: lines.map(lineOf) }))}
      proposal={proposal && { ...proposal, lines: proposal.lines.map(lineOf) }}
      go={t('去看单元格', 'Go to cells')}
    />
  );
}
