import { paragraphsNamed } from '../../../agent/doc/map';
import type { Made, Marked, Preview } from '../../../agent/doc/preview';
import type { Stretch } from '../../../agent/doc/read';
import { docShown } from '../../../agent/doc/shown';
import type { TurnState } from '../../../agent/doc/turn';
import type { ShownLine } from '../../../agent/shared/shown';
import { t } from '../../../i18n';
import { ChatAnswer, type ChatActions, type ChatLine, type ChatRunning } from '../chat/ChatAnswer';
import { PlacedText } from '../chat/PlacedText';

/** A paragraph with what goes struck through, and what comes underlined, as Word marks it. */
function MarkedText({ parts }: { parts: Marked[] }) {
  return (
    <p className="chat-answer__marked">
      {parts.map(({ text, how }, i) =>
        how === 'gone' ? (
          <del key={i}>{text}</del>
        ) : how === 'new' ? (
          <ins key={i}>{text}</ins>
        ) : (
          <span key={i}>{text}</span>
        ),
      )}
    </p>
  );
}
/** New paragraphs and tables, as they will look. Their headings aren't those of this page. */
function NewText({ made }: { made: Made[] }) {
  const counts: number[] = [];
  return made.map((one, i) => {
    if ('rows' in one) {
      const [head = [], ...rows] = one.rows;
      return (
        <div key={i} className="chat-answer__sheet">
          <table aria-label={t('新表格', 'New table')}>
            <thead>
              <tr>
                {head.map((cell, c) => (
                  <th key={c} scope="col">
                    {cell}
                  </th>
                ))}
              </tr>
            </thead>
            <tbody>
              {rows.map((row, r) => (
                <tr key={r}>
                  {row.map((cell, c) => (
                    <td key={c}>{cell}</td>
                  ))}
                </tr>
              ))}
            </tbody>
          </table>
          {one.more > 0 && <More count={one.more} what="row" />}
        </div>
      );
    }
    const { level, item, quote, parts } = one;
    let sign = '';
    if (item) {
      counts.length = Math.min(counts.length, item.depth + 1);
      counts[item.depth] = (counts[item.depth] ?? 0) + 1;
      sign = item.ordered ? `${counts[item.depth]}. ` : '• ';
    } else counts.length = 0;
    return (
      <p
        key={i}
        className="chat-answer__new"
        data-level={level}
        data-quote={quote ? '' : undefined}
        style={item && { paddingInlineStart: `${item.depth * 16}px` }}
      >
        {sign}
        {parts.map(({ text, bold, italic, strike }, p) => {
          const words = italic ? <em>{text}</em> : strike ? <s>{text}</s> : text;
          return bold ? <strong key={p}>{words}</strong> : <span key={p}>{words}</span>;
        })}
      </p>
    );
  });
}
function More({ count, what }: { count: number; what: 'row' | 'paragraph' }) {
  return (
    <p className="field-help">
      {what === 'row'
        ? t(`还有 ${count} 行`, `and ${count} more row${count > 1 ? 's' : ''}`)
        : t(`还有 ${count} 段`, `and ${count} more paragraph${count > 1 ? 's' : ''}`)}
    </p>
  );
}
/** So many characters are read at a glance. */
const SHORT = 260;
/** What is to be seen of a change. Of one that is done, it is there on request. */
export function Changed({ preview, proposed = false }: { preview: Preview; proposed?: boolean }) {
  const { marked = [], made = [], more } = preview;
  const length = marked.flat().reduce((sum, { text }) => sum + text.length, 0);
  const all = (
    <>
      {marked.map((parts, i) => (
        <MarkedText key={i} parts={parts} />
      ))}
      <NewText made={made} />
      {more > 0 && <More count={more} what="paragraph" />}
    </>
  );
  if (proposed && !made.length && length <= SHORT)
    return <div className="chat-answer__change">{all}</div>;
  return (
    <details className="chat-answer__values" open={proposed || undefined}>
      <summary>{t('查看改动', 'Show changes')}</summary>
      <div className="chat-answer__change">{all}</div>
    </details>
  );
}

export interface DocAnswerProps extends ChatActions, ChatRunning {
  state: TurnState;
  /** Shows paragraphs that some of its words name. */
  onGoTo: (place: Stretch, text: string) => void;
  /** Shows where a change was made, in which round. */
  onGoToChange: (id: string, round: number) => void;
}

/** An answer about the document. */
export function DocAnswer({ state, onGoTo, onGoToChange, ...rest }: DocAnswerProps) {
  const { say, earlier, done, proposal, ...shown } = docShown(state);
  const lineOf = (line: ShownLine<Preview, true>, round?: number): ChatLine => {
    const { ids, text, more, place } = line;
    return {
      ...{ ids, text },
      ...(place && round !== undefined && { onGo: () => onGoToChange(ids[0], round) }),
      more: more && <Changed preview={more} proposed={round === undefined} />,
    };
  };
  const words = (text: string, className: string, key?: number) => (
    <PlacedText
      key={key}
      {...{ text, className }}
      title={t('在文档中显示这一段', 'Show this paragraph in Word')}
      placesIn={paragraphsNamed}
      onGoTo={(place) => onGoTo(place, text)}
    />
  );
  return (
    <ChatAnswer
      {...rest}
      {...shown}
      earlier={
        earlier.length > 0 && earlier.map((text, i) => words(text, 'chat-answer__earlier', i))
      }
      say={say && words(say, 'chat-answer__say')}
      done={done.map((lines, round) => ({ lines: lines.map((line) => lineOf(line, round)) }))}
      proposal={proposal && { ...proposal, lines: proposal.lines.map((line) => lineOf(line)) }}
      go={t('在文档中显示', 'Show in Word')}
    />
  );
}
