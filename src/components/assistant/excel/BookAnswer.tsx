import type { NamedCells } from '../../../agent/book/map';
import type { Preview } from '../../../agent/book/preview';
import { whatStays, type Asks, type TurnState } from '../../../agent/book/turn';
import { changeLines, issueText, stepText, type ChangeLine } from '../../../agent/book/wording';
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

/** Why it asks before it changes anything, where it otherwise wouldn't. */
function whyAsked(asks: Asks): string {
  switch (asks.kind) {
    case 'question':
      return t(
        '你问的是问题，所以没有直接改。要改就点“应用”。',
        'You asked a question, so nothing was changed. Apply this if you want it.',
      );
    case 'gone':
      return t(
        '这样会删掉内容，而你没有这样要求，所以还没有改。确定要删就点“应用”。',
        'This would delete something you didn’t ask to delete, so nothing was changed yet. Apply it if you want that.',
      );
    case 'final':
      return t(
        `删除“${asks.names.join('”“')}”之后无法撤销，所以还没有删。确定要删就点“应用”。`,
        `Deleting ${asks.names.map((name) => `“${name}”`).join(', ')} can’t be undone, so nothing was deleted yet. Apply it if you are sure.`,
      );
    case 'values':
      return t(
        `这样会把 ${asks.count} 个公式换成固定数值，所以还没有改。确定要换就点“应用”。`,
        `This would replace ${asks.count} formula${asks.count > 1 ? 's' : ''} with plain values, so nothing was changed yet. Apply it if you want that.`,
      );
    case 'over':
      return t(
        `这样会盖住 ${asks.count} 格已有的内容，而你只是要添加，所以还没有改。确定要盖住就点“应用”。`,
        `This would write over ${asks.count} cell${asks.count > 1 ? 's' : ''} with something in ${asks.count > 1 ? 'them' : 'it'}, and you only asked to add something, so nothing was changed yet. Apply it if you want that.`,
      );
    case 'filled':
      return t(
        `这样会在 ${asks.count} 个空格里填上内容，而你没有这样要求，所以还没有改。确定要填就点“应用”。`,
        `This would fill ${asks.count} empty cell${asks.count > 1 ? 's' : ''}, and you didn’t ask for that, so nothing was changed yet. Apply it if you want that.`,
      );
    case 'other':
      return t(
        `这样会改写“${asks.column}”列里的 ${asks.count} 格，而你${asks.named ? `说的是“${asks.named}”` : '没有提到这一列'}，所以还没有改。确定要改就点“应用”。`,
        `This would write over ${asks.count} cell${asks.count > 1 ? 's' : ''} in “${asks.column}”, ${asks.named ? `and you spoke of “${asks.named}”` : 'which you didn’t speak of'}, so nothing was changed yet. Apply it if you want that.`,
      );
    case 'labels': {
      const { from, to, count, others } = asks;
      return t(
        `这样会把 ${count} 格“${from}”改成“${to}”${others ? `，另有 ${others} 种内容也会并到别的里` : ''}。它们看起来不是同一个意思，所以还没有改。确定要并就点“应用”。`,
        `This would turn ${count} cell${count > 1 ? 's' : ''} with “${from}” into “${to}”${others ? `, and ${others} other label${others > 1 ? 's' : ''} into another` : ''}. They don’t look like the same thing, so nothing was changed yet. Apply it if you want that.`,
      );
    }
    case 'unknown': {
      const some = asks.figures.slice(0, 5).join(t('、', ', '));
      const more = asks.figures.length - 5;
      return t(
        `要写入的 ${some}${more > 0 ? ` 等 ${asks.figures.length} 个数字` : ''} 在工作簿、资料和对话里都找不到，所以还没有改。核对后再点“应用”。`,
        `${some}${more > 0 ? ` and ${more} more` : ''} ${asks.figures.length > 1 ? 'are' : 'is'} in none of the cells, files and messages, so nothing was changed yet. Check before you apply it.`,
      );
    }
  }
}

export interface BookAnswerProps extends ChatActions, ChatRunning {
  state: TurnState;
  cellsIn: (words: string) => NamedCells[];
  onGoTo: (area: Area) => void;
}

/** An answer about the workbook. */
export function BookAnswer({ state, cellsIn, onGoTo, ...rest }: BookAnswerProps) {
  const { say, earlier, rounds, proposal, asks, issues, omitted, undone, discarded, steps } = state;
  const lineOf = ({ ids, text, at, preview }: ChangeLine, goes: boolean): ChatLine => ({
    ...{ ids, text },
    ...(goes && at && { onGo: () => onGoTo(at) }),
    more: preview?.rows ? (
      <Rows {...preview} name={text} />
    ) : (
      preview?.cells && <Cells {...preview} />
    ),
  });
  const words = (text: string, className: string, key?: number) => (
    <CellText key={key} text={text} className={className} cellsIn={cellsIn} onGoTo={onGoTo} />
  );
  return (
    <ChatAnswer
      {...rest}
      thoughts={steps.map((step) => ({
        text: stepText(step),
        ...(step.kind === 'thought' && { thought: step.text, seconds: step.seconds }),
      }))}
      earlier={
        earlier.length > 0 && earlier.map((text, i) => words(text, 'chat-answer__earlier', i))
      }
      say={say && words(say, 'chat-answer__say')}
      done={rounds.map(({ changes }) => ({
        lines: changeLines(changes).map((line) => lineOf(line, true)),
      }))}
      notes={[...omitted.map((note) => note()), ...issues.slice(0, 5).map(issueText)]}
      proposal={
        proposal && {
          lines: changeLines(proposal.changes).map((line) => lineOf(line, false)),
          left: proposal.left ?? [],
          why: asks && whyAsked(asks),
        }
      }
      discarded={discarded}
      undone={
        undone &&
        (undone.left || undone.stays.length || undone.lost
          ? `${t('已撤销。', 'Undone. ')}${whatStays(undone)}`
          : undone.replaced
            ? t('后面的要求换掉了这些内容。', 'A later request replaced this.')
            : t('已撤销，工作簿和之前一样。', 'Undone. The workbook is as it was.'))
      }
      go={t('去看单元格', 'Go to cells')}
    />
  );
}
