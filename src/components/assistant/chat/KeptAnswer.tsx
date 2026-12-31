import { Component, type ComponentProps, type ReactNode } from 'react';
import type { Preview as BookPreview } from '../../../agent/book/preview';
import type { Preview as DocPreview } from '../../../agent/doc/preview';
import type { KeptAnswer as Answer, KeptLine } from '../../../core/kept';
import type { HostKind } from '../../../core/types';
import { t } from '../../../i18n';
import { WordTextPreview } from '../../WordTextPreview';
import { Changed as BookChange } from '../excel/BookAnswer';
import { KeptChange as DeckChange } from '../powerpoint/DeckAnswer';
import { Changed as DocChange } from '../word/DocAnswer';
import { ChatAnswer, type ChatActions, type ChatLine } from './ChatAnswer';

/** What another version kept in another way isn't shown, and nothing else suffers from it. */
class Quiet extends Component<{ children: ReactNode }, { broken: boolean }> {
  state = { broken: false };
  static getDerivedStateFromError = () => ({ broken: true });
  render() {
    return this.state.broken ? null : this.props.children;
  }
}

/** What was to be seen of a change, as the app of that answer shows it. */
function Change({ host, line: { text, more } }: { host: HostKind; line: KeptLine }) {
  return (
    <Quiet>
      {host === 'word' ? (
        <DocChange preview={more as DocPreview} />
      ) : host === 'excel' ? (
        <BookChange preview={more as BookPreview} name={text} />
      ) : (
        <DeckChange {...(more as ComponentProps<typeof DeckChange>)} />
      )}
    </Quiet>
  );
}

const nothing = () => {};
const NOTHING: ChatActions = {
  ...{ onLeave: nothing, onApply: nothing, onDiscard: nothing, onAlways: nothing },
};

/** An answer of an earlier conversation. It looks as it did, and nothing in it can be pressed. */
export function KeptAnswer({
  host,
  answer,
  stopped,
}: {
  host: HostKind;
  answer: Answer;
  /** It was stopped, or failed, before it was done. */
  stopped?: boolean;
}) {
  const { say, earlier, done, notes, proposed, ...rest } = answer;
  const lineOf = (line: KeptLine, i: number): ChatLine => ({
    ...{ ids: [String(i)], text: line.text },
    more: line.more !== undefined && <Change host={host} line={line} />,
  });
  return (
    <ChatAnswer
      {...NOTHING}
      {...rest}
      busy={false}
      say={say && <WordTextPreview text={say} className="chat-answer__say" />}
      earlier={
        earlier.length > 0 &&
        earlier.map((text, i) => (
          <WordTextPreview key={i} text={text} className="chat-answer__earlier" />
        ))
      }
      done={done.length ? [{ lines: done.map(lineOf) }] : []}
      proposed={proposed?.length ? proposed.map(lineOf) : undefined}
      notes={[...notes, ...(stopped ? [t('没有做完。', 'It wasn’t finished.')] : [])]}
      go=""
    />
  );
}
