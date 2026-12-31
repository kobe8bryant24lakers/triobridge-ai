import { useId, useRef, useState, type FormEvent } from 'react';
import type { KeptEntry, SavedRequest } from '../core/kept';
import { MAX_INSTRUCTION_LENGTH } from '../core/tasks';
import { getUiLanguage, t } from '../i18n';
import type { Kept } from '../shell/useKept';
import { Button, IconButton } from '../ui/Button';
import { Dialog } from '../ui/Dialog';
import { focusIsLost } from '../ui/focus';
import { Pencil, Trash2 } from '../ui/icons';
import { MessageBar } from '../ui/MessageBar';
import { englishCount } from './presentation-runtime';
import './history.css';

/** From so many conversations on they can be searched. */
const MANY = 8;
const DAY = 24 * 60 * 60 * 1000;

/** The day of a conversation: today's by its time, others by their date. */
function dayOf(time: number): string {
  const [date, today] = [new Date(time), new Date()];
  const language = getUiLanguage();
  const isSame = (other: Date) => date.toDateString() === other.toDateString();
  if (isSame(today))
    return date.toLocaleTimeString(language, { hour: '2-digit', minute: '2-digit' });
  if (isSame(new Date(today.getTime() - DAY))) return t('昨天', 'Yesterday');
  const year = date.getFullYear() === today.getFullYear() ? undefined : 'numeric';
  return date.toLocaleDateString(language, { month: 'short', day: 'numeric', year });
}

function Conversation({
  entry,
  kept,
  busy,
  onOpen,
  onRemove,
}: {
  entry: KeptEntry;
  kept: Kept;
  busy: boolean;
  onOpen: () => void;
  onRemove: (button: HTMLElement) => void;
}) {
  const { id, name, here, used, count, title } = entry;
  const about = [
    kept.isOpen(id) && t('正在进行', 'Open now'),
    !here && (name || t('未保存的文件', 'A file that wasn’t saved')),
    dayOf(used),
    t(`${count} 次要求`, englishCount(count, 'request')),
  ].filter(Boolean);
  return (
    <li className="history-row">
      <button type="button" className="history-row__open" disabled={busy} onClick={onOpen}>
        <span className="history-row__title">{title}</span>
        <span className="history-row__about">{about.join(' · ')}</span>
      </button>
      <IconButton
        size="compact"
        label={t(`删除“${title}”`, `Delete “${title}”`)}
        icon={<Trash2 size={16} />}
        disabled={busy}
        onClick={(event) => onRemove(event.currentTarget)}
      />
    </li>
  );
}

/** A saved request with its name, and the fields to change both. */
function Request({
  request,
  kept,
  attempt,
}: {
  request: SavedRequest;
  kept: Kept;
  /** Does something with it, and says whether that went well. The page tells when it didn't. */
  attempt: (work: Promise<unknown>) => Promise<boolean>;
}) {
  const id = useId();
  const [draft, setDraft] = useState<{ name: string; words: string }>();
  const { name, words } = request;
  const change = (next: Partial<typeof draft>) => setDraft((own) => own && { ...own, ...next });
  const isWhole = draft && draft.name.trim() && draft.words.trim();
  async function save(event: FormEvent) {
    event.preventDefault();
    if (!draft || !isWhole) return;
    const changed = { id: request.id, name: draft.name.trim(), words: draft.words };
    // What was typed stays until it is saved.
    if (await attempt(kept.save(changed))) setDraft(undefined);
  }
  if (draft)
    return (
      <li>
        <form className="history-request__form" onSubmit={save}>
          <label htmlFor={`${id}-name`}>{t('名称', 'Name')}</label>
          <input
            id={`${id}-name`}
            type="text"
            maxLength={80}
            value={draft.name}
            autoFocus
            onChange={(event) => change({ name: event.target.value })}
          />
          <label htmlFor={`${id}-words`}>{t('要求', 'Request')}</label>
          <textarea
            id={`${id}-words`}
            rows={3}
            maxLength={MAX_INSTRUCTION_LENGTH}
            value={draft.words}
            aria-describedby={`${id}-help`}
            onChange={(event) => change({ words: event.target.value })}
          />
          <p id={`${id}-help`} className="field-help">
            {t(
              '写上“…”，它就会先放进输入框，等你补全后再发送。',
              'With “…” in it, it waits in the box for you to fill in before it is sent.',
            )}
          </p>
          <div className="button-row">
            <Button type="submit" variant="primary" size="compact" disabled={!isWhole}>
              {t('保存', 'Save')}
            </Button>
            <Button variant="subtle" size="compact" onClick={() => setDraft(undefined)}>
              {t('取消', 'Cancel')}
            </Button>
          </div>
        </form>
      </li>
    );
  return (
    <li className="history-row">
      <div className="history-row__open">
        <span className="history-row__title">{name}</span>
        {words.trim() !== name && <span className="history-row__about">{words}</span>}
      </div>
      <IconButton
        size="compact"
        label={t(`修改“${name}”`, `Change “${name}”`)}
        icon={<Pencil size={16} />}
        onClick={() => setDraft({ name, words })}
      />
      <IconButton
        size="compact"
        label={t(`删除“${name}”`, `Delete “${name}”`)}
        icon={<Trash2 size={16} />}
        onClick={() => void attempt(kept.forget(request.id))}
      />
    </li>
  );
}

/** The conversations of this app that are kept on this computer, and the requests saved from them. */
export function HistoryPage({
  kept,
  busy,
  onOpened,
}: {
  kept: Kept;
  busy: boolean;
  /** A conversation is in the pane again. */
  onOpened: () => void;
}) {
  const id = useId();
  const { on, conversations, requests } = kept.list;
  const [search, setSearch] = useState('');
  /** What is to be deleted, and the button that asked for it. */
  const [removing, setRemoving] = useState<{ what: KeptEntry | 'all'; button: HTMLElement }>();
  const [problem, setProblem] = useState<() => string>();
  const cancel = useRef<HTMLButtonElement>(null);
  const heading = useRef<HTMLHeadingElement>(null);
  const failed = () => t('没有完成，请重试。', 'That didn’t work. Try again.');
  const attempt = (work: Promise<unknown>) =>
    work.then(
      () => {
        setProblem(undefined);
        return true;
      },
      () => {
        setProblem(() => failed);
        return false;
      },
    );

  const wanted = search.trim().toLowerCase();
  const found = conversations.filter(({ title, name }) =>
    `${title}\n${name}`.toLowerCase().includes(wanted),
  );
  const groups = [
    { key: 'here', name: t('这个文件', 'This file'), entries: found.filter(({ here }) => here) },
    {
      key: 'others',
      name: t('其他文件', 'Other files'),
      entries: found.filter(({ here }) => !here),
    },
  ].filter(({ entries }) => entries.length > 0);

  async function open(entry: KeptEntry) {
    if (kept.isOpen(entry.id)) return onOpened();
    await attempt(
      kept.open(entry.id).then((isThere) => {
        if (isThere) onOpened();
      }),
    );
  }
  function remove() {
    if (!removing) return;
    const { what } = removing;
    setRemoving(undefined);
    void attempt(kept.remove(what === 'all' ? { all: true } : { id: what.id })).then(() =>
      // The button has gone with its row.
      requestAnimationFrame(() => {
        if (focusIsLost()) heading.current?.focus({ preventScroll: true });
      }),
    );
  }

  return (
    <section className="history-page" aria-labelledby="page-title-history">
      <h1 ref={heading} id="page-title-history" className="sr-only" tabIndex={-1}>
        {t('历史对话', 'Conversation history')}
      </h1>
      {problem && <MessageBar intent="error">{problem()}</MessageBar>}
      {(conversations.length >= MANY || search) && (
        <input
          type="search"
          className="history-search"
          aria-label={t('搜索对话', 'Search conversations')}
          placeholder={t('按要求或文件名搜索', 'Search by request or file')}
          value={search}
          onChange={(event) => setSearch(event.target.value)}
        />
      )}
      {groups.map(({ key, name, entries }) => (
        <section
          key={key}
          className="settings-section history-section"
          aria-labelledby={`${id}-${key}`}
        >
          <h2 id={`${id}-${key}`}>{name}</h2>
          <ul>
            {entries.map((entry) => (
              <Conversation
                key={entry.id}
                {...{ entry, kept, busy }}
                onOpen={() => void open(entry)}
                onRemove={(button) => setRemoving({ what: entry, button })}
              />
            ))}
          </ul>
        </section>
      ))}
      {!groups.length && (
        <p className="history-empty">
          {wanted
            ? t('没有找到。', 'Nothing found.')
            : on
              ? t(
                  '还没有对话。你和助手说过的话会出现在这里。',
                  'No conversations yet. What you and the assistant say will be here.',
                )
              : t('没有保留的对话。', 'No conversations are kept.')}
        </p>
      )}
      <section
        className="settings-section history-section"
        aria-labelledby={`${id}-requests`}
        hidden={!requests.length}
      >
        <h2 id={`${id}-requests`}>{t('常用要求', 'Saved requests')}</h2>
        <ul>
          {requests.map((request) => (
            <Request key={request.id} {...{ request, kept, attempt }} />
          ))}
        </ul>
      </section>
      <section className="settings-section" aria-labelledby={`${id}-keeping`}>
        <h2 id={`${id}-keeping`}>{t('保留对话', 'Keeping conversations')}</h2>
        <label className="checkbox-label">
          <input
            type="checkbox"
            checked={on}
            onChange={(event) => void attempt(kept.keep(event.target.checked))}
          />
          {t('在这台电脑上保留对话', 'Keep conversations on this computer')}
        </label>
        <p className="field-help">
          {t(
            '只有你的账户能打开。接着说时，最近几次的要求和回答会发给你的模型，此外不会发送。对话会引用文档里的文字，但不保存文档、附件和图片。90 天没有用过的会自动删除。',
            'Only your account can open them. When you go on with one, its latest requests and answers go to your model; nothing else is sent. They quote your files, but files, attachments and pictures aren’t kept. Those you haven’t used for 90 days go by themselves.',
          )}
        </p>
        {conversations.length > 0 && (
          <Button
            size="compact"
            disabled={busy}
            onClick={({ currentTarget }) => setRemoving({ what: 'all', button: currentTarget })}
          >
            {t('删除全部对话…', 'Delete all conversations…')}
          </Button>
        )}
      </section>
      {removing && (
        <Dialog
          title={
            removing.what === 'all'
              ? t('删除全部对话？', 'Delete all conversations?')
              : t('删除这个对话？', 'Delete this conversation?')
          }
          onCancel={() => setRemoving(undefined)}
          initialFocus={cancel}
          returnFocus={removing.button}
          footer={
            <>
              <Button ref={cancel} onClick={() => setRemoving(undefined)}>
                {t('保留', 'Keep')}
              </Button>
              <Button variant="primary" onClick={remove}>
                {t('删除', 'Delete')}
              </Button>
            </>
          }
        >
          <p>
            {removing.what === 'all'
              ? t(
                  'Word、Excel 和 PowerPoint 的对话都会从这台电脑上删除，无法恢复。文件和常用要求不受影响。',
                  'The conversations in Word, Excel and PowerPoint go from this computer and can’t be brought back. Your files and saved requests stay as they are.',
                )
              : t(
                  `“${removing.what.title}”会从这台电脑上删除，无法恢复。文件不受影响。`,
                  `“${removing.what.title}” goes from this computer and can’t be brought back. The file stays as it is.`,
                )}
          </p>
        </Dialog>
      )}
    </section>
  );
}
