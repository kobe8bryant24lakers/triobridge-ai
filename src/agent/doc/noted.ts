// Changes as the model reads them, in this request and in later ones.
import type { Round } from './apply';
import type { DocChange } from './desk';

const quoted = (text: string, most = 80) => {
  const own = text.replace(/\s+/g, ' ').trim();
  return `“${own.length > most ? `${own.slice(0, most)}…` : own}”`;
};
/** The first few of several texts. */
const some = (texts: string[], most = 2) => {
  const own = texts.filter((text) => text.trim());
  const more = own.length - most;
  return (
    own
      .slice(0, most)
      .map((text) => quoted(text, 50))
      .join(', ') + (more > 0 ? ` and ${more} more` : '')
  );
};
/** Where a change is, by the number its first paragraph had when it was worked out. */
const at = ({ place }: DocChange) => (place ? `¶${place.at}` : 'the document');

/** A change in a few words. */
export function noted(change: DocChange): string {
  switch (change.kind) {
    case 'words': {
      const { texts, term, what } = change;
      if (term) return `replaced “${term.from}” with “${term.to}”, ${term.count} times`;
      if (what === 'tidy') return `tidied ${texts.length} paragraphs`;
      if (what === 'renumber') return `numbered ${texts.length} headings in order`;
      if (what === 'cells')
        return `table ${change.table}: ${texts.map(({ was, now }) => `${quoted(was, 30)} is now ${quoted(now, 30)}`).join(', ')}`;
      return texts
        .map(({ was, now }) => `${at(change)}: now ${quoted(now, 200)} (was ${quoted(was, 200)})`)
        .join('; ');
    }
    case 'add': {
      const texts = change.made.map((one) =>
        'rows' in one
          ? `a table with ${one.rows.length} rows`
          : quoted(one.parts.map(({ text }) => text).join(''), 60),
      );
      return `added at ${at(change)}: ${texts.slice(0, 4).join(', ')}${texts.length > 4 ? ` and ${texts.length - 4} more` : ''}`;
    }
    case 'remove':
      return change.section
        ? `deleted the section “${change.section}”`
        : change.empty
          ? `deleted ${change.ids.length} empty paragraphs`
          : `deleted ${some(change.texts) || 'a table'}`;
    case 'move':
      return `moved ${change.section ? `the section “${change.section}”` : some(change.texts)} to ${at(change)}`;
    case 'dress': {
      const { style, list, look, like, words, every, ids } = change;
      const what = style
        ? `style ${'key' in style ? style.key : style.name}`
        : list
          ? list === 'none'
            ? 'no list'
            : `list with ${list}`
          : like
            ? `the look of ${like === 'most' ? 'most others' : 'another paragraph'}`
            : JSON.stringify(look);
      if (every) return `every ${every}: ${what}`;
      return `${words ? quoted(words, 40) : ids.length > 1 ? `${ids.length} paragraphs from ${at(change)}` : at(change)}: ${what}`;
    }
    case 'rows':
      return `table ${change.table}: ${[change.added.length && `${change.added.length} new rows`, change.removed.length && `${change.removed.length} rows deleted`].filter(Boolean).join(', ')}`;
    case 'columns':
      return `table ${change.table}: ${change.added === undefined ? `column “${change.removed}” deleted` : `new column “${change.added}”`}`;
    case 'comment':
      return `comment at ${at(change)}: ${quoted(change.text)}`;
    case 'reply':
      return `answered comment ${change.comment}: ${quoted(change.text)}`;
    case 'uncomment':
      return `${change.comments.length} comment${change.comments.length === 1 ? '' : 's'} deleted`;
    case 'resolve':
      return `closed the comments ${change.comments.join(', ')}`;
    case 'settle':
      return `${change.how === 'accept' ? 'accepted' : 'rejected'} ${change.count} tracked changes`;
    case 'undo':
      return `took back what the ${change.requests > 1 ? `${change.requests} requests` : 'request'} before changed`;
  }
}

/** Where the changes of a round are, with the numbers and the words that are there now. */
export function placesOf({ changes, after }: Round): string[] {
  const ids = [...new Set(changes.flatMap((one) => one.ids))];
  return ids.flatMap((id) => {
    const i = after.ids.indexOf(id);
    const text = after.info.paragraphs[i]?.text.trim();
    return text ? [`¶${i + 1} ${quoted(text, 60)}`] : [];
  });
}
