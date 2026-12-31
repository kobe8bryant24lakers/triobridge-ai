// Reads what a model answers. Strong models give the JSON they were asked for. Others close a
// bracket too many, forget to open one, or put quotes and line breaks into a text as they are:
// what was meant is plain all the same, and every operation is checked before it is used.

export interface GivenAnswer {
  raw: string;
  /** How it decided, for the person. */
  think: string;
  say: string;
  changes: unknown;
  /** What it wants to see before it can go on. */
  read: unknown[];
  /** What it says is left to do. */
  more?: string;
  /** The request means more than what is selected. */
  beyond?: boolean;
  /** Of a file that is shown in parts, the next one is wanted. */
  next?: boolean;
  /** Operations that can't be read, and where they stop making sense. */
  broken: string[];
}

const WORDS: Record<string, unknown> = { true: true, false: false, null: null, none: null };
/** What can follow a text that has ended. */
const AFTER_TEXT = /^\s*(?:$|[:}\]]|,\s*(?:$|["{[\d}\]-]|true\b|false\b|null\b))/i;

/** JSON as models write it, from one place in a text. It throws where it can't go on. */
class Loose {
  constructor(
    private readonly text: string,
    public at: number,
  ) {}

  private next(): string | undefined {
    while (/\s/.test(this.text[this.at] ?? '')) this.at++;
    return this.text[this.at];
  }
  /** Another operation begins here: what is open belongs to the one before, and has ended. */
  private atOperation(): boolean {
    return /^\{\s*"op"\s*:/.test(this.text.slice(this.at, this.at + 20));
  }
  private stuck(): Error {
    const { text, at } = this;
    return new Error(
      `it isn’t valid JSON at “${text.slice(Math.max(0, at - 30), at)}⟶${text.slice(at, at + 30)}”`,
    );
  }

  value(): unknown {
    const next = this.next();
    if (next === '{') {
      this.at++;
      return this.members();
    }
    if (next === '[') return this.items();
    if (next === '"') return this.words();
    const plain = /^(?:-?\d+(?:\.\d+)?(?:e[+-]?\d+)?|true|false|null|none)(?![\w.])/i.exec(
      this.text.slice(this.at, this.at + 40),
    )?.[0];
    if (!plain) throw this.stuck();
    this.at += plain.length;
    const word = plain.toLowerCase();
    return word in WORDS ? WORDS[word] : Number(plain);
  }

  /** A text. A quote inside it is one that nothing of the JSON follows. */
  private words(): string {
    let words = '';
    for (this.at++; ;) {
      const one = this.text[this.at];
      if (one === undefined) throw this.stuck();
      if (one === '\\') {
        const code = this.text.slice(this.at, this.at + (this.text[this.at + 1] === 'u' ? 6 : 2));
        try {
          words += JSON.parse(`"${code}"`) as string;
        } catch {
          words += code.slice(1);
        }
        this.at += code.length;
        continue;
      }
      this.at++;
      if (one === '"' && AFTER_TEXT.test(this.text.slice(this.at, this.at + 200))) return words;
      words += one;
    }
  }

  /** What is in an object, after its opening bracket. */
  private members(): Record<string, unknown> {
    const members: Record<string, unknown> = {};
    for (;;) {
      const next = this.next();
      if (next === '}') this.at++;
      // At a ] the closing one is missing.
      if (next === '}' || next === ']' || this.atOperation()) return members;
      if (next === ',') {
        this.at++;
        continue;
      }
      if (next !== '"') throw this.stuck();
      const key = this.words();
      if (this.next() !== ':') {
        // "when">1000": the colon and a quote are missing between a name and its condition.
        const [, name, condition] = /^(\w+)"\s*([<>=!].*)$/.exec(key) ?? [];
        if (!name) throw this.stuck();
        members[name] = condition;
        continue;
      }
      this.at++;
      const value = this.value();
      if (key !== '__proto__') members[key] = value;
    }
  }

  private items(): unknown[] {
    const items: unknown[] = [];
    for (this.at++; ;) {
      const next = this.next();
      if (next === ']') this.at++;
      if (next === ']' || next === '}' || this.atOperation()) return items;
      if (next === ',') {
        this.at++;
        continue;
      }
      const from = this.at;
      const item = this.value();
      if (typeof item === 'string' && this.next() === ':') {
        // It is a key: the bracket that opens the object is missing.
        this.at = from;
        items.push(this.members());
      } else items.push(item);
    }
  }
}

const TEXT = /"(?:[^"\\]|\\.)*"/y;
/**
 * An answer in which every operation has brackets of its own. A model may go on with the next one
 * without them, and of two names in one object JSON only keeps the second: an “insert” that is
 * followed by a “delete” would be nothing but the “delete”.
 */
function apart(raw: string): string {
  const open: { isObject: boolean; named: boolean }[] = [];
  let now = '';
  let from = 0;
  for (let at = 0; at < raw.length; at++) {
    const one = raw[at];
    if (one === '{' || one === '[') open.push({ isObject: one === '{', named: false });
    else if (one === '}' || one === ']') open.pop();
    if (one !== '"') continue;
    TEXT.lastIndex = at;
    const text = TEXT.exec(raw)?.[0];
    if (!text) break;
    const end = at + text.length;
    const own = open[open.length - 1];
    if (own?.isObject && text === '"op"' && /^\s*:/.test(raw.slice(end, end + 8))) {
      if (own.named) {
        now += `${raw.slice(from, at).replace(/,\s*$/, '')}},{`;
        from = at;
      }
      own.named = true;
    }
    at = end - 1;
  }
  return now + raw.slice(from);
}

/** The object in a text, however loosely it is written; nothing when there is none. */
export function readObject(raw: string): Record<string, unknown> | undefined {
  const [from, to] = [raw.indexOf('{'), raw.lastIndexOf('}')];
  if (from < 0) return undefined;
  let value: unknown;
  try {
    value = JSON.parse(raw.slice(from, to + 1));
  } catch {
    try {
      value = new Loose(raw, from).value();
    } catch {
      return undefined;
    }
  }
  return value as Record<string, unknown>;
}

/** Stands for an operation that can't be read. */
export const BROKEN = Symbol('broken');
/** Its parts one by one, for an answer that as a whole isn't JSON. */
function inParts(raw: string, marks: string[]): Record<string, unknown> & { broken: string[] } {
  const part = (name: string): unknown => {
    const key = new RegExp(`"${name}"\\s*:`).exec(raw);
    if (!key) return undefined;
    try {
      return new Loose(raw, key.index + key[0].length).value();
    } catch {
      return undefined;
    }
  };
  const changes: unknown[] = [];
  const broken: string[] = [];
  // Parts of an operation count as well: one can stand outside it.
  const operation = new RegExp(`\\{(?=[^{}[\\]]*"(?:${marks.join('|')})"\\s*:)`, 'g');
  for (let found = operation.exec(raw); found; found = operation.exec(raw)) {
    const loose = new Loose(raw, found.index);
    try {
      changes.push(loose.value());
      operation.lastIndex = Math.max(loose.at, operation.lastIndex);
    } catch (error) {
      const own = raw.slice(found.index, operation.lastIndex + 200);
      const name = /^\{[^{}[\]]*"op"\s*:\s*"(\w+)"/.exec(own)?.[1];
      // What is left of an operation that is broken is no other one.
      if (!name) continue;
      changes.push(BROKEN);
      broken.push(`${name}: ${(error as Error).message}`);
    }
  }
  return {
    think: part('think'),
    say: part('say'),
    read: part('read'),
    more: part('more'),
    beyond: part('beyond'),
    next: part('next'),
    ...(changes.length > 0 && { changes }),
    broken,
  };
}

const LABEL = /^\s*\**(think|say|changes|read|next|more|beyond)\**[ \t]*[:：][ \t]*/m;
/** The parts of an answer that has labels where its brackets were to be: “think: … say: …”. */
function labelled(raw: string, marks: string[]): Record<string, unknown> | undefined {
  if (!/^\s*\**think\**\s*[:：]/.test(raw)) return undefined;
  const parts = raw.split(LABEL);
  const own = new Map<string, string>();
  for (let i = 1; i < parts.length; i += 2) own.set(parts[i], parts[i + 1].trim());
  if (!own.has('say')) return undefined;
  const list = (name: string): unknown[] => {
    const text = own.get(name) ?? '';
    try {
      const all: unknown = JSON.parse(text.slice(text.indexOf('['), text.lastIndexOf(']') + 1));
      return Array.isArray(all) ? all : [];
    } catch {
      const { changes } = inParts(text, marks);
      return Array.isArray(changes) ? changes : [];
    }
  };
  return {
    ...{ think: own.get('think'), say: own.get('say'), changes: list('changes') },
    ...{ read: list('read'), more: own.get('more'), next: own.get('next') === 'true' },
  };
}
/** What the conversation notes for the model behind an answer: some models write it, too. */
const NOTES =
  /(?:\s*\[(?:No changes were made to|Changes made|Proposed, not applied|Not done yet|It was stopped)[^\]]*\])+\s*$/;

/** A model may speak about the person. Where it begins so, it speaks to them instead. */
const toThem = (thought: string) =>
  thought
    .replace(
      /^(?:这位|该)?用户(?=希望|想|要|需要|请|让|问|说|选|提|的(?:要求|意思|请求|问题))/,
      '您',
    )
    .replace(/^The (?:user|person)(?:(['’]s)| (\w+))/i, (_all, own?: string, verb = '') =>
      own ? 'Your' : `You ${VERBS[verb.toLowerCase()] ?? verb}`,
    );
const VERBS: Record<string, string> = {
  wants: 'want',
  needs: 'need',
  asks: 'ask',
  is: 'are',
  was: 'were',
  has: 'have',
  wishes: 'wish',
  means: 'mean',
  requests: 'request',
};

/** What an answer needs that is about one kind of file. */
interface Kind {
  /** What the person reads, without the names that only the model and we have for things. */
  plainly: (text: string) => string;
  /** The fields an operation, or a part of one, is known by. */
  marks?: string[];
  /** Puts parts of an operation back that stand beside it. */
  gathered?: (changes: unknown[]) => unknown[];
}
/** Reads the model's answer. Plain words are an answer too; anything else unreadable is none. */
export function readGiven(
  raw: string,
  { plainly, marks = ['op'], gathered = (all) => all }: Kind,
): GivenAnswer | undefined {
  const given = apart(raw);
  const [from, to] = [given.indexOf('{'), given.lastIndexOf('}')];
  const byLabels = labelled(given, marks);
  if (from < 0 && !byLabels) {
    const say = raw.replace(NOTES, '').trim();
    return say ? { raw, think: '', say, changes: [], read: [], broken: [] } : undefined;
  }
  let value: Record<string, unknown>;
  let broken: string[] = [];
  try {
    value = byLabels ?? (JSON.parse(given.slice(from, to + 1)) as Record<string, unknown>);
  } catch {
    ({ broken, ...value } = inParts(given, marks));
  }
  const { think, say, changes, read, beyond, next } = value;
  // A question to the person, or an offer, is no work that is left.
  const more = typeof value.more === 'string' && /[?？]\s*$/.test(value.more) ? '' : value.more;
  if (typeof say !== 'string' && !Array.isArray(changes) && !Array.isArray(read)) return undefined;
  return {
    raw,
    think: typeof think === 'string' ? plainly(toThem(think.trim())) : '',
    say: typeof say === 'string' ? plainly(say.replace(NOTES, '').trim()) : '',
    changes: Array.isArray(changes) ? gathered(changes).filter((one) => one !== BROKEN) : changes,
    read: [read ?? []].flat(),
    ...(typeof more === 'string' && more.trim()
      ? { more: more.trim() }
      : more === true && { more: 'the rest' }),
    ...(beyond === true && { beyond }),
    ...(next === true && { next }),
    broken,
  };
}
