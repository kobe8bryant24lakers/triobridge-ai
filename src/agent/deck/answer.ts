// Reads what a model answers. Strong models give the JSON they were asked for. Others close a
// bracket too many, forget to open one, or put quotes and line breaks into a text as they are:
// what was meant is plain all the same, and every operation is checked before it is used.

export interface Answer {
  raw: string;
  /** How it decided, for the person. */
  think: string;
  say: string;
  changes: unknown;
  /** Slides, by number, that the model wants to see in full. */
  read: number[];
  /** What it says is left to do. */
  more?: string;
  /** The request means more than the selected objects. */
  beyond?: boolean;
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
      if (this.next() !== ':') throw this.stuck();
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

/** Its parts one by one, for an answer that as a whole isn't JSON. */
function inParts(raw: string): Record<string, unknown> & { broken: string[] } {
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
  const operation = /\{(?=[^{}[\]]*"op"\s*:)/g;
  for (let found = operation.exec(raw); found; found = operation.exec(raw)) {
    const loose = new Loose(raw, found.index);
    try {
      changes.push(loose.value());
      operation.lastIndex = Math.max(loose.at, operation.lastIndex);
    } catch (error) {
      const name = /"op"\s*:\s*"(\w+)"/.exec(raw.slice(found.index))?.[1] ?? 'change';
      broken.push(`${name}: ${(error as Error).message}`);
    }
  }
  return {
    think: part('think'),
    say: part('say'),
    read: part('read'),
    more: part('more'),
    beyond: part('beyond'),
    ...((changes.length > 0 || broken.length > 0) && { changes }),
    broken,
  };
}

/** Reads the model's answer. Plain words are an answer too; anything else unreadable is none. */
export function readAnswer(raw: string): Answer | undefined {
  const [from, to] = [raw.indexOf('{'), raw.lastIndexOf('}')];
  if (from < 0)
    return raw.trim()
      ? { raw, think: '', say: raw.trim(), changes: [], read: [], broken: [] }
      : undefined;
  let value: Record<string, unknown>;
  let broken: string[] = [];
  try {
    value = JSON.parse(raw.slice(from, to + 1)) as Record<string, unknown>;
  } catch {
    ({ broken, ...value } = inParts(raw));
  }
  const { think, say, changes, read, more, beyond } = value;
  if (typeof say !== 'string' && !Array.isArray(changes)) return undefined;
  return {
    raw,
    think: typeof think === 'string' ? think.trim() : '',
    say: typeof say === 'string' ? say.trim() : '',
    changes,
    read: Array.isArray(read) ? read.map(Number).filter(Number.isInteger) : [],
    ...(typeof more === 'string' && more.trim()
      ? { more: more.trim() }
      : more === true && { more: 'the rest' }),
    ...(beyond === true && { beyond }),
    broken,
  };
}
