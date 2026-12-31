// Random documents, changes and edits of the person in between: whatever comes together, Undo
// gives back what was there, and never touches what the person wrote.
import { describe, expect, it } from 'vitest';
import { applyChanges, takeBack } from '../src/agent/doc/apply';
import { resolveChanges } from '../src/agent/doc/changes';
import { readDocument } from '../src/agent/doc/read';
import type { MemoryDocument } from '../src/document/memory';
import { carry, documentWith } from './helpers/document';
import { documentOf, operationsOn, random, type Random } from './helpers/random-document';

const stateOf = (doc: MemoryDocument) => {
  const { id: _, selected: __, ...info } = doc.info();
  return info;
};
async function changed(doc: MemoryDocument, own: Random, track: boolean) {
  const read = await readDocument(doc);
  const operations = operationsOn(doc, own);
  const { changes, after } = resolveChanges(operations, read, { track });
  const applied = await applyChanges(doc, changes, read, { track });
  expect(applied.refused, JSON.stringify(operations)).toEqual([]);
  // Two that touch would be one now.
  expect(doc.info().tables, JSON.stringify(operations)).toEqual(after.tables);
  return { rounds: applied.rounds, operations };
}

describe('Undo in a document, whatever was changed', () => {
  for (const track of [true, false])
    it(`gives back all of it, ${track ? 'tracked' : 'not tracked'}`, async () => {
      for (let seed = 0; seed < 250; seed++) {
        const own = random(seed);
        const doc = documentWith(documentOf(own));
        const before = stateOf(doc);
        const first = await changed(doc, own, track);
        const between = stateOf(doc);
        const second = await changed(doc, own, track);
        await takeBack(doc, doc.info().id, second.rounds);
        const said = `seed ${seed}: ${JSON.stringify([first.operations, second.operations])}`;
        expect(
          stateOf(doc).paragraphs.map(({ text }) => text),
          said,
        ).toEqual(between.paragraphs.map(({ text }) => text));
        const { left } = await takeBack(doc, doc.info().id, first.rounds);
        expect(left, said).toBe(0);
        expect(
          stateOf(doc).paragraphs.map(({ text }) => text),
          said,
        ).toEqual(before.paragraphs.map(({ text }) => text));
        if (track) expect(stateOf(doc), said).toEqual(before);
      }
    }, 60_000);

  it('never touches what the person wrote since', async () => {
    for (let seed = 0; seed < 250; seed++) {
      const own = random(seed + 5000);
      const track = seed % 2 === 0;
      const doc = documentWith(documentOf(own));
      const { rounds, operations } = await changed(doc, own, track);
      const mine: string[] = [];
      for (let i = 0; i < 1 + own.upTo(3); i++) {
        const { paragraphs } = doc.info();
        const free = paragraphs.flatMap(({ cell }, n) => (cell ? [] : [n + 1]));
        if (!free.length) break;
        const at = own.one(free);
        const was = paragraphs[at - 1].text;
        const words = `mine ${seed} ${i}`;
        mine.push(words);
        if (own.upTo(2))
          await carry(
            doc,
            [
              {
                do: 'words',
                at,
                was,
                edits: [{ from: was.length, to: was.length, text: ` ${words}` }],
              },
            ],
            false,
          );
        else
          await carry(
            doc,
            [
              {
                ...{ do: 'add', at, side: own.one(['before', 'after']), was },
                paragraphs: [{ parts: [{ text: words }], style: { key: 'normal' } }],
              },
            ],
            false,
          );
      }
      await takeBack(doc, doc.info().id, rounds);
      const all = doc
        .info()
        .paragraphs.map(({ text }) => text)
        .join('\n');
      for (const words of mine)
        expect(all, `seed ${seed}: ${JSON.stringify(operations)}`).toContain(words);
    }
  });
});
