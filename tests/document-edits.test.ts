import { describe, expect, it } from 'vitest';
import { applyEdits, editsBetween } from '../src/document/edits';

const between = (was: string, now: string) =>
  editsBetween(was, now).map(({ from, to, text }) => [was.slice(from, to), text]);

describe('which words of a paragraph differ', () => {
  it('marks a wrong word, and nothing around it', () => {
    expect(between('We recieve the goods on Monday.', 'We receive the goods on Monday.')).toEqual([
      ['recieve', 'receive'],
    ]);
    expect(between('产品已径上线，用户反馈良好。', '产品已经上线，用户反馈良好。')).toEqual([
      ['径', '经'],
    ]);
  });

  it('adds and takes out words where they are', () => {
    const [added] = editsBetween('Pay within 30 days.', 'Pay in full within 30 days.');
    expect(added).toEqual({ from: 4, to: 4, text: 'in full ' });
    expect(between('This is very very good.', 'This is very good.')).toEqual([['very ', '']]);
    expect(editsBetween('The same.', 'The same.')).toEqual([]);
    expect(editsBetween('', 'New.')).toEqual([{ from: 0, to: 0, text: 'New.' }]);
    expect(editsBetween('Old.', '')).toEqual([{ from: 0, to: 4, text: '' }]);
  });

  it('keeps corrections apart that have nothing to do with each other', () => {
    const was = 'The comitee met on Tuesday and decided to postpone the desicion.';
    const now = 'The committee met on Tuesday and decided to postpone the decision.';
    expect(between(was, now)).toEqual([
      ['comitee', 'committee'],
      ['desicion', 'decision'],
    ]);
  });

  it('writes a sentence anew in one go when hardly a word of it stays', () => {
    const was = 'Due to the fact that it was raining, the event was not held by us on that day.';
    const now = 'We called the event off because of the rain.';
    expect(between(was, now)).toHaveLength(1);
    // What is the same at both ends stays out of it.
    const longer = `First of all: ${was} Thank you.`;
    const [only, ...others] = editsBetween(longer, `First of all: ${now} Thank you.`);
    expect(others).toEqual([]);
    expect(only.from).toBeGreaterThanOrEqual('First of all: '.length);
    expect(longer.slice(only.to)).toContain(' Thank you.');
  });

  it('can say every single difference, for words with something between them that has to stay', () => {
    const was = 'Due to the fact that it rained, the event was not held.';
    const now = 'Because it rained, the event was called off.';
    expect(editsBetween(was, now, { fine: true }).length).toBeGreaterThan(
      editsBetween(was, now).length,
    );
    expect(applyEdits(was, editsBetween(was, now, { fine: true }))).toBe(now);
  });

  it('never cuts an emoji in half, however long the texts are', () => {
    const long = (word: string) => Array.from({ length: 2500 }, (_, i) => `${word}${i}`).join(' ');
    const [was, now] = [`Yes 👍 ${long('a')} 👍`, `Yes 👎 ${long('b')} 👎`];
    const edits = editsBetween(was, now);
    expect(applyEdits(was, edits)).toBe(now);
    for (const { from, to, text } of edits) {
      expect(was.slice(from, to).slice(0, 2)).toBe('👍');
      expect(text.slice(-2)).toBe('👎');
    }
  });

  it('comes to the new text, whatever is in it', () => {
    const texts = [
      '',
      'One word',
      'Emoji 👍🏽 and 数字 12,500.50 元（含税）',
      'Emoji 👎 and 数字 12,600 元',
      'Tabs\tand\u00a0spaces  here',
      'Tabs and spaces here',
      'a'.repeat(3000),
      Array.from({ length: 900 }, (_, i) => `w${i % 7}`).join(' '),
      Array.from({ length: 900 }, (_, i) => `v${i % 11}`).join(' '),
    ];
    for (const was of texts)
      for (const now of texts)
        for (const fine of [false, true])
          expect(applyEdits(was, editsBetween(was, now, { fine }))).toBe(now);
  });
});
