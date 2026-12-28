import { describe, expect, it } from 'vitest';
import { notesIn } from '../src/presentation/speaker-notes';
import { box, run, slideFile } from './helpers/slide-file';

describe('the speaker notes in the file of a slide', () => {
  it('are the text of their box, a paragraph a line', () => {
    const body = `<a:p>${run('先讲 ')}${run('A &amp; B')}</a:p><a:p>${run('停一下')}<a:br/>${run('再继续')}</a:p><a:p/>`;
    expect(
      notesIn(
        slideFile(box('sldImg', '') + box('body', body) + box('sldNum', `<a:p>${run('3')}</a:p>`)),
      ),
    ).toBe('先讲 A & B\n停一下\n再继续');
  });

  it('are empty where there are none', () => {
    expect(notesIn(slideFile())).toBe('');
    expect(notesIn(slideFile(box('body', '<a:p/>')))).toBe('');
  });
});
