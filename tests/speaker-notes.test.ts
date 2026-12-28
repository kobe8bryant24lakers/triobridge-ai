import { strFromU8, unzipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { DEFAULT_THEME } from '../src/presentation/design-themes';
import { bytes64 } from '../src/presentation/package-xml';
import { renderDeck } from '../src/presentation/render';
import { notesIn } from '../src/presentation/speaker-notes';
import type { PresentationTheme } from '../src/presentation/types';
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

describe('the speaker notes of a new slide', () => {
  const deck = (notes: string) => ({
    title: 'Plan',
    slides: [{ title: 'Plan', layout: 'closing' as const, notes, sources: [] }],
  });
  const write = async (
    notes: string,
    theme: PresentationTheme = { ...DEFAULT_THEME, footer: '' },
  ) => renderDeck(deck(notes), { materials: [], includeImages: false }, theme);

  it('are a paragraph a line: PowerPoint drops line feeds in a text', async () => {
    const file = await write('先讲结论 & 理由。\r\n停三秒。\n\n再问一句');
    expect(notesIn(file)).toBe('先讲结论 & 理由。\n停三秒。\n\n再问一句');
    const xml = strFromU8(unzipSync(bytes64(file))['ppt/notesSlides/notesSlide1.xml']);
    expect(xml.match(/<a:t>[^<]*<\/a:t>/g)!.slice(0, 3)).toEqual([
      '<a:t>先讲结论 &amp; 理由。</a:t>',
      '<a:t>停三秒。</a:t>',
      '<a:t>再问一句</a:t>',
    ]);
    // The number of the page is a field of its own, and stays.
    expect(xml).toContain('type="slidenum"');
  });

  it('say where the slide is from on a line of its own', async () => {
    expect(notesIn(await write('Pause here.', DEFAULT_THEME))).toMatch(
      /^Pause here\.\n\n素材来源：/,
    );
    // Without notes there is nothing before it, and no empty lines.
    const bare = unzipSync(bytes64(await write('', DEFAULT_THEME)));
    const [, body] = strFromU8(bare['ppt/notesSlides/notesSlide1.xml']).split('type="body"');
    expect(body.split('素材来源：')[0].match(/<a:p>/g)).toHaveLength(1);
  });
});
