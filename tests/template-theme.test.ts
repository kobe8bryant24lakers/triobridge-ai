import { beforeAll, describe, expect, it } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import { readTemplateTheme } from '../src/presentation/template-theme';
import { DEFAULT_THEME } from '../src/presentation/render';
import { setUiLanguage } from '../src/i18n';
import { templateBytes, type TemplateFixture } from './template-fixture';

const read = async (options: TemplateFixture = {}) =>
  readTemplateTheme(new Blob([await templateBytes(options)]), '公司模板', DEFAULT_THEME);
const STANDARD_MAP =
  'accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"';

beforeAll(() => setUiLanguage('zh-CN'));

describe('template themes', () => {
  it("reads the template's colours and chart palette", async () => {
    const { name, theme, size } = await read();
    expect(name).toBe('公司模板');
    expect(theme).toMatchObject({
      background: '#FFFFFF',
      ink: '#1F2937',
      accent: '#C8102E',
      secondary: '#0F4C81',
      palette: ['#2E8B57', '#F2A900', '#6B4C9A', '#00A3AD'],
    });
    expect(theme.fill).toBeUndefined();
    expect(size).toEqual({ width: 960, height: 540 });
  });

  it("reads the master's title colour", async () => {
    expect((await read()).theme.titleInk).toBe('#1F2937');
    expect((await read({ titleColor: 'accent1' })).theme.titleInk).toBe('#C8102E');
  });

  it('reads system colours as Office themes define them', async () => {
    const { theme } = await read({ officeColors: true });
    expect(theme).toMatchObject({ background: '#FFFFFF', ink: '#000000', accent: '#4472C4' });
  });

  it('resolves background and text through the master colour map', async () => {
    const { theme } = await read({
      clrMap: `bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" ${STANDARD_MAP}`,
    });
    expect(theme).toMatchObject({ background: '#1F2937', ink: '#FFFFFF' });
  });

  it('reads solid, gradient and picture master backgrounds', async () => {
    const solid = await read({
      background:
        '<p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"><a:lumMod val="95000"/></a:schemeClr></a:solidFill><a:effectLst/></p:bgPr></p:bg>',
    });
    expect(solid.theme.background).toBe('#F2F2F2');
    const gradient = await read({
      background:
        '<p:bg><p:bgPr><a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="EEF2F7"/></a:gs><a:gs pos="100000"><a:schemeClr val="accent2"/></a:gs></a:gsLst></a:gradFill><a:effectLst/></p:bgPr></p:bg>',
    });
    expect(gradient.theme.fill).toEqual({ kind: 'gradient', from: '#EEF2F7', to: '#0F4C81' });
    expect(gradient.theme.background).toBe('#EEF2F7');
    const picture = await read({
      background:
        '<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rId99"/></a:blipFill><a:effectLst/></p:bgPr></p:bg>',
    });
    expect(picture.theme.background).toBe('#FFFFFF');
    expect(picture.theme.fill).toBeUndefined();
  });

  it('reads heading and body fonts with their East Asian fonts', async () => {
    const { theme } = await read();
    expect(theme).toMatchObject({
      headingFont: 'Montserrat',
      headingFontEa: '思源黑体',
      font: 'Source Sans 3',
      fontEa: '微软雅黑',
    });
    const latinOnly = await read({
      fonts: { major: { latin: 'Arial' }, minor: { latin: 'Arial', hant: '新細明體' } },
    });
    expect(latinOnly.theme.headingFontEa).toBeUndefined();
    expect(latinOnly.theme.fontEa).toBe('新細明體');
  });

  it('reads a custom page size and template files', async () => {
    const wide = await read({ size: { cx: 9144000, cy: 5715000 }, template: true });
    expect(wide.size).toEqual({ width: 720, height: 450 });
    expect(wide.theme.accent).toBe('#C8102E');
  });

  it('rejects files that are not presentations or have no theme', async () => {
    const document = zipSync({
      '[Content_Types].xml': strToU8('<Types/>'),
      'word/document.xml': strToU8('<w:document/>'),
    });
    for (const file of [new Blob([document]), new Blob(['plain text'])])
      await expect(readTemplateTheme(file, 'x', DEFAULT_THEME)).rejects.toThrow(
        '不是 PowerPoint 演示稿或模板',
      );
    await expect(read({ theme: false })).rejects.toThrow('没有可读取的主题');
  });
});
