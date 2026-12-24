import { t } from '../i18n';
import { json, object, text } from './validation';
import type { DeckStyle, EditProposal, PresentationSnapshot, PresentationTheme } from './types';

export interface DeckTheme extends PresentationTheme {
  name: string;
  headingFont: string;
  secondary: string;
}
/** The look a new deck starts in: the app's own indigo and ink, on a page a breath off white. Its
    chart colours are told apart by readers with red-green colour blindness, in this order. */
export const DEFAULT_THEME: PresentationTheme = {
  font: 'Aptos',
  accent: '#2447A8',
  secondary: '#3796C2',
  palette: ['#BC7F22', '#A8475C', '#739140', '#B070B5'],
  ink: '#18202F',
  background: '#FAFBFE',
};
export const themeFonts = ['Aptos', 'Arial', 'Georgia', '等线', '宋体'];
export const DECK_STYLES: DeckStyle[] = ['classic', 'bold', 'minimal'];
/** Each deck style's name, in the interface language. */
export const STYLE_LABELS: Record<DeckStyle, string> = {
  get classic() {
    return t('经典', 'Classic');
  },
  get bold() {
    return t('醒目', 'Bold');
  },
  get minimal() {
    return t('简约', 'Minimal');
  },
};
/** What each deck style changes, in one line. */
export const STYLE_HINTS: Record<DeckStyle, string> = {
  get classic() {
    return t(
      '封面左侧色带，标题下细线。',
      'A colour band on the cover and a thin rule under titles.',
    );
  },
  get bold() {
    return t(
      '封面和章节页铺满主题色，标题下粗短条。',
      'Covers and section slides in the accent colour, a short thick bar under titles.',
    );
  },
  get minimal() {
    return t('不用色带和标题线，留白更多。', 'No bands or title rules, more white space.');
  },
};
const rgb = (c: string) => [1, 3, 5].map((i) => parseInt(c.slice(i, i + 2), 16));
export function contrast(a: string, b: string) {
  const lum = (c: string) =>
    rgb(c)
      .map((v) => v / 255)
      .map((v) => (v <= 0.04045 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4))
      .reduce((s, v, i) => s + v * [0.2126, 0.7152, 0.0722][i], 0);
  const l = lum(a),
    r = lum(b);
  return (Math.max(l, r) + 0.05) / (Math.min(l, r) + 0.05);
}
export function readableOn(background: string, preferred: string) {
  if (contrast(background, preferred) >= 4.5) return preferred;
  return contrast(background, '#FFFFFF') > contrast(background, '#111111') ? '#FFFFFF' : '#111111';
}

/** Live hosts can style pages and text runs without replacing any slide or chart. */
export function slideThemeEdits(snapshot: PresentationSnapshot, style: DeckTheme): EditProposal {
  const theme = validatedTheme(style);
  return {
    summary: t('应用主题「' + theme.name + '」', 'Apply theme “' + theme.name + '”'),
    actions: snapshot.slides.map(({ id }) => ({
      kind: 'background',
      slideId: id,
      fill: { kind: 'solid', color: theme.background },
    })),
    changes: snapshot.slides.flatMap((slide) =>
      slide.shapes
        .filter((shape) => shape.text?.trim())
        .map((shape) => ({
          slideId: slide.id,
          shapeId: shape.id,
          fontName: shape.role === 'title' ? theme.headingFont : theme.font,
          fontColor: readableOn(
            theme.background,
            shape.role === 'title' ? theme.accent : theme.ink,
          ),
        })),
    ),
  };
}
/** Chart colours: the accent, the second colour, then a template's palette or fixed colours. */
export function chartPalette({
  accent,
  secondary = '#6F94A8',
  palette = [],
}: PresentationTheme = DEFAULT_THEME) {
  const fixed = ['#C59B53', '#937A9B', '#9AAB75', '#C88176'];
  return [accent, secondary, ...[...palette, ...fixed].slice(0, 4)];
}
export function builtInThemes(brand?: string): DeckTheme[] {
  return [
    {
      name: t('蓝色简报', 'Blue briefing'),
      headingFont: 'Arial',
      font: 'Aptos',
      background: '#EEF4FA',
      ink: '#172F49',
      accent: '#245887',
      secondary: '#728DA2',
      style: 'classic' as const,
    },
    {
      name: t('夜间讲堂', 'After dark'),
      headingFont: '等线',
      font: 'Arial',
      background: '#18262D',
      ink: '#F2F5ED',
      accent: '#93CEC0',
      secondary: '#D9AD74',
      style: 'bold' as const,
    },
    {
      name: t('纸本阅读', 'Paper and ink'),
      headingFont: '宋体',
      font: 'Georgia',
      background: '#FAF3E6',
      ink: '#372A23',
      accent: '#8C4636',
      secondary: '#727C61',
      style: 'minimal' as const,
    },
  ].map((v) => ({ ...v, accent: brand || v.accent }));
}
export function validatedTheme(value: unknown): DeckTheme {
  const v = object(value, t('主题', 'Theme'));
  const color = (key: string) => {
    if (typeof v[key] !== 'string' || !/^#[a-f\d]{6}$/i.test(v[key] as string))
      throw Error(t('主题颜色需要六位 HEX 色值。', 'Use six-digit HEX theme colors.'));
    return (v[key] as string).toUpperCase();
  };
  const font = (key: string) => {
    if (!themeFonts.includes(v[key] as string))
      throw Error(t('主题使用了不支持的字体。', 'The theme uses an unsupported font.'));
    return v[key] as string;
  };
  const background = color('background');
  if (v.style !== undefined && !DECK_STYLES.includes(v.style as DeckStyle))
    throw Error(t('主题风格无效。', 'Unknown theme style.'));
  return {
    ...(v.style !== undefined && { style: v.style as DeckStyle }),
    name: text(v.name, 30, t('主题名称', 'Theme name')),
    font: font('font'),
    headingFont: font('headingFont'),
    accent: color('accent'),
    secondary: color('secondary'),
    background,
    ink: readableOn(background, color('ink')),
  };
}
export function parseThemes(raw: string, brand?: string) {
  const result = json(raw).themes;
  if (!Array.isArray(result) || result.length !== 3)
    throw Error(t('请重新生成三套主题。', 'Generate three themes again.'));
  const themes = result.map(validatedTheme).map((s) => ({ ...s, accent: brand || s.accent }));
  if (
    new Set(themes.map((s) => s.name)).size !== 3 ||
    new Set(
      themes.map((s) =>
        JSON.stringify([
          s.font,
          s.headingFont,
          s.accent,
          s.secondary,
          s.ink,
          s.background,
          s.style,
        ]),
      ),
    ).size !== 3
  )
    throw Error(t('主题过于相似，请重新生成。', 'These themes are too similar. Generate again.'));
  return themes;
}
