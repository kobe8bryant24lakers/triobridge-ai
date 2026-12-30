// Colors as models and people give them.
const COLORS: Record<string, string> = {
  ...{ red: '#C00000', orange: '#ED7D31', yellow: '#FFC000', green: '#00803C', blue: '#2447A8' },
  ...{ purple: '#7030A0', black: '#000000', white: '#FFFFFF', grey: '#7F7F7F', pink: '#D63384' },
  ...{ teal: '#008080', brown: '#833C0B', gold: '#BF9000', navy: '#1F2A44', cyan: '#00A3C4' },
  // Light ones for cells with dark letters, and dark ones the other way round.
  ...{ 'light red': '#FBE3E3', 'light orange': '#FCE4D6', 'light yellow': '#FFF2CC' },
  ...{ 'light green': '#E2EFDA', 'light blue': '#E9EEF8', 'light purple': '#EFE6F7' },
  ...{ 'light grey': '#F2F2F2', 'light pink': '#FBE4F0', 'light teal': '#DDF1F1' },
  ...{ 'dark red': '#8B0000', 'dark green': '#00572A', 'dark blue': '#1F2A44' },
  ...{ 'dark grey': '#404040', 'dark orange': '#C55A11', 'dark purple': '#4B1F6F' },
};
/** What Chinese calls them, with a 浅 or 深 before it or a 色 after it. */
const HUES: Record<string, string> = {
  ...{ 红: 'red', 橙: 'orange', 黄: 'yellow', 绿: 'green', 蓝: 'blue', 紫: 'purple', 黑: 'black' },
  ...{ 白: 'white', 灰: 'grey', 粉: 'pink', 粉红: 'pink', 棕: 'brown', 青: 'teal', 金: 'gold' },
};
function named(text: string): string | undefined {
  const [, light, dark, hue] = /^(?:([浅淡])|([深暗]))?(.{1,2}?)色?$/.exec(text) ?? [];
  if (hue && HUES[hue]) return COLORS[`${light ? 'light ' : dark ? 'dark ' : ''}${HUES[hue]}`];
  const parts = text
    .toLowerCase()
    .replace(/[\s_-]+/g, '')
    .replace('gray', 'grey');
  const [, tone, own] = /^(light|pale|soft|dark|deep)?(.+)$/.exec(parts) ?? [];
  return COLORS[`${!tone ? '' : /^[dD]/.test(tone) ? 'dark ' : 'light '}${own}`];
}
/** A color as #RRGGBB, from a code, rgb(…) or a name in English or Chinese. */
export function colorOf(given: string): string | undefined {
  const text = given.trim();
  const parts = /^rgb\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*\)$/i.exec(text)?.slice(1);
  if (parts?.every((one) => Number(one) < 256))
    return `#${parts.map((one) => Number(one).toString(16).padStart(2, '0')).join('')}`.toUpperCase();
  if (/^#?[0-9a-f]{6}$/i.test(text)) return `#${text.replace('#', '').toUpperCase()}`;
  if (/^#[0-9a-f]{3}$/i.test(text))
    return `#${[...text.slice(1)]
      .map((one) => one + one)
      .join('')
      .toUpperCase()}`;
  return named(text);
}
