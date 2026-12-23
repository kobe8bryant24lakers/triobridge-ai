import { readFileSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { parseSync } from 'vite';

const SRC = fileURLToPath(new URL('../../src', import.meta.url));

/** The texts an argument of t(zh, en) can be, with \0 where the app puts a value. */
function texts(node) {
  switch (node.type) {
    case 'Literal':
      return [String(node.value)];
    case 'TemplateLiteral':
      return [node.quasis.map((quasi) => quasi.value.cooked).join('\0')];
    case 'BinaryExpression':
      return texts(node.left).flatMap((left) => texts(node.right).map((right) => left + right));
    case 'ConditionalExpression':
      return [...texts(node.consequent), ...texts(node.alternate)];
    default:
      return ['\0'];
  }
}

/** Every text the app shows, by language: through t(zh, en), or as `english ? 'A' : '甲'`. */
function appTexts() {
  const all = { 'zh-CN': new Set(), en: new Set() };
  const visit = (node) => {
    if (Array.isArray(node)) return node.forEach(visit);
    if (!node || typeof node !== 'object') return;
    if (node.type === 'CallExpression' && node.callee.name === 't' && node.arguments.length === 2) {
      const [zh, en] = node.arguments.map(texts);
      zh.forEach((text) => all['zh-CN'].add(text));
      en.forEach((text) => all.en.add(text));
    }
    if (node.type === 'ConditionalExpression' && node.test.name === 'english') {
      texts(node.consequent).forEach((text) => all.en.add(text));
      texts(node.alternate).forEach((text) => all['zh-CN'].add(text));
    }
    for (const key in node) visit(node[key]);
  };
  for (const file of readdirSync(SRC, { recursive: true }))
    if (/\.tsx?$/.test(file)) {
      const path = join(SRC, file);
      visit(parseSync(path, readFileSync(path, 'utf8')).program.body);
    }
  return all;
}

const escaped = (text) => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/**
 * Whether the app shows a name in each language: word for word, or with a value where the app
 * puts one, such as 写入 场次统计!B6. A suggestion that waits for words adds … to its action's
 * name, and the language button shows each language's own name.
 */
export function shownByApp() {
  const all = appTexts();
  return Object.fromEntries(
    Object.entries(all).map(([lang, found]) => {
      const words = new Set([...found, 'English', '中文']);
      const patterns = [...found]
        .filter((text) => text.includes('\0') && /\p{L}{2}/u.test(text.replaceAll('\0', ' ')))
        .map((text) => new RegExp(`^${text.split('\0').map(escaped).join('.*')}$`, 's'));
      const shows = (name) => words.has(name) || patterns.some((pattern) => pattern.test(name));
      return [lang, (name) => shows(name) || shows(name.replace(/…$/, ''))];
    }),
  );
}
