import { getUiLanguage } from '../../i18n';

/** A word in the language that the names around it are written in. */
export function word([zh, en]: readonly [zh: string, en: string], near: string[]): string {
  const words = near.join('').trim();
  return (words ? /[\u3400-\u9fff]/.test(words) : getUiLanguage() !== 'en') ? zh : en;
}
