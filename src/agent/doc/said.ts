// What an answer says about itself, which isn't for the person, and what a request speaks of.

/** Thoughts about an answer that went back, not about the document. */
export const ABOUT_FORM =
  /\b(?:previous|last|earlier|first) (?:attempt|answer|reply|response|try)\b|\bJSON\b|['"‘“`](?:edit|rewrite|replace|insert|delete|style|format|tidy|undo|op)['"’”`]|\b(?:edit|rewrite|replace|insert|format) operation|\b(?:fixed|corrected) the (?:error|approach|answer|operation)|(?:edit|rewrite|insert|op) ?(?:操作|指令)|字段|上一?[轮次]的?(?:尝试|回[复答])|之前的(?:尝试|回[复答])|刚才的尝试|无法应用/i;

const OPERATION = `['"‘“]?(?:edit|rewrite|replace|insert|delete|move|style|list|format|tidy|renumber|cells|rows|columns|comment|reply|resolve|settle|undo)['"’”]?`;
/** “使用 edit 操作”, “using the insert operation”: ways to name an operation, to be left out. */
const NAMES = [
  `(?:使用|通过|利用|采用|用)\\s*${OPERATION}\\s*(?:操作|指令|命令)(?:来|，)?\\s*`,
  `\\s*\\b(?:using|with|via|through) (?:the |an? )?${OPERATION}(?: and (?:the )?${OPERATION})? operations?\\b`,
  `\\b(?:use )?the ${OPERATION} operations? to `,
].map((name) => new RegExp(name, 'gi'));
export const plainly = (text: string) =>
  NAMES.reduce((words, name) => words.replace(name, ''), text);

/** An announcement: it comes to nothing, since every answer is the last one until the next request. */
export const WILL =
  /\bI(?:['’]ll| will|['’]m going to| am going to)\b|我(?:会|将|来|先|马上)|接下来|先[把将给对]/i;
/** What is still to be done, as an answer puts it. */
export const TO_DO = /还[要需没剩]|接下来|然后|剩下|\b(?:still|left|remain\w*|next|then|to do)\b/i;
/** The rest of a document that is shown in parts. */
export const OTHER_PARTS =
  /其余|剩[余下]|后面|后续|下一?部分|其他(?:部分|段落|章节)|\b(?:rest|remaining|remainder|next|other|further|following) (?:of (?:the|this) )?(?:parts?|document|text|paragraphs|sections|chapters|pages)\b/i;
/** The person speaks of tracked changes that are there. */
export const TRACKED =
  /修订|\btracked?\b|\brevisions?\b|(?:接受|拒绝)[^，。]{0,8}(?:更改|修改|改动)|\b(?:accept|reject)\b/i;

/**
 * ¶13 for “第13条” and “paragraph 13”, as only the model calls it: a person counts otherwise. What
 * the request or the document calls so stays.
 */
export function withPlaces(text: string, words: string, texts: string[]): string {
  const isKnown = (own: string) => {
    const same = new RegExp(own.replace(/\s+/g, '\\s*'), 'i');
    return same.test(words) || texts.some((one) => same.test(one));
  };
  const place = (all: string, from: string, to?: string) => {
    const [first, last] = [Number(from), Number(to ?? from)];
    const isOne = first > 0 && last <= texts.length && first <= last;
    if (!isOne || isKnown(all)) return all;
    return to ? `¶${first}–¶${last}` : `¶${first}`;
  };
  return text
    .replace(/\bparagraphs? (\d{1,4})(?: ?(?:-|–|to|through) ?(\d{1,4}))?\b/gi, place)
    .replace(/第\s*(\d{1,4})\s*(?:(?:-|–|—|~|至|到)\s*第?\s*(\d{1,4})\s*)?(?:条|段落?)/g, place);
}

/** How many words there are: whole ones, and characters of Chinese. */
export const wordsIn = (texts: string[]): number =>
  texts.reduce(
    (sum, text) =>
      sum +
      (text.match(/[\u3400-\u9fff]/g)?.length ?? 0) +
      (text.match(/[A-Za-z\u00c0-\u024f0-9][A-Za-z\u00c0-\u024f0-9'’.-]*/g)?.length ?? 0),
    0,
  );
/** 2026-12-30, wherever the person is. */
export function localDay(now = new Date()): string {
  const two = (value: number) => String(value).padStart(2, '0');
  return `${now.getFullYear()}-${two(now.getMonth() + 1)}-${two(now.getDate())}`;
}
