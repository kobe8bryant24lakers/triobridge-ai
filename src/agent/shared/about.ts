import { t } from '../../i18n';

/** What the add-in has to say of itself, with what is on the screen by the names it has there. */
export function aboutApp(file: 'deck' | 'workbook' | 'document'): string {
  const name = (zh: string, en: string) => `“${t(zh, en)}”`;
  const more = {
    deck: '',
    workbook: ', or limits a request to the selected cells',
    document:
      ', limits a request to the selected text, or turns Track Changes for your changes off',
  }[file];
  const accept =
    file === 'document'
      ? `, and ${name('接受修订', 'Accept changes')} takes tracked ones over`
      : '';
  const history = name('历史对话', 'Conversation history');
  return `If you are asked about this add-in, or for what was said on another day, the answer is here and not in the ${file}:
- What was said, done or changed on another day: you can't see it here. The person finds it under ${history}, in the ⋯ menu or the bar at the top of this pane. Say so when it is asked for and isn't in this conversation.
- Whether what is said here is kept: yes, on this computer only, until it hasn't been used for 90 days. ${history} has the switch to turn that off.
- Where it is sent: with each request, the words and the ${file} go to the person's own AI model, and nowhere else.
- To save a request and use it again: the star under that request. It is then on the first screen and in "+".
- To change the AI model, which is the person's own: the button with its name, at the top. ${name('模型设置', 'Model settings')} there sets one up.
- "+" beside the box attaches files or pasted text${more}.
- ${name('先问我', 'Ask first')} beside the box lists changes until the person applies them; ${name('自动编辑', 'Auto-edit')} applies them at once. ${name('撤销', 'Undo')} under an answer takes its changes back${accept}.`;
}

const ZH =
  /三桥|插件|加载项|侧边栏|(?:换|切换|设置|接入|连接)[^，。？]{0,6}模型|模型[^，。？]{0,4}(?:设置|切换|怎么换|怎么设)|密钥|(?:历史|以前|之前|上次|昨天)的?(?:对话|记录)|(?:对话|聊天)记录|(?:以前|之前|上次|上一次|上周|上个?月|昨天|前天|那天)[^，。？]{0,6}(?:聊|说[过的到]|问[过的到]|改了(?:什么|哪))|(?:要求|指令|提示词)[^，。？]{0,6}(?:存|收藏)|存[^，。？]{0,6}(?:要求|指令|提示词)|(?:对话|说的话?|内容|数据)[^，。？]{0,8}(?:保存|保留|留下|存在|发到|发给|上传|传到|泄露)|自动编辑|先问我/;
const EN =
  /\btriobridge\b|\badd-?in\b|\b(?:change|switch|swap|set up|connect)\b[^.?!]{0,16}\bmodels?\b|\bmodel settings\b|\b(?:earlier|previous|past|old|last|our)\b[^.?!]{0,16}\b(?:conversations?|chats?)\b|\bconversation history\b|\bwe (?:talk|chat|speak|discuss|spoke)(?:ed)?\b|\bwhat did (?:we|you|i) (?:do|change|say|ask|discuss|talk)\b|\bsave\b[^.?!]{0,16}\b(?:requests?|prompts?)\b|\b(?:keep|store|save|remember|record)\b[^.?!]{0,16}\bwhat (?:i|we)\b|\b(?:conversations?|chats?|data)\b[^.?!]{0,16}\b(?:kept|stored|saved|sent|private|uploaded|shared)\b|\bwhere (?:is|does|do) (?:it|this|my \w+)(?: \w+)? (?:sent|go)\b|\bauto-?edit\b|\bask first\b/i;
/**
 * Whether a question may be about the add-in, or about what was said on another day. A small model
 * looks for the answer in the file, unless it stands beside the question.
 */
export const asksAboutApp = (words: string): boolean => ZH.test(words) || EN.test(words);
/** Above what it has to say of itself, beside a question. */
export const aboutTitle = (file: 'deck' | 'workbook' | 'document'): string =>
  `ABOUT THIS ADD-IN, IF THE REQUEST IS ABOUT IT AND NOT ABOUT THE ${file.toUpperCase()}`;
