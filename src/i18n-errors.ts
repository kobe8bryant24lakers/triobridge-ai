import { getUiLanguage } from './i18n';
import { translateModelMessage } from './core/model-ui-messages';
import {
  HAS_OBJECTS,
  LOCKED,
  OTHER_DOCUMENT,
  PARAGRAPH_CHANGED,
  REFUSED,
} from './document/messages';
import { officeUiMessages } from './office/ui-messages';

const messages: Readonly<Record<string, string>> = {
  '请先选择模型服务。': 'Select a model service first.',
  '请填写所选服务的 API Key。': 'Enter the API key for this service.',
  '配置文件过大。': 'The configuration file is too large.',
  '服务地址或接口格式已更改，请填写新密钥；服务不需要密钥时，请选择「删除已保存的密钥」。':
    'The address or API format changed. Enter the new key. If the service needs none, choose “Remove saved key”.',
  '图表需要数字：写在要求里，例如“Q1 10、Q2 12、Q3 15”；或选中有数字的页；也可以用 + 添加文字或文件。':
    'A chart needs figures: write them in the request, such as “Q1 10, Q2 12, Q3 15”; or select a slide that has some; or add text or a file with +.',
  [OTHER_DOCUMENT]:
    'Another document is in front, so nothing was changed. Go back to the first one and try again.',
  [PARAGRAPH_CHANGED]: 'This text has changed in the meantime, so it was left alone.',
  [HAS_OBJECTS]:
    'There is a footnote, a picture or a field between these words, so they were left alone.',
  [LOCKED]: 'The document can’t be edited. Allow editing first, then try again.',
  [REFUSED]: 'Word didn’t accept this change.',
};

export function uiMessage(message: string): string {
  if (getUiLanguage() !== 'en') return message;
  if (Object.prototype.hasOwnProperty.call(messages, message)) return messages[message];
  if (Object.prototype.hasOwnProperty.call(officeUiMessages, message))
    return officeUiMessages[message];
  return translateModelMessage(message) ?? message;
}
