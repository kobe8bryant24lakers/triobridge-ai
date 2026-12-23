import { t } from '../i18n';
import { modelEndpoint } from '../../scripts/model-protocol.mjs';
import type { ModelApiFormat, ProfileDetails } from './types';

/** A model service the settings page offers, and what a new model on it starts from. */
export interface ModelPreset {
  id: string;
  name: string;
  /** Its address as the list shows it. */
  host: string;
  baseUrl: string;
  apiFormat: ModelApiFormat;
  model: string;
  /** Where its other models are listed, and where a key for it is made. */
  modelsUrl: string;
  keyUrl: string;
}

// Addresses, formats, default models and links checked against each provider's own
// documentation on 2026-12-22. The models are editable starting points, so this list has to
// follow the providers' retirement notices: OpenAI's earlier entry shuts down on 2027-01-14 and
// Alibaba Cloud's on 2027-03-01. OpenAI's is the replacement its notice names.
export const MODEL_PRESETS: readonly ModelPreset[] = [
  {
    id: 'deepseek',
    name: 'DeepSeek',
    host: 'api.deepseek.com',
    baseUrl: 'https://api.deepseek.com',
    apiFormat: 'openai',
    model: 'deepseek-flash',
    modelsUrl: 'https://api-docs.deepseek.com/quick_start/pricing/',
    keyUrl: 'https://platform.deepseek.com/api_keys',
  },
  {
    id: 'qwen',
    get name() {
      return t('通义千问（北京）', 'Qwen (Beijing)');
    },
    host: 'dashscope.aliyuncs.com',
    baseUrl: 'https://dashscope.aliyuncs.com/compatible-mode/v1',
    apiFormat: 'openai',
    model: 'qwen3.7-plus',
    modelsUrl: 'https://help.aliyun.com/zh/model-studio/models',
    keyUrl: 'https://bailian.console.aliyun.com/model/settings/api-key',
  },
  {
    id: 'openai',
    name: 'OpenAI',
    host: 'api.openai.com',
    baseUrl: 'https://api.openai.com/v1',
    apiFormat: 'openai',
    model: 'gpt-6-luna',
    modelsUrl: 'https://developers.openai.com/api/docs/models',
    keyUrl: 'https://platform.openai.com/api-keys',
  },
  {
    id: 'claude',
    name: 'Claude',
    host: 'api.anthropic.com',
    baseUrl: 'https://api.anthropic.com',
    apiFormat: 'anthropic',
    model: 'claude-opus-5-6',
    modelsUrl: 'https://platform.claude.com/docs/en/models/overview',
    keyUrl: 'https://platform.claude.com/keys/api-keys',
  },
  {
    id: 'openrouter',
    name: 'OpenRouter',
    host: 'openrouter.ai',
    baseUrl: 'https://openrouter.ai/api/v1',
    apiFormat: 'openai',
    model: 'openrouter/auto',
    modelsUrl: 'https://openrouter.ai/models',
    keyUrl: 'https://openrouter.ai/settings/keys',
  },
];

/** Local model servers and the address each listens on unless told otherwise. */
export const LOCAL_SERVERS: readonly { name: string; baseUrl: string }[] = [
  { name: 'Ollama', baseUrl: 'http://127.0.0.1:11434/v1' },
  { name: 'LM Studio', baseUrl: 'http://127.0.0.1:1234/v1' },
];

function endpointOf({ baseUrl, apiFormat }: Pick<ProfileDetails, 'baseUrl' | 'apiFormat'>) {
  try {
    return modelEndpoint(baseUrl, apiFormat);
  } catch {
    // An address still being typed.
    return undefined;
  }
}

/** The address's host, when it is a whole one. */
function urlOf(baseUrl: string): URL | undefined {
  try {
    return new URL(baseUrl);
  } catch {
    return undefined;
  }
}

const isLoopback = (url?: URL) =>
  Boolean(url && ['localhost', '127.0.0.1', '[::1]'].includes(url.hostname));

/** The known service at an address, in its own format. */
function presetAt(profile: Pick<ProfileDetails, 'baseUrl' | 'apiFormat'>) {
  const endpoint = endpointOf(profile);
  return (
    endpoint &&
    MODEL_PRESETS.find(
      (item) => item.apiFormat === (profile.apiFormat ?? 'openai') && endpointOf(item) === endpoint,
    )
  );
}

/**
 * The service a model is on: a preset's id when its requests go where that preset's do, in the
 * same format, whatever the model; 'local' for this computer; 'custom' for anywhere else; and
 * '' before a model is set up.
 */
export function serviceOf(profile: ProfileDetails): string {
  if (!profile.name && !profile.model) return '';
  const preset = presetAt(profile);
  if (preset) return preset.id;
  return isLoopback(urlOf(profile.baseUrl)) ? 'local' : 'custom';
}

/** What a model starts from when a service is chosen for it. */
export function serviceDefaults(
  service: string,
): Pick<ProfileDetails, 'name' | 'baseUrl' | 'apiFormat' | 'model'> {
  const preset = MODEL_PRESETS.find(({ id }) => id === service);
  if (preset) {
    const { name, baseUrl, apiFormat, model } = preset;
    return { name, baseUrl, apiFormat, model };
  }
  return {
    name: '',
    baseUrl: service === 'local' ? LOCAL_SERVERS[0].baseUrl : '',
    apiFormat: 'openai',
    model: '',
  };
}

/** The name a model gets when none is typed: its service's, or its address's host. */
export function automaticName(profile: Pick<ProfileDetails, 'baseUrl' | 'apiFormat'>): string {
  const preset = presetAt(profile);
  if (preset) return preset.name;
  const url = urlOf(profile.baseUrl);
  if (!url) return '';
  if (!isLoopback(url)) return url.hostname;
  const server = LOCAL_SERVERS.find((item) => new URL(item.baseUrl).port === url.port);
  return server?.name ?? t('本机模型', 'Local model');
}

export function customFormatSuffix(profile: ProfileDetails): string {
  if (!['local', 'custom'].includes(serviceOf(profile))) return '';
  return profile.apiFormat === 'anthropic'
    ? t(' · Claude 格式', ' · Claude format')
    : t(' · OpenAI 格式', ' · OpenAI format');
}
