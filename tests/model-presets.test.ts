import { afterEach, describe, expect, it } from 'vitest';
import {
  automaticName,
  customFormatSuffix,
  LOCAL_SERVERS,
  MODEL_PRESETS,
  serviceDefaults,
  serviceOf,
} from '../src/core/model-presets';
import { emptyProfile } from '../src/core/profile-store';
import type { ModelApiFormat } from '../src/core/types';
import { setUiLanguage } from '../src/i18n';

afterEach(() => setUiLanguage('zh-CN'));

const saved = (baseUrl: string, apiFormat: ModelApiFormat = 'openai', model = 'some-model') => ({
  ...emptyProfile(),
  name: 'Saved',
  baseUrl,
  apiFormat,
  model,
});

describe('which service a model is on', () => {
  it('lists the services in the order the settings page shows them', () => {
    expect(MODEL_PRESETS.map(({ id }) => id)).toEqual([
      'deepseek',
      'qwen',
      'openai',
      'claude',
      'openrouter',
    ]);
  });

  it.each(MODEL_PRESETS.map((preset) => [preset.id, preset] as const))(
    'recognises %s by its address, whatever its model',
    (id, preset) => {
      expect(serviceOf(saved(preset.baseUrl, preset.apiFormat, preset.model))).toBe(id);
      expect(serviceOf(saved(preset.baseUrl, preset.apiFormat, 'another-model'))).toBe(id);
      expect(serviceOf(saved(preset.baseUrl + '/', preset.apiFormat))).toBe(id);
    },
  );

  it('recognises an address written another way', () => {
    expect(serviceOf(saved('https://api.openai.com/v1/chat/completions'))).toBe('openai');
    expect(serviceOf(saved('https://api.anthropic.com/v1', 'anthropic'))).toBe('claude');
    expect(serviceOf(saved('https://api.anthropic.com/v1/messages', 'anthropic'))).toBe('claude');
    // v0.17.4 stored a profile saved before formats existed without one: it is OpenAI's.
    expect(serviceOf({ ...saved('https://api.deepseek.com'), apiFormat: undefined })).toBe(
      'deepseek',
    );
  });

  it("does not take a service's address in another format for the service", () => {
    expect(serviceOf(saved('https://api.openai.com/v1', 'anthropic'))).toBe('custom');
    expect(serviceOf(saved('https://api.anthropic.com', 'openai'))).toBe('custom');
    expect(serviceOf(saved('https://api.deepseek.com/anthropic', 'anthropic'))).toBe('custom');
  });

  it.each([
    'http://127.0.0.1:11434/v1',
    'http://localhost:8001/v1',
    'http://[::1]:8080/v1',
    'https://localhost:8443/v1',
  ])('%s is a model on this computer, in either format', (baseUrl) => {
    expect(serviceOf(saved(baseUrl))).toBe('local');
    expect(serviceOf(saved(baseUrl, 'anthropic'))).toBe('local');
  });

  it('is another service for any other address, even one half typed', () => {
    for (const baseUrl of ['https://example.test/v1', '/model-proxy/v1', 'https://', 'exa', ''])
      expect(serviceOf(saved(baseUrl)), baseUrl).toBe('custom');
  });

  it('is none for a model not set up yet', () => {
    expect(serviceOf(emptyProfile())).toBe('');
  });

  it('names the format of a model on no known service, as the model menus do', () => {
    expect(customFormatSuffix(saved('https://example.test/v1'))).toBe(' · OpenAI 格式');
    expect(customFormatSuffix(saved('http://127.0.0.1:1/v1', 'anthropic'))).toBe(' · Claude 格式');
    for (const { baseUrl, apiFormat } of MODEL_PRESETS)
      expect(customFormatSuffix(saved(baseUrl, apiFormat))).toBe('');
  });
});

describe('what a model starts from', () => {
  it('takes its name, address, format and model from the service', () => {
    for (const { id, name, baseUrl, apiFormat, model } of MODEL_PRESETS)
      expect(serviceDefaults(id)).toEqual({ name, baseUrl, apiFormat, model });
    expect(serviceDefaults('local')).toEqual({
      name: '',
      baseUrl: 'http://127.0.0.1:11434/v1',
      apiFormat: 'openai',
      model: '',
    });
    expect(serviceDefaults('custom')).toEqual({
      name: '',
      baseUrl: '',
      apiFormat: 'openai',
      model: '',
    });
  });

  it('is named after its service, or its address, when no name is given', () => {
    for (const { name, baseUrl, apiFormat } of MODEL_PRESETS)
      expect(automaticName(saved(baseUrl, apiFormat))).toBe(name);
    expect(LOCAL_SERVERS.map((server) => automaticName(saved(server.baseUrl)))).toEqual([
      'Ollama',
      'LM Studio',
    ]);
    expect(automaticName(saved('http://localhost:11434/v1'))).toBe('Ollama');
    expect(automaticName(saved('http://127.0.0.1:8001/v1'))).toBe('本机模型');
    expect(automaticName(saved('https://models.example.test/v1'))).toBe('models.example.test');
    for (const baseUrl of ['', 'exa', '/model-proxy/v1'])
      expect(automaticName(saved(baseUrl)), baseUrl).toBe('');
    setUiLanguage('en');
    expect(automaticName(saved('http://127.0.0.1:8001/v1'))).toBe('Local model');
  });

  it('gets three minutes to answer: the models offered think first', () => {
    expect(emptyProfile().timeoutSeconds).toBe(180);
  });
});

describe('the services offered', () => {
  it('each has a secure address, the host it shows, and where its keys are made', () => {
    for (const { id, host, baseUrl, keyUrl, modelsUrl, model } of MODEL_PRESETS) {
      const url = new URL(baseUrl);
      expect(url.protocol, id).toBe('https:');
      expect(url.hostname, id).toBe(host);
      expect(new URL(keyUrl).protocol, id).toBe('https:');
      expect(new URL(modelsUrl).protocol, id).toBe('https:');
      expect(model.trim(), id).toBe(model);
      expect(model, id).not.toBe('');
    }
    expect(new Set(MODEL_PRESETS.map(({ baseUrl }) => baseUrl)).size).toBe(MODEL_PRESETS.length);
  });

  it('starts nobody on a model its service is about to retire', () => {
    const models = MODEL_PRESETS.map(({ model }) => model);
    // OpenAI shuts the first down on 2027-01-14; Alibaba Cloud retires the second on 2027-03-01.
    for (const retired of ['gpt-4.1-mini', 'qwen-plus']) expect(models).not.toContain(retired);
  });
});
