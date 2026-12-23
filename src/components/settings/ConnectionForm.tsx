import { useEffect, useRef, useState, type ReactNode, type Ref, type RefObject } from 'react';
import { t } from '../../i18n';
import { uiMessage } from '../../i18n-errors';
import { completionUrl } from '../../core/model-client';
import { automaticName, LOCAL_SERVERS, MODEL_PRESETS } from '../../core/model-presets';
import type { ModelApiFormat, ModelProfile } from '../../core/types';
import { nativeWorkbench } from '../../offline/transport';
import { Button } from '../../ui/Button';
import { focusIsLost } from '../../ui/focus';
import { ChevronDown, LoaderCircle } from '../../ui/icons';
import { MessageBar } from '../../ui/MessageBar';
import { ServiceList } from './ServiceList';

/** What the settings page is opened to fix: the model's key, or any of its settings. */
export type SettingsFix = 'key' | 'settings';
export type SetupField = 'key' | 'address' | 'model';

export interface SettingsStatus {
  message: () => string;
  error?: boolean;
}

/** What a connection still needs, and the field to take the person to. */
export interface SetupProblem {
  field: SetupField;
  message: () => string;
}

/** The first thing missing from a connection, if any. `keyless` services may have no key. */
export function missingFrom(
  draft: ModelProfile,
  options: { keyless: boolean },
): SetupProblem | undefined {
  try {
    completionUrl(draft.baseUrl, draft.apiFormat);
  } catch (error) {
    return { field: 'address', message: () => uiMessage((error as Error).message) };
  }
  if (!draft.model.trim())
    return { field: 'model', message: () => t('请填写模型 ID。', 'Enter the model ID.') };
  if (!options.keyless && !draft.apiKey.trim())
    return { field: 'key', message: () => uiMessage('请填写所选服务的 API Key。') };
  return undefined;
}

/** Whether a service works without a key: one on this computer, or one we know nothing about. */
export const keyless = (service: string) => service === 'local' || service === 'custom';

/** A name inside Chinese text, set off by spaces only when it is in Latin letters. */
const named = (name: string) => (/^[\x20-\x7e]+$/.test(name) ? ` ${name} ` : name);

/** The key field's placeholder: which service's key to paste. */
export function keyPlaceholder(service: string): string {
  const preset = MODEL_PRESETS.find(({ id }) => id === service);
  return preset
    ? t(`粘贴${named(preset.name)}的 API Key`, `Paste your ${preset.name} key`)
    : t('粘贴所选服务的 API Key', 'Paste the service’s key');
}

/** Under the key: where one is made, or that the service may not need one. */
export function keyHelp(service: string): ReactNode {
  const preset = MODEL_PRESETS.find(({ id }) => id === service);
  if (!preset)
    return t('服务不需要密钥时可以留空。', 'Leave it empty if the service needs no key.');
  const host = new URL(preset.keyUrl).hostname;
  // The native window opens no pages: there the address is something to type into a browser.
  const page = nativeWorkbench() ? (
    host
  ) : (
    <a href={preset.keyUrl} target="_blank" rel="noreferrer">
      {host}
    </a>
  );
  return (
    <>
      {t('没有密钥？在 ', 'No key yet? Create one at ')}
      {page}
      {t(' 创建。', '.')}
    </>
  );
}

function ApiFormatField({
  value,
  onChange,
}: {
  value: ModelApiFormat;
  onChange: (format: ModelApiFormat) => void;
}) {
  return (
    <label>
      {t('接口格式', 'API format')}
      <select
        aria-label={t('接口格式', 'API format')}
        value={value}
        onChange={(event) => onChange(event.target.value as ModelApiFormat)}
        aria-describedby="model-endpoint"
      >
        <option value="openai">
          {t('OpenAI（Chat Completions）', 'OpenAI (Chat Completions)')}
        </option>
        <option value="anthropic">
          {t('Claude（Anthropic Messages）', 'Claude (Anthropic Messages)')}
        </option>
      </select>
    </label>
  );
}

/** Where requests will go, or what is wrong with the address so far. */
function Endpoint({ draft, moved }: { draft: ModelProfile; moved: string }) {
  let endpoint: string | undefined;
  let help = t(
    '填写基础地址或完整接口地址。',
    "Enter the service's base URL or a full endpoint URL.",
  );
  if (draft.baseUrl.trim()) {
    try {
      endpoint = completionUrl(draft.baseUrl, draft.apiFormat);
    } catch (error) {
      help = uiMessage((error as Error).message);
    }
  }
  return (
    <p className="field-help" id="model-endpoint">
      {endpoint ? (
        <>
          {t('请求发送至', 'Requests go to')} <span className="model-endpoint">{endpoint}</span>
          {endpoint.endsWith('/v1/messages/chat/completions') &&
            t(
              '。如需直接调用 /v1/messages，请在高级设置里选择 Claude 格式。',
              '. To call /v1/messages directly, choose the Claude format in Advanced settings.',
            )}
        </>
      ) : (
        help
      )}
      {moved && <span className="model-endpoint__moved">{moved}</span>}
    </p>
  );
}

export interface ConnectionFormProps {
  draft: ModelProfile;
  /** The service chosen for it; '' before one is. */
  service: string;
  /** The service a saved model is on; none for a new model. */
  saved?: string;
  /** The saved model has a key, which a new address leaves behind. */
  hasKey: boolean;
  disabled: boolean;
  testing: boolean;
  connectLabel: string;
  saving?: boolean;
  status?: SettingsStatus;
  /** A field to go to: something missing, or a key that was refused. A new object each time. */
  attention?: { field: SetupField };
  advanced: boolean;
  onAdvanced: (open: boolean) => void;
  /** The edition's own key field, with the given ref on its input. */
  renderKey: (inputRef: Ref<HTMLInputElement>) => ReactNode;
  /** After the fields, such as 保存后在三个应用中使用此模型. */
  options?: ReactNode;
  onService: (id: string) => void;
  onField: <K extends 'name' | 'baseUrl' | 'apiFormat' | 'model' | 'timeoutSeconds'>(
    key: K,
    value: ModelProfile[K],
  ) => void;
  onConnect: () => void;
  onSave: () => void;
  onCancel: () => void;
}

/**
 * Connects a model, in either edition: which service, then what that service needs. Everything
 * most people never change is in 高级设置.
 */
export function ConnectionForm({
  draft,
  service,
  saved,
  hasKey,
  disabled,
  testing,
  connectLabel,
  saving,
  status,
  attention,
  advanced,
  onAdvanced,
  renderKey,
  options,
  onService,
  onField,
  onConnect,
  onSave,
  onCancel,
}: ConnectionFormProps) {
  const key = useRef<HTMLInputElement>(null);
  const address = useRef<HTMLInputElement>(null);
  const model = useRef<HTMLInputElement>(null);
  const fields: Record<SetupField, RefObject<HTMLInputElement | null>> = { key, address, model };
  // A saved model shows its own service until another is asked for, or it is saved again.
  const [choosing, setChoosing] = useState(false);
  useEffect(() => setChoosing(false), [draft.id, saved]);
  useEffect(() => {
    if (status && !status.error) setChoosing(false);
  }, [status]);
  const own = saved !== undefined && !choosing;
  // A mouse or a finger goes from a row to its first empty field; the arrow keys stay on rows.
  const [pointed, setPointed] = useState<{ service: string }>();
  useEffect(() => {
    if (!pointed) return;
    const first = keyless(service) ? (service === 'local' ? 'model' : 'address') : 'key';
    fields[first].current?.focus();
    // Some browsers end a click on a row's words by focusing its button: back again after it.
    const frame = requestAnimationFrame(() => {
      if (document.activeElement?.matches('.service-row input')) fields[first].current?.focus();
    });
    return () => cancelAnimationFrame(frame);
  }, [pointed]);
  useEffect(() => {
    if (!attention) return;
    const field = fields[attention.field].current;
    field?.focus();
    if (attention.field === 'key') field?.select();
  }, [attention]);
  // The button pressed can't be used while its test runs, and some browsers drop the focus then.
  const connectButton = useRef<HTMLButtonElement>(null);
  const tested = useRef(false);
  useEffect(() => {
    if (tested.current && !testing && focusIsLost()) connectButton.current?.focus();
    tested.current = testing;
  }, [testing]);

  const preset = MODEL_PRESETS.find(({ id }) => id === service);
  const web = !nativeWorkbench();
  const modelField = (
    <>
      <label>
        {t('模型 ID', 'Model ID')}
        <input
          ref={model}
          required
          maxLength={200}
          value={draft.model}
          onChange={(event) => onField('model', event.target.value)}
          placeholder={t('填写服务提供的模型名称', 'As the service lists it')}
          spellCheck={false}
          autoComplete="off"
        />
      </label>
      {preset && (web || draft.model.trim() !== preset.model) && (
        <p className="field-help model-choice">
          {draft.model.trim() !== preset.model && (
            <button
              type="button"
              className="text-button"
              onClick={() => {
                onField('model', preset.model);
                // This button goes; the field it filled takes its place.
                model.current?.focus();
              }}
            >
              {t(`改用推荐的 ${preset.model}`, `Use the recommended ${preset.model}`)}
            </button>
          )}
          {web && (
            <a href={preset.modelsUrl} target="_blank" rel="noreferrer">
              {t('查看可用模型', 'See available models')}
            </a>
          )}
        </p>
      )}
    </>
  );
  const connect = (
    <Button ref={connectButton} type="submit" variant="primary" disabled={disabled}>
      {testing && <LoaderCircle size={16} className="spin" aria-hidden="true" />}
      {testing ? t('正在连接…', 'Connecting…') : connectLabel}
    </Button>
  );
  const cancel = testing && (
    <Button variant="subtle" onClick={onCancel}>
      {t('取消测试', 'Cancel test')}
    </Button>
  );
  const message = status && (
    <MessageBar intent={status.error ? 'error' : 'success'} className="settings-status">
      {status.message()}
    </MessageBar>
  );
  return (
    <form
      noValidate
      onSubmit={(event) => {
        event.preventDefault();
        if (!disabled) onConnect();
      }}
    >
      <ServiceList
        value={service}
        own={
          own
            ? {
                // Where a known service is; any other's address is in its field, just below.
                address: preset ? preset.host : '',
                onChange: () => setChoosing(true),
              }
            : undefined
        }
        focusChosen={choosing}
        disabled={disabled}
        onChoose={(id, pointedAt) => {
          onService(id);
          if (pointedAt) setPointed({ service: id });
        }}
      >
        <fieldset disabled={disabled}>
          {!preset && (
            <>
              {service === 'local' && (
                <div
                  className="local-servers"
                  role="group"
                  aria-label={t('常用的本机服务', 'Common local servers')}
                >
                  {LOCAL_SERVERS.map((server) => (
                    <button
                      key={server.name}
                      type="button"
                      className="ui-chip"
                      aria-pressed={draft.baseUrl.trim() === server.baseUrl}
                      onClick={() => onField('baseUrl', server.baseUrl)}
                    >
                      {server.name}
                    </button>
                  ))}
                </div>
              )}
              <label>
                API Base URL
                <input
                  ref={address}
                  required
                  aria-label="API Base URL"
                  value={draft.baseUrl}
                  onChange={(event) => onField('baseUrl', event.target.value)}
                  placeholder="https://api.example.com/v1"
                  spellCheck={false}
                  autoComplete="off"
                  aria-describedby="model-endpoint"
                />
              </label>
              <Endpoint
                draft={draft}
                moved={
                  hasKey
                    ? t(
                        '更换地址或接口格式后，需要重新填写密钥。',
                        'After a change of address or format, enter the key again.',
                      )
                    : ''
                }
              />
              {modelField}
            </>
          )}
          {renderKey(key)}
          {options}
        </fieldset>
        {!advanced && message}
        <div className="button-row">
          {!advanced && connect}
          {!advanced && cancel}
          <Button
            variant="subtle"
            className="advanced-toggle"
            aria-label={t('高级设置', 'Advanced settings')}
            aria-expanded={advanced}
            aria-controls="advanced-model-settings"
            onClick={() => onAdvanced(!advanced)}
          >
            {t('高级设置', 'Advanced')}
            <ChevronDown size={16} />
          </Button>
        </div>
        {advanced && (
          <>
            <fieldset
              id="advanced-model-settings"
              className="advanced-settings"
              disabled={disabled}
            >
              {preset ? (
                modelField
              ) : (
                <ApiFormatField
                  value={draft.apiFormat ?? 'openai'}
                  onChange={(value) => onField('apiFormat', value)}
                />
              )}
              <label>
                {t('服务名称', 'Service name')}
                <input
                  maxLength={100}
                  value={draft.name}
                  onChange={(event) => onField('name', event.target.value)}
                  placeholder={
                    automaticName(draft) || t('例如：我的模型服务', 'Example: My model service')
                  }
                  autoComplete="off"
                />
              </label>
              <label>
                {t('请求超时（秒）', 'Request timeout (seconds)')}
                <input
                  type="number"
                  required
                  min={5}
                  max={300}
                  step={1}
                  value={Number.isNaN(draft.timeoutSeconds) ? '' : draft.timeoutSeconds}
                  onChange={(event) => onField('timeoutSeconds', event.target.valueAsNumber)}
                />
              </label>
            </fieldset>
            {message}
            <div className="button-row">
              {connect}
              {cancel}
              <Button variant="secondary" disabled={disabled} onClick={onSave}>
                {saving ? t('正在保存…', 'Saving…') : t('仅保存配置', 'Save settings only')}
              </Button>
            </div>
          </>
        )}
        <p className="field-help">
          {preset
            ? t(
                `连接时用 ${draft.model.trim() || preset.model} 发一句测试文字，可能产生少量费用。`,
                `Connecting sends one short test message to ${draft.model.trim() || preset.model}. A small charge may apply.`,
              )
            : service === 'local'
              ? t(
                  '连接时向本机的模型发一句测试文字。',
                  'Connecting sends one short test message to the model on this computer.',
                )
              : t(
                  '连接时发一句测试文字，可能产生少量费用。',
                  'Connecting sends one short test message. A small charge may apply.',
                )}
        </p>
      </ServiceList>
      {/* Before a service is chosen there is no open row to say it in. */}
      {!service && message}
    </form>
  );
}
