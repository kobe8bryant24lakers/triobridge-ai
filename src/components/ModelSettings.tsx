import { t } from '../i18n';
import { uiMessage } from '../i18n-errors';
import { useEffect, useRef, useState, type ReactNode } from 'react';
import { Download, KeyRound, Plus, Trash2, Upload } from '../ui/icons';
import {
  emptyProfile,
  exportProfiles,
  importProfiles,
  type LocalProfileState,
  type ProfileState,
  type SharedProfileState,
  type SharedModelActions,
} from '../core/profile-store';
import { testConnection, validateProfile } from '../core/model-client';
import {
  automaticName,
  customFormatSuffix,
  serviceDefaults,
  serviceOf,
} from '../core/model-presets';
import { officeError } from '../office/bridge';
import { MessageBar } from '../ui/MessageBar';
import { ApiKeyField } from './settings/ApiKeyField';
import {
  ConnectionForm,
  keyHelp,
  keyless,
  keyPlaceholder,
  missingFrom,
  type SettingsFix,
  type SettingsStatus,
  type SetupField,
} from './settings/ConnectionForm';
import type {
  ModelProfile,
  ProfileDetails,
  RuntimeModelProfile,
  SharedModelProfile,
} from '../core/types';

function sharedDraft(profile?: SharedModelProfile): ModelProfile {
  const blank = emptyProfile();
  if (!profile) return blank;
  return {
    id: profile.id,
    name: profile.name,
    baseUrl: profile.baseUrl,
    apiFormat: profile.apiFormat ?? 'openai',
    model: profile.model,
    timeoutSeconds: profile.timeoutSeconds,
    apiKey: '',
    rememberKey: false,
  };
}

/** The main button: where a connection that works leads. */
function connectLabel(fix: SettingsFix | undefined, first: boolean): string {
  if (fix) return t('连接并返回', 'Connect and go back');
  if (first) return t('连接并开始', 'Connect and start');
  return t('连接并保存', 'Connect and save');
}

/** The model service refused the key, rather than this computer's shared service refusing us. */
function refusedKey(error: unknown): boolean {
  const { status, code } = (error ?? {}) as { status?: number; code?: string };
  return status === 401 && code !== 'local_auth';
}

const KEY_REFUSED = () =>
  t(
    'API Key 无效或已过期，请核对后重新粘贴。',
    'The API key is invalid or has expired. Check it and paste it again.',
  );

interface Props {
  state: ProfileState;
  onSave: (state: LocalProfileState) => void;
  sharedActions?: SharedModelActions;
  /** What the page was opened to fix, from a card that couldn't run. */
  fix?: SettingsFix;
  /** The first model, or the one being fixed, connected: back to the workspace. */
  onConnected?: () => void;
}

/** One part of the page under its heading, set off by a 1px line. */
function SettingsSection({
  id,
  title,
  children,
}: {
  id: string;
  title: string;
  children: ReactNode;
}) {
  return (
    <section className="settings-section" aria-labelledby={id}>
      <h2 id={id}>{title}</h2>
      {children}
    </section>
  );
}

/** A new model starts with a question; a saved one is already an answer to it. */
const connectionTitle = (saved: boolean) =>
  saved ? t('连接', 'Connection') : t('你用哪家的模型？', 'Whose model do you use?');

/** What the last export or deletion did, beside the button that did it. */
function Managed({ status }: { status?: SettingsStatus }) {
  return (
    status && (
      <MessageBar intent={status.error ? 'error' : 'success'} className="settings-status">
        {status.message()}
      </MessageBar>
    )
  );
}

function downloadProfiles(profiles: RuntimeModelProfile[]) {
  const url = URL.createObjectURL(
    new Blob([exportProfiles(profiles)], { type: 'application/json' }),
  );
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = 'triobridge-models.json';
  anchor.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** The page's h1. The header shows the title, so it is for screen readers and focus. */
function SettingsHeading() {
  return (
    <h1 id="page-title-settings" className="sr-only" tabIndex={-1}>
      {t('模型设置', 'Model settings')}
    </h1>
  );
}

export function ModelSettings({ state, onSave, sharedActions, fix, onConnected }: Props) {
  if (state.mode === 'checking')
    return (
      <section className="settings-page" aria-labelledby="page-title-settings">
        <SettingsHeading />
        <p role="status">{t('正在检查共享配置…', 'Checking shared settings…')}</p>
      </section>
    );
  if (state.mode === 'shared')
    return (
      <SharedModelSettings
        state={state}
        actions={sharedActions}
        fix={fix}
        onConnected={onConnected}
      />
    );
  return <LocalModelSettings state={state} onSave={onSave} fix={fix} onConnected={onConnected} />;
}

function LocalModelSettings({
  state,
  onSave,
  fix,
  onConnected,
}: {
  state: LocalProfileState;
  onSave: (state: LocalProfileState) => void;
  fix?: SettingsFix;
  onConnected?: () => void;
}) {
  const [draft, setDraft] = useState<ModelProfile>(() => ({
    ...(state.profiles.find((p) => p.id === state.activeId) || emptyProfile()),
  }));
  const [status, setStatus] = useState<SettingsStatus>();
  // What the last export or deletion did, said beside its button.
  const [managed, setManaged] = useState<SettingsStatus>();
  const [service, setService] = useState(() => serviceOf(draft));
  const [advanced, setAdvanced] = useState(fix === 'settings');
  const [attention, setAttention] = useState<{ field: SetupField } | undefined>(() =>
    fix === 'key' ? { field: 'key' } : undefined,
  );
  const [testing, setTesting] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const controller = useRef<AbortController | null>(null);
  const fileInput = useRef<HTMLInputElement>(null);
  useEffect(
    () => () => {
      controller.current?.abort();
    },
    [],
  );
  const savedProfile = state.profiles.find((p) => p.id === draft.id);
  const first = state.profiles.length === 0;
  function settled() {
    setStatus(undefined);
    setManaged(undefined);
    setDeleting(false);
  }
  function selectProfile(profile: ModelProfile) {
    setDraft({ ...profile });
    setService(serviceOf(profile));
    setAdvanced(false);
    settled();
  }
  function selectService(id: string) {
    setService(id);
    setAdvanced(false);
    settled();
    // The saved model's own service brings its settings back, and 其他兼容服务 starts from
    // them, so an address can be edited. Any other service starts afresh: a key belongs to
    // one service and is never carried to another.
    const own = savedProfile && (id === serviceOf(savedProfile) || id === 'custom');
    setDraft((p) =>
      own ? { ...savedProfile } : { ...p, ...serviceDefaults(id), apiKey: '', rememberKey: false },
    );
  }
  function field<K extends keyof ModelProfile>(key: K, value: ModelProfile[K]) {
    const destination = key === 'baseUrl' || key === 'apiFormat';
    setDraft((p) => ({
      ...p,
      [key]: value,
      ...(destination && value !== p[key] ? { apiKey: '', rememberKey: false } : {}),
    }));
    settled();
  }
  /** The profile to store, or nothing, with the page saying what it still needs. */
  function completeProfile(): ModelProfile | undefined {
    const problem = missingFrom(draft, { keyless: keyless(service) });
    if (problem) {
      setStatus({ message: problem.message, error: true });
      setAttention({ field: problem.field });
      return undefined;
    }
    const profile = {
      ...draft,
      name: draft.name.trim() || automaticName(draft),
      baseUrl: draft.baseUrl.trim(),
      model: draft.model.trim(),
      apiKey: draft.apiKey.trim(),
    };
    validateProfile(profile);
    return profile;
  }
  function persist(profile: ModelProfile) {
    onSave({
      profiles: savedProfile
        ? state.profiles.map((p) => (p.id === profile.id ? profile : p))
        : [...state.profiles, profile],
      activeId: profile.id,
    });
    setDraft(profile);
  }
  function save() {
    settled();
    try {
      const profile = completeProfile();
      if (!profile) return;
      persist(profile);
      setStatus({
        message: () =>
          t(
            '模型配置已保存，可返回工作台开始使用。',
            'Model settings saved. Return to the workspace to use this model.',
          ),
      });
    } catch (error) {
      setStatus({ message: () => uiMessage(officeError(error)), error: true });
    }
  }
  async function connect() {
    if (controller.current) return;
    settled();
    let profile: ModelProfile | undefined;
    try {
      profile = completeProfile();
    } catch (error) {
      setStatus({ message: () => uiMessage(officeError(error)), error: true });
    }
    if (!profile) return;
    const abort = new AbortController();
    controller.current = abort;
    setTesting(true);
    try {
      const result = await testConnection(profile, abort.signal);
      if (abort.signal.aborted) return;
      persist(profile);
      if (!result.warning && (first || fix) && onConnected) {
        onConnected();
        return;
      }
      setStatus({
        message: () =>
          result.warning
            ? t('连接成功，配置已保存。', 'Connected and saved. ') + uiMessage(result.warning)
            : t(
                '连接成功，配置已保存。返回工作台即可使用。',
                'Connected and saved. Return to the workspace to use this model.',
              ),
      });
    } catch (error) {
      const refused = refusedKey(error);
      setStatus({
        message: refused ? KEY_REFUSED : () => uiMessage(officeError(error)),
        error: true,
      });
      if (refused) setAttention({ field: 'key' });
    } finally {
      setTesting(false);
      controller.current = null;
    }
  }
  function remove() {
    try {
      const profiles = state.profiles.filter((p) => p.id !== draft.id);
      onSave({
        profiles,
        activeId: state.activeId === draft.id ? profiles[0]?.id || '' : state.activeId,
      });
      selectProfile(profiles[0] || emptyProfile());
      setManaged({
        message: () => t('模型及保存的密钥已删除。', 'The model and its saved key were deleted.'),
      });
    } catch (error) {
      setManaged({ message: () => uiMessage(officeError(error)), error: true });
    }
  }
  async function importFile(file?: File) {
    if (!file) return;
    settled();
    try {
      if (file.size > 100_000) throw new Error('配置文件过大。');
      const profiles = importProfiles(await file.text());
      onSave({
        profiles: [...state.profiles, ...profiles],
        activeId: state.activeId || profiles[0].id,
      });
      selectProfile(profiles[0]);
      setStatus({
        message: () =>
          t(
            `已导入 ${profiles.length} 个模型配置，请补充 API Key。`,
            `Imported model profiles: ${profiles.length}. Add any required API keys.`,
          ),
      });
    } catch (error) {
      setManaged({ message: () => uiMessage(officeError(error)), error: true });
    }
  }
  function download() {
    downloadProfiles(state.profiles);
    setManaged({
      message: () => t('已导出配置，不包含 API Key。', 'Settings exported without API keys.'),
    });
  }
  return (
    <section className="settings-page" aria-labelledby="page-title-settings">
      <SettingsHeading />
      <p className="model-scope-note">
        {t(
          '仅此应用 · 配置不会自动同步到其他 Office 应用。',
          'This app only · These settings do not sync to other Office apps.',
        )}
      </p>
      {state.profiles.length > 0 && (
        <SettingsSection id="settings-models" title={t('模型', 'Models')}>
          <div className="settings-toolbar">
            <label className="grow">
              {t('已保存的模型', 'Saved models')}
              <select
                value={savedProfile ? draft.id : ''}
                disabled={testing}
                onChange={(e) => {
                  selectProfile(state.profiles.find((p) => p.id === e.target.value)!);
                }}
              >
                <option value="" disabled>
                  {t('新模型配置', 'New model profile')}
                </option>
                {state.profiles.map((p) => (
                  <option key={p.id} value={p.id}>
                    {p.name}
                    {customFormatSuffix(p)}
                    {p.id === state.activeId ? t(' · 当前使用', ' · active') : ''}
                  </option>
                ))}
              </select>
            </label>
            <button
              className="secondary"
              disabled={testing}
              onClick={() => {
                selectProfile(emptyProfile());
              }}
            >
              <Plus size={17} />
              {t('新增', 'Add')}
            </button>
          </div>
        </SettingsSection>
      )}
      <SettingsSection id="settings-connection" title={connectionTitle(Boolean(savedProfile))}>
        <ConnectionForm
          draft={draft}
          service={service}
          saved={savedProfile && serviceOf(savedProfile)}
          hasKey={Boolean(savedProfile?.apiKey)}
          disabled={testing}
          testing={testing}
          connectLabel={connectLabel(fix, first)}
          status={status}
          attention={attention}
          advanced={advanced}
          onAdvanced={setAdvanced}
          renderKey={(inputRef) => (
            <>
              <ApiKeyField
                key={draft.id}
                id="model-api-key"
                label="API Key"
                help={keyHelp(service)}
                placeholder={keyPlaceholder(service)}
                value={draft.apiKey}
                disabled={testing}
                onChange={(value) => field('apiKey', value)}
                inputRef={inputRef}
              />
              <label className="checkbox-label">
                <input
                  type="checkbox"
                  checked={draft.rememberKey}
                  onChange={(e) => field('rememberKey', e.target.checked)}
                />
                {t('在本机记住 API Key', 'Remember the API key on this device')}
              </label>
              <p className="field-help">
                {t(
                  '默认仅当前会话有效。勾选后会明文保存在此 Office / 浏览器中。',
                  'By default, the key lasts only for this session. If selected, this Office app or browser saves it in plain text.',
                )}
              </p>
            </>
          )}
          onService={selectService}
          onField={field}
          onConnect={() => void connect()}
          onSave={save}
          onCancel={() => controller.current?.abort()}
        />
      </SettingsSection>
      <SettingsSection id="settings-manage" title={t('配置管理', 'Manage settings')}>
        <div className="button-row">
          <button
            className="text-button"
            onClick={download}
            disabled={!state.profiles.length || testing}
          >
            <Download size={16} />
            {t('导出配置', 'Export settings')}
          </button>
          <button
            className="text-button"
            disabled={testing}
            onClick={() => fileInput.current?.click()}
          >
            <Upload size={16} />
            {t('导入配置', 'Import settings')}
          </button>
          <input
            aria-label={t('导入模型配置文件', 'Import a model settings file')}
            className="visually-hidden"
            type="file"
            accept="application/json,.json"
            ref={fileInput}
            onChange={(e) => {
              void importFile(e.target.files?.[0]);
              e.target.value = '';
            }}
          />
        </div>
        <p className="field-help">
          {t(
            'Office 各应用可能隔离存储。导出后可在另一应用导入，密钥需重新填写。',
            'Office apps may store settings separately. Export them here, import them in the other app, then enter the key again.',
          )}
        </p>
        <Managed status={managed} />
        {savedProfile && (
          <div className="delete-area">
            {deleting ? (
              <>
                <p>
                  {t(
                    `删除「${draft.name}」及其保存的密钥？`,
                    `Delete “${draft.name}” and its saved key?`,
                  )}
                </p>
                <div className="button-row">
                  <button className="danger" onClick={remove}>
                    {t('确认删除模型', 'Confirm deletion')}
                  </button>
                  <button className="secondary" onClick={() => setDeleting(false)}>
                    {t('取消', 'Cancel')}
                  </button>
                </div>
              </>
            ) : (
              <button
                className="text-button danger-text"
                disabled={testing}
                onClick={() => setDeleting(true)}
              >
                <Trash2 size={16} />
                {t('删除此模型', 'Delete this model')}
              </button>
            )}
          </div>
        )}
      </SettingsSection>
    </section>
  );
}

/** What happens to a model's saved key: it stays, or is replaced or removed on purpose. */
type KeyChoice = 'keep' | 'replace' | 'remove';

function SharedModelSettings({
  state,
  actions,
  fix,
  onConnected,
}: {
  state: SharedProfileState;
  actions?: SharedModelActions;
  fix?: SettingsFix;
  onConnected?: () => void;
}) {
  const initial =
    state.profiles.find((profile) => profile.id === state.activeId) ?? state.profiles[0];
  const [draft, setDraft] = useState(() => sharedDraft(initial));
  // The model as this page last read it: what the draft is compared with, and goes back to.
  const [baseline, setBaseline] = useState<{ revision: number; profile?: SharedModelProfile }>(
    () => ({ revision: state.revision, profile: initial }),
  );
  const [service, setService] = useState(() => serviceOf(sharedDraft(initial)));
  const [advanced, setAdvanced] = useState(fix === 'settings');
  const [attention, setAttention] = useState<{ field: SetupField } | undefined>(() =>
    fix === 'key' ? { field: 'key' } : undefined,
  );
  const [keyChoice, setKeyChoice] = useState<KeyChoice>(
    initial?.hasKey && fix !== 'key' ? 'keep' : 'replace',
  );
  const [activate, setActivate] = useState(!initial || initial.id === state.activeId);
  // Opened for a new key, the draft already differs: an update from another app must not undo it.
  const [dirty, setDirty] = useState(fix === 'key');
  const [busy, setBusy] = useState<
    'save' | 'connect' | 'delete' | 'import' | 'migrate' | 'legacy' | 'refresh' | null
  >(null);
  const [legacyProfiles, setLegacyProfiles] = useState<
    (ProfileDetails & { hasKey: boolean })[] | null
  >(null);
  const [selectedLegacyIds, setSelectedLegacyIds] = useState<string[]>([]);
  const [status, setStatus] = useState<SettingsStatus>();
  const [managed, setManaged] = useState<SettingsStatus>();
  const [conflict, setConflict] = useState(false);
  const [deleting, setDeleting] = useState(false);
  const controller = useRef<AbortController | null>(null);
  const fileInput = useRef<HTMLInputElement>(null);
  const offline = state.connection !== 'ready' || !actions;
  const existing = state.profiles.some((profile) => profile.id === draft.id);
  const first = state.profiles.length === 0;
  const changedElsewhere = state.revision > baseline.revision;
  const blocked = offline || !!busy;
  const savedProfile = existing ? baseline.profile : undefined;
  const hasKey = Boolean(savedProfile?.hasKey);
  // A saved key belongs to its address and format.
  const canKeep =
    hasKey &&
    draft.baseUrl === savedProfile?.baseUrl &&
    draft.apiFormat === (savedProfile?.apiFormat ?? 'openai');

  useEffect(() => () => controller.current?.abort(), []);

  function settled() {
    setStatus(undefined);
    setManaged(undefined);
    setDeleting(false);
  }

  function loadDraft(profile: SharedModelProfile | undefined, next: SharedProfileState) {
    const value = sharedDraft(profile);
    setDraft(value);
    setBaseline({ revision: next.revision, profile });
    setService(serviceOf(value));
    setAdvanced(false);
    setKeyChoice(profile?.hasKey ? 'keep' : 'replace');
    setActivate(!profile || profile.id === next.activeId);
    setDirty(false);
    setConflict(false);
    settled();
  }

  // A poll may update the catalog, but never replace an unsaved draft or its revision.
  useEffect(() => {
    if (state.revision <= baseline.revision || dirty || busy) return;
    loadDraft(
      state.profiles.find((profile) => profile.id === draft.id) ??
        state.profiles.find((profile) => profile.id === state.activeId),
      state,
    );
  }, [state.revision, baseline.revision, dirty, busy]);

  function field<K extends keyof ModelProfile>(key: K, value: ModelProfile[K]) {
    const destination = key === 'baseUrl' || key === 'apiFormat';
    setDraft((current) => ({
      ...current,
      [key]: value,
      ...(destination && value !== current[key] ? { apiKey: '' } : {}),
    }));
    if (destination) setKeyChoice((current) => (current === 'remove' ? 'remove' : 'replace'));
    setDirty(true);
    settled();
  }

  function selectService(id: string) {
    setService(id);
    setAdvanced(false);
    setDirty(true);
    settled();
    // As in the other edition: the saved model's own service brings its settings back, its key
    // included; any other starts afresh.
    if (savedProfile && (id === serviceOf(savedProfile) || id === 'custom')) {
      setDraft(sharedDraft(savedProfile));
      setKeyChoice(savedProfile.hasKey ? 'keep' : 'replace');
      return;
    }
    setDraft((current) => ({ ...current, ...serviceDefaults(id), apiKey: '' }));
    setKeyChoice(id === 'local' ? 'remove' : 'replace');
  }

  async function run(
    kind: NonNullable<typeof busy>,
    operation: (signal: AbortSignal) => Promise<SharedProfileState>,
    success: (next: SharedProfileState) => void,
  ) {
    if (controller.current || !actions || (offline && kind !== 'refresh')) return;
    const abort = new AbortController();
    controller.current = abort;
    setBusy(kind);
    settled();
    try {
      const next = await operation(abort.signal);
      if (!abort.signal.aborted) success(next);
    } catch (error) {
      if ((error as { status?: number })?.status === 409) {
        setConflict(true);
        setStatus({
          message: () =>
            t(
              '其他应用已更新配置。你的修改仍在，请重新载入最新配置后核对。',
              'Another app updated the settings. Your edits are still here. Reload the latest settings and review them.',
            ),
          error: true,
        });
      } else {
        const refused = kind === 'connect' && refusedKey(error);
        (kind === 'delete' ? setManaged : setStatus)({
          message: refused ? KEY_REFUSED : () => uiMessage(officeError(error)),
          error: true,
        });
        // A key that was kept has no field to go to until it is to be replaced.
        if (refused) {
          setKeyChoice('replace');
          setAttention({ field: 'key' });
        }
      }
    } finally {
      controller.current = null;
      setBusy(null);
    }
  }

  function save(test: boolean) {
    if (!actions || blocked) return;
    settled();
    try {
      const problem = missingFrom(draft, {
        // With a saved key, what happens to it is asked for below.
        keyless: hasKey || keyless(service),
      });
      if (problem) {
        setStatus({ message: problem.message, error: true });
        setAttention({ field: problem.field });
        return;
      }
      const profile = {
        id: draft.id,
        name: draft.name.trim() || automaticName(draft),
        baseUrl: draft.baseUrl.trim(),
        apiFormat: draft.apiFormat ?? 'openai',
        model: draft.model.trim(),
        timeoutSeconds: draft.timeoutSeconds,
      };
      const value = draft.apiKey.trim();
      validateProfile({ ...profile, apiKey: value, rememberKey: false });
      if (hasKey && keyChoice === 'keep' && !canKeep)
        throw new Error(
          '服务地址或接口格式已更改，请填写新密钥；服务不需要密钥时，请选择「删除已保存的密钥」。',
        );
      if (hasKey && keyChoice === 'replace' && !value) {
        setStatus({
          message: () =>
            t(
              '请填写新密钥；服务不需要密钥时，请选择「删除已保存的密钥」。',
              'Enter the new key. If the service needs none, choose “Remove saved key”.',
            ),
          error: true,
        });
        setAttention({ field: 'key' });
        return;
      }
      // A model with no saved key gets the one in the field, or none.
      const action = hasKey ? keyChoice : value ? 'replace' : 'remove';
      const credential = action === 'replace' ? { action: 'replace' as const, value } : { action };
      void run(
        test ? 'connect' : 'save',
        (signal) =>
          actions.upsert(
            {
              expectedRevision: baseline.revision,
              profile,
              credential,
              activate,
              testConnection: test,
            },
            signal,
          ),
        (next) => {
          loadDraft(
            next.profiles.find((item) => item.id === profile.id),
            next,
          );
          if (test && !next.warning && (first || fix) && onConnected) {
            onConnected();
            return;
          }
          setStatus({
            message: () =>
              [
                test
                  ? t(
                      '连接成功，配置已在三个应用间共享。',
                      'Connected. These settings are now shared across all three apps.',
                    )
                  : t('共享配置已保存。', 'Shared settings saved.'),
                next.warning && uiMessage(next.warning),
              ]
                .filter(Boolean)
                .join(' '),
          });
        },
      );
    } catch (error) {
      setStatus({ message: () => uiMessage(officeError(error)), error: true });
    }
  }

  function refreshDraft() {
    if (!actions) return;
    void run(
      'refresh',
      (signal) => actions.refresh(signal),
      (next) => {
        loadDraft(
          next.profiles.find((profile) => profile.id === draft.id) ??
            next.profiles.find((profile) => profile.id === next.activeId),
          next,
        );
        setStatus({
          message: () => t('已载入最新共享配置。', 'Loaded the latest shared settings.'),
        });
      },
    );
  }

  function reconnect() {
    if (!actions) return;
    void run(
      'refresh',
      (signal) => actions.refresh(signal),
      (next) => {
        if (!dirty)
          loadDraft(
            next.profiles.find((profile) => profile.id === draft.id),
            next,
          );
        setStatus({
          message: () =>
            t(
              '已重新读取共享配置。草稿仍可编辑。',
              'Shared settings refreshed. You can continue editing your draft.',
            ),
        });
      },
    );
  }

  async function chooseLegacyProfiles() {
    if (!actions || blocked || controller.current) return;
    setBusy('legacy');
    setStatus(undefined);
    try {
      const profiles = await actions.listLegacyProfiles();
      setLegacyProfiles(profiles);
      setSelectedLegacyIds([]);
    } catch (error) {
      setStatus({ message: () => uiMessage(officeError(error)), error: true });
    } finally {
      setBusy(null);
    }
  }

  async function importFile(file?: File) {
    if (!file || !actions || blocked) return;
    const revision = state.revision;
    try {
      if (file.size > 100_000) throw new Error('配置文件过大。');
      const profiles = importProfiles(await file.text());
      const items = profiles.map(({ id, name, baseUrl, apiFormat, model, timeoutSeconds }) => ({
        profile: { id, name, baseUrl, apiFormat, model, timeoutSeconds },
        credential: { action: 'remove' as const },
      }));
      void run(
        'import',
        (signal) => actions.importProfiles({ expectedRevision: revision, profiles: items }, signal),
        (next) => {
          loadDraft(
            next.profiles.find((profile) => profile.id === items[0].profile.id),
            next,
          );
          setStatus({
            message: () =>
              t(
                `已导入 ${items.length} 个共享配置，请分别补充密钥。`,
                `Imported shared profiles: ${items.length}. Add any required keys for each profile.`,
              ),
          });
        },
      );
    } catch (error) {
      setManaged({ message: () => uiMessage(officeError(error)), error: true });
    }
  }

  function download() {
    downloadProfiles(state.profiles);
    setManaged({
      message: () => t('已导出配置，不包含 API Key。', 'Settings exported without API keys.'),
    });
  }

  return (
    <section className="settings-page" aria-labelledby="page-title-settings">
      <SettingsHeading />
      <p className="model-scope-note">
        <strong>{t('本机共享', 'Shared on this device')}</strong>{' '}
        {t(
          '· 切换当前模型后，其他 Office 应用也会同步切换。',
          '· Switching the active model also switches it in your other Office apps.',
        )}
      </p>
      {offline && (
        <div className="notice error" role="alert">
          {t(
            '暂时无法读取共享配置。草稿已保留，可重新连接后保存。',
            'Shared settings are unavailable. Your draft is still here. Reconnect to save it.',
          )}
          <button
            type="button"
            className="text-button"
            disabled={!!busy || !actions}
            onClick={reconnect}
          >
            {t('重新连接', 'Reconnect')}
          </button>
        </div>
      )}
      {(conflict || (changedElsewhere && dirty)) && (
        <div className="notice warning shared-conflict" role="alert">
          <p>
            {t(
              '其他应用已更新配置。当前草稿已保留，重新载入会放弃未保存的修改。',
              'Another app updated the settings. Your draft is still here. Reloading will discard unsaved changes.',
            )}
          </p>
          <button type="button" className="text-button" disabled={blocked} onClick={refreshDraft}>
            {t('放弃修改并载入最新配置', 'Discard edits and load latest settings')}
          </button>
        </div>
      )}
      {state.legacyAvailable && (
        <div className="shared-migration">
          <h2>{t('此应用还有旧配置', 'This app has older model settings')}</h2>
          <p className="field-help">
            {t(
              '选择需要共享的模型。所选配置全部迁移成功后才移除旧副本；未选配置继续留在此应用。',
              'Choose which models to share. Local copies are removed after all selected profiles migrate successfully. Unselected profiles stay in this app.',
            )}
          </p>
          {legacyProfiles ? (
            <>
              <fieldset className="legacy-model-options" disabled={blocked}>
                <legend>{t('选择要迁移的模型', 'Choose models to migrate')}</legend>
                {legacyProfiles.map((profile) => (
                  <label className="checkbox-label legacy-model-option" key={profile.id}>
                    <input
                      type="checkbox"
                      checked={selectedLegacyIds.includes(profile.id)}
                      onChange={(event) =>
                        setSelectedLegacyIds((ids) =>
                          event.target.checked
                            ? [...ids, profile.id]
                            : ids.filter((id) => id !== profile.id),
                        )
                      }
                    />
                    <span>
                      <strong>{profile.name}</strong>
                      <span>
                        {profile.model} ·{' '}
                        {profile.hasKey
                          ? t('已保存密钥', 'Key saved')
                          : t('未保存密钥', 'No key saved')}
                      </span>
                      <span>{profile.baseUrl}</span>
                    </span>
                  </label>
                ))}
                {!legacyProfiles.length && (
                  <p className="field-help">
                    {t('没有可迁移的配置。', 'No profiles are available to migrate.')}
                  </p>
                )}
              </fieldset>
              <div className="button-row">
                <button
                  type="button"
                  className="secondary"
                  disabled={blocked || !selectedLegacyIds.length}
                  onClick={() => {
                    if (!actions) return;
                    void run(
                      'migrate',
                      (signal) => actions.migrateLocal(state.revision, selectedLegacyIds, signal),
                      (next) => {
                        loadDraft(
                          next.profiles.find((profile) => profile.id === next.activeId),
                          next,
                        );
                        setLegacyProfiles(null);
                        setSelectedLegacyIds([]);
                        setStatus({
                          message: () =>
                            next.warning
                              ? uiMessage(next.warning)
                              : t(
                                  '所选配置已迁移，现在可在三个应用中使用。',
                                  'Selected profiles migrated. They are now available in all three apps.',
                                ),
                        });
                      },
                    );
                  }}
                >
                  {busy === 'migrate'
                    ? t('正在迁移…', 'Migrating…')
                    : t(
                        `迁移选中的 ${selectedLegacyIds.length} 个模型`,
                        `Migrate selected models (${selectedLegacyIds.length})`,
                      )}
                </button>
                <button
                  type="button"
                  className="text-button"
                  disabled={blocked}
                  onClick={() => {
                    setLegacyProfiles(null);
                    setSelectedLegacyIds([]);
                  }}
                >
                  {t('取消迁移', 'Cancel migration')}
                </button>
              </div>
            </>
          ) : (
            <button
              type="button"
              className="secondary"
              disabled={blocked}
              onClick={() => {
                void chooseLegacyProfiles();
              }}
            >
              {busy === 'legacy'
                ? t('正在读取…', 'Reading…')
                : t('迁移本应用配置', 'Migrate this app’s settings')}
            </button>
          )}
        </div>
      )}
      {!first && (
        <SettingsSection id="settings-models" title={t('模型', 'Models')}>
          <div className="settings-toolbar">
            <label className="grow">
              {t('本机共享模型', 'Shared models')}
              <select
                aria-label={t('本机共享模型', 'Shared models')}
                value={existing ? draft.id : ''}
                disabled={blocked}
                onChange={(event) =>
                  loadDraft(
                    state.profiles.find((profile) => profile.id === event.target.value),
                    state,
                  )
                }
              >
                <option value="" disabled>
                  {t('新模型配置', 'New model profile')}
                </option>
                {state.profiles.map((profile) => (
                  <option key={profile.id} value={profile.id}>
                    {profile.name}
                    {customFormatSuffix(profile)}
                    {profile.id === state.activeId ? t(' · 当前使用', ' · active') : ''}
                  </option>
                ))}
              </select>
            </label>
            <button
              type="button"
              className="secondary"
              disabled={blocked}
              onClick={() => loadDraft(undefined, state)}
            >
              <Plus size={17} />
              {t('新增', 'Add')}
            </button>
          </div>
        </SettingsSection>
      )}
      <SettingsSection id="settings-connection" title={connectionTitle(existing)}>
        <ConnectionForm
          draft={draft}
          service={service}
          saved={savedProfile && serviceOf(savedProfile)}
          hasKey={hasKey}
          disabled={blocked}
          testing={busy === 'connect'}
          saving={busy === 'save'}
          connectLabel={connectLabel(fix, first)}
          status={status}
          attention={attention}
          advanced={advanced}
          onAdvanced={setAdvanced}
          renderKey={(inputRef) => (
            <>
              {hasKey && (
                <>
                  <div className="shared-key-status">
                    <KeyRound size={16} aria-hidden="true" />
                    <span>{t('已保存密钥', 'Key saved')}</span>
                  </div>
                  <label>
                    {t('密钥操作', 'API key options')}
                    <select
                      aria-label={t('密钥操作', 'API key options')}
                      value={keyChoice}
                      onChange={(event) => {
                        setKeyChoice(event.target.value as KeyChoice);
                        setDraft((value) => ({ ...value, apiKey: '' }));
                        setDirty(true);
                        settled();
                      }}
                    >
                      {canKeep && (
                        <option value="keep">{t('保留已保存的密钥', 'Keep saved key')}</option>
                      )}
                      <option value="replace">{t('替换密钥', 'Replace key')}</option>
                      <option value="remove">{t('删除已保存的密钥', 'Remove saved key')}</option>
                    </select>
                  </label>
                </>
              )}
              {(!hasKey || keyChoice === 'replace') && (
                <ApiKeyField
                  key={draft.id}
                  id="model-api-key"
                  label={hasKey ? t('新 API Key', 'New API key') : 'API Key'}
                  help={keyHelp(service)}
                  placeholder={keyPlaceholder(service)}
                  value={draft.apiKey}
                  disabled={blocked}
                  onChange={(value) => field('apiKey', value)}
                  inputRef={inputRef}
                />
              )}
              <p className="field-help">
                {hasKey && keyChoice === 'remove'
                  ? t(
                      '保存后会删除此模型的共享密钥，三个应用都会受到影响。',
                      'Saving removes this model’s shared key from all three apps.',
                    )
                  : t(
                      '已保存的密钥不会显示或返回到 Office 页面。',
                      'Saved keys are never shown or returned to the Office page.',
                    )}
              </p>
              {state.storage === 'macos-keychain' && keyChoice !== 'remove' && (
                <p className="field-help">
                  {t(
                    '首次使用或升级后，macOS 可能请求允许三桥 AI 访问钥匙串。请在系统窗口确认，无需在插件中重新填写已保存的密钥。',
                    'The first time you use TrioBridge AI or after an update, macOS may ask for Keychain access. Approve the system prompt to use your saved key.',
                  )}
                </p>
              )}
            </>
          )}
          options={
            // The only model there is gets used.
            !first && (
              <label className="checkbox-label">
                <input
                  type="checkbox"
                  checked={activate}
                  onChange={(event) => {
                    setActivate(event.target.checked);
                    setDirty(true);
                  }}
                />
                {t(
                  '保存后在三个应用中使用此模型',
                  'Use this model across all three apps after saving',
                )}
              </label>
            )
          }
          onService={selectService}
          onField={field}
          onConnect={() => save(true)}
          onSave={() => save(false)}
          onCancel={() => controller.current?.abort()}
        />
      </SettingsSection>
      <SettingsSection id="settings-manage" title={t('配置管理', 'Manage settings')}>
        <div className="button-row">
          <button
            type="button"
            className="text-button"
            disabled={!!busy || !state.profiles.length}
            onClick={download}
          >
            <Download size={16} />
            {t('导出配置', 'Export settings')}
          </button>
          <button
            type="button"
            className="text-button"
            disabled={blocked}
            onClick={() => fileInput.current?.click()}
          >
            <Upload size={16} />
            {t('导入配置', 'Import settings')}
          </button>
          <input
            className="visually-hidden"
            aria-label={t('导入模型配置文件', 'Import a model settings file')}
            type="file"
            accept="application/json,.json"
            ref={fileInput}
            onChange={(event) => {
              void importFile(event.target.files?.[0]);
              event.target.value = '';
            }}
          />
        </div>
        <p className="field-help">
          {t(
            '导出文件只含服务地址等配置，不含密钥。',
            'The exported file includes settings such as the service address. API keys are excluded.',
          )}
        </p>
        <Managed status={managed} />
        {existing && (
          <div className="delete-area">
            {deleting ? (
              <>
                <p>
                  {t(
                    `从三个应用中删除「${draft.name}」及其保存的密钥？`,
                    `Delete “${draft.name}” and its saved key from all three apps?`,
                  )}
                </p>
                <div className="button-row">
                  <button
                    type="button"
                    className="danger"
                    disabled={blocked}
                    onClick={() => {
                      if (!actions) return;
                      void run(
                        'delete',
                        (signal) =>
                          actions.remove(
                            { expectedRevision: baseline.revision, id: draft.id },
                            signal,
                          ),
                        (next) => {
                          loadDraft(
                            next.profiles.find((profile) => profile.id === next.activeId),
                            next,
                          );
                          setManaged({
                            message: () =>
                              t(
                                '模型及保存的密钥已从共享列表删除。',
                                'The model and its saved key were removed from the shared list.',
                              ),
                          });
                        },
                      );
                    }}
                  >
                    {t('确认删除模型', 'Confirm deletion')}
                  </button>
                  <button
                    type="button"
                    className="secondary"
                    disabled={!!busy}
                    onClick={() => setDeleting(false)}
                  >
                    {t('取消', 'Cancel')}
                  </button>
                </div>
              </>
            ) : (
              <button
                type="button"
                className="text-button danger-text"
                disabled={blocked}
                onClick={() => setDeleting(true)}
              >
                <Trash2 size={16} />
                {t('删除此模型', 'Delete this model')}
              </button>
            )}
          </div>
        )}
      </SettingsSection>
    </section>
  );
}
