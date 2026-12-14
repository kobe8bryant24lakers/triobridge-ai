import { t } from '../i18n';
import { useEffect, useRef, useState } from 'react';
import { LoaderCircle, Square } from '../ui/icons';
import { MessageBar } from '../ui/MessageBar';
import type {
  ChatMessage,
  CompletionPurpose,
  HostBridge,
  RuntimeModelProfile,
} from '../core/types';
import type { MaterialContext } from '../presentation/types';
import { complete } from '../core/model-client';
import { officeError } from '../office/bridge';
import { MaterialsPicker, type MaterialLibrary } from './MaterialsPicker';
import { DeckGenerator } from './DeckGenerator';
import {
  openWorkingPresentation,
  PresentationEdit,
  type WorkingPresentation,
} from './PresentationEdit';
import { DataChart } from './DataChart';
import type { PresentationRuntime } from './presentation-runtime';

export type PresentationMode = 'generate' | 'edit' | 'chart' | 'text';

/**
 * Words sent from the box, put in the slide change's instructions. A new id applies them
 * again. Temporary: the slide-change card replaces this.
 */
export interface Prefill {
  id: number;
  words: string;
}

export function PresentationWorkspace({
  bridge,
  model,
  demoModel,
  sharedUnavailable,
  mode,
  onBusyChange,
  onModeChange,
  context,
  onContextChange,
  library,
  onLibraryChange,
  usePro,
  prefill,
  generated,
}: {
  bridge: HostBridge;
  model?: RuntimeModelProfile;
  demoModel: boolean;
  sharedUnavailable: boolean;
  mode: PresentationMode;
  onBusyChange: (busy: boolean) => void;
  onModeChange?: (mode: PresentationMode) => void;
  /** The pane's reference files: the checked ones go with each workflow. */
  context: MaterialContext;
  onContextChange: (context: MaterialContext) => void;
  /** Every file read, checked or not, so each workflow's picker shows the same list. */
  library: MaterialLibrary;
  onLibraryChange: (library: MaterialLibrary) => void;
  /** GPT-6 Pro reasoning for every model request, as the pane's setting has it. */
  usePro: boolean;
  prefill?: Prefill;
  /** A working copy of a deck generated in the box, opened for editing. A new id opens it. */
  generated?: { id: number; copy: WorkingPresentation };
}) {
  const [busy, setBusy] = useState<{ label: string; cancellable: boolean }>(),
    [notice, setNotice] = useState<{ text: string; error?: boolean }>();
  const [draftCopy, setDraftCopy] = useState<WorkingPresentation>();
  const [candidate, setCandidate] = useState<WorkingPresentation>();
  const [editingDraft, setEditingDraft] = useState(false);
  async function editGenerated(file: File, pageIndex: number) {
    const copy = await openWorkingPresentation(file, file.name);
    copy.startSlideId = copy.initial.slides[pageIndex]?.id;
    if (draftCopy) setCandidate(copy);
    else setDraftCopy(copy);
    setEditingDraft(true);
    onModeChange?.('edit');
  }
  const operation = useRef<AbortController | null>(null),
    alive = useRef(true);
  const modelStamp = `${model?.id || '__demo__'}:${model?.model || ''}`;
  // A slide change from the box is about the open presentation, not the working copy.
  useEffect(() => {
    if (prefill) setEditingDraft(false);
  }, [prefill]);
  // A deck from the box continues in a working copy, as one generated here does.
  useEffect(() => {
    if (!generated) return;
    if (draftCopy) setCandidate(generated.copy);
    else setDraftCopy(generated.copy);
    setEditingDraft(true);
  }, [generated]);
  useEffect(() => {
    alive.current = true;
    return () => {
      alive.current = false;
      operation.current?.abort();
    };
  }, []);
  useEffect(() => {
    onBusyChange(Boolean(busy));
    return () => onBusyChange(false);
  }, [busy, onBusyChange]);
  useEffect(() => setNotice(undefined), [mode]);
  async function run(
    label: string,
    work: (signal: AbortSignal) => Promise<void>,
    cancellable = false,
  ) {
    if (operation.current) return;
    const controller = new AbortController();
    operation.current = controller;
    setBusy({ label, cancellable });
    setNotice(undefined);
    try {
      await work(controller.signal);
      if (alive.current && controller.signal.aborted)
        setNotice({
          text: t(
            '已停止，之前的资料与预览仍保留。',
            'Stopped. Your earlier sources and preview have been kept.',
          ),
        });
    } catch (e) {
      if (alive.current)
        setNotice({
          text: controller.signal.aborted
            ? t(
                '已停止，之前的资料与预览仍保留。',
                'Stopped. Your earlier sources and preview have been kept.',
              )
            : officeError(e),
          error: !controller.signal.aborted,
        });
    } finally {
      operation.current = null;
      if (alive.current) setBusy(undefined);
    }
  }
  async function request(
    messages: ChatMessage[],
    signal: AbortSignal,
    demoResult: string,
    purpose?: CompletionPurpose,
  ) {
    if (demoModel) return demoResult;
    if (!model)
      throw new Error(
        t(
          '请先在模型设置中连接模型，再生成 PPT。',
          'Connect a model in Model Settings before generating a deck.',
        ),
      );
    if (sharedUnavailable)
      throw new Error(
        t(
          '本机共享模型服务尚未连接，请检查模型设置。',
          'The shared model service is unavailable. Check Model Settings.',
        ),
      );
    return complete(model, messages, signal, undefined, usePro ? 'presentation-pro' : purpose);
  }
  const runtime: PresentationRuntime = {
    context,
    access: bridge.presentation,
    busy: Boolean(busy),
    demo: demoModel,
    modelStamp,
    run,
    request,
    notify: (text) => {
      if (alive.current) setNotice({ text });
    },
  };
  // The sources picker sits first in the visible workflow's inputs; only one is mounted.
  const sources = (compact = false) => (
    <MaterialsPicker
      compact={compact}
      context={context}
      onChange={onContextChange}
      library={library}
      onLibraryChange={onLibraryChange}
      busy={Boolean(busy)}
      run={run}
    />
  );
  return (
    <div
      className="presentation-workspace"
      hidden={mode === 'text'}
      onChangeCapture={() => {
        if (!busy) setNotice(undefined);
      }}
    >
      {(busy || notice) && (
        <div className="ppt-messages">
          {busy && (
            <div className="ppt-progress" role="status">
              <LoaderCircle size={18} className="spin" />
              <span>{busy.label}…</span>
              {busy.cancellable && (
                <button className="text-button" onClick={() => operation.current?.abort()}>
                  <Square size={13} />
                  {t('停止', 'Stop')}
                </button>
              )}
            </div>
          )}
          {notice && (
            <MessageBar
              intent={notice.error ? 'error' : 'success'}
              onDismiss={() => setNotice(undefined)}
            >
              {notice.text}
            </MessageBar>
          )}
        </div>
      )}
      <div className="ppt-mode" hidden={mode !== 'generate'} aria-hidden={mode !== 'generate'}>
        <DeckGenerator
          {...runtime}
          sources={mode === 'generate' ? sources() : undefined}
          onEditCopy={onModeChange ? editGenerated : undefined}
        />
      </div>
      <div className="ppt-mode" hidden={mode !== 'edit'} aria-hidden={mode !== 'edit'}>
        {draftCopy && (
          <div
            className="ppt-edit-session"
            role="group"
            aria-label={t('编辑对象', 'Editing target')}
          >
            <button
              className="secondary"
              aria-pressed={editingDraft}
              disabled={Boolean(busy)}
              onClick={() => setEditingDraft(true)}
            >
              {t('生成稿工作副本', 'Generated working copy')}
            </button>
            <button
              className="secondary"
              aria-pressed={!editingDraft}
              disabled={Boolean(busy)}
              onClick={() => setEditingDraft(false)}
            >
              {t('其他演示稿', 'Other presentation')}
            </button>
          </div>
        )}
        {candidate && editingDraft && (
          <div
            className="ppt-confirm"
            role="group"
            aria-label={t('选择生成稿副本', 'Choose a generated copy')}
          >
            <p>
              {t(
                '已有一份生成稿工作副本。要保留其中的修改，请先下载，再从当前预览新建副本。',
                'You already have a working copy. Download it to keep its edits before starting a new copy from the preview.',
              )}
            </p>
            <div className="button-row">
              <button
                className="primary"
                disabled={Boolean(busy)}
                onClick={() => setCandidate(undefined)}
              >
                {t('继续编辑已有副本', 'Keep editing my copy')}
              </button>
              <button
                className="secondary"
                disabled={Boolean(busy)}
                onClick={() => {
                  setDraftCopy(candidate);
                  setCandidate(undefined);
                }}
              >
                {t('从当前预览新建副本', 'Start a new copy from the preview')}
              </button>
            </div>
          </div>
        )}
        <div hidden={editingDraft}>
          <PresentationEdit
            {...runtime}
            sources={mode === 'edit' && !editingDraft ? sources(true) : undefined}
            prefill={prefill}
          />
        </div>
        {draftCopy && (
          <div hidden={!editingDraft}>
            <PresentationEdit
              key={draftCopy.id}
              {...runtime}
              sources={mode === 'edit' && editingDraft ? sources(true) : undefined}
              initialCopy={draftCopy}
            />
          </div>
        )}
      </div>
      <div className="ppt-mode" hidden={mode !== 'chart'} aria-hidden={mode !== 'chart'}>
        <DataChart {...runtime} sources={mode === 'chart' ? sources() : undefined} />
      </div>
    </div>
  );
}
