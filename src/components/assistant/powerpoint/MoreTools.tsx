import { useId, type Ref } from 'react';
import { t } from '../../../i18n';
import type { HostBridge, RuntimeModelProfile } from '../../../core/types';
import type { MaterialContext } from '../../../presentation/types';
import { Button } from '../../../ui/Button';
import { ArrowLeft } from '../../../ui/icons';
import { Segmented } from '../../../ui/Segmented';
import type { MaterialLibrary } from '../../MaterialsPicker';
import type { WorkingPresentation } from '../../PresentationEdit';
import { PresentationWorkspace, type Prefill } from '../../PresentationWorkspace';

export type MoreToolsPage = 'generate' | 'edit' | 'chart';

function pages(): { id: MoreToolsPage; label: string }[] {
  return [
    { id: 'generate', label: t('素材生成', 'Create from files') },
    { id: 'edit', label: t('编辑现有', 'Edit slides') },
    { id: 'chart', label: t('数据图表', 'Charts') },
  ];
}

/**
 * PowerPoint's full tools, a page inside the pane with a way back to the conversation. It
 * stays mounted once opened, so its drafts and choices survive going back.
 */
export function MoreTools({
  open,
  busy,
  headingRef,
  context,
  library,
  onContextChange,
  onLibraryChange,
  usePro,
  bridge,
  model,
  demoModel,
  sharedUnavailable,
  onBack,
  onBusyChange,
  page,
  onPageChange,
  prefill,
  generated,
}: {
  open: boolean;
  /** A tool is running: going back waits for it. */
  busy: boolean;
  headingRef: Ref<HTMLHeadingElement>;
  context: MaterialContext;
  library: MaterialLibrary;
  onContextChange: (context: MaterialContext) => void;
  onLibraryChange: (library: MaterialLibrary) => void;
  usePro: boolean;
  bridge: HostBridge;
  model?: RuntimeModelProfile;
  demoModel: boolean;
  sharedUnavailable: boolean;
  onBack: () => void;
  onBusyChange: (busy: boolean) => void;
  page: MoreToolsPage;
  onPageChange: (page: MoreToolsPage) => void;
  prefill?: Prefill;
  /** A deck from the box, opened as a working copy on 编辑现有. */
  generated?: { id: number; copy: WorkingPresentation };
}) {
  const id = useId();
  return (
    <section className="more-tools" aria-labelledby={`${id}-title`} hidden={!open}>
      <div className="more-tools-header">
        <Button
          variant="subtle"
          size="compact"
          icon={<ArrowLeft size={16} />}
          disabled={busy}
          onClick={onBack}
        >
          {t('返回对话', 'Back to conversation')}
        </Button>
        <h2 id={`${id}-title`} ref={headingRef} tabIndex={-1}>
          {t('更多工具', 'More tools')}
        </h2>
      </div>
      <Segmented
        label={t('工具', 'Tools')}
        items={pages()}
        selected={page}
        onSelect={(next) => onPageChange(next as MoreToolsPage)}
      />
      <PresentationWorkspace
        bridge={bridge}
        model={model}
        demoModel={demoModel}
        sharedUnavailable={sharedUnavailable}
        mode={page}
        onModeChange={(mode) => {
          if (mode !== 'text') onPageChange(mode);
        }}
        onBusyChange={onBusyChange}
        context={context}
        onContextChange={onContextChange}
        library={library}
        onLibraryChange={onLibraryChange}
        usePro={usePro}
        prefill={prefill}
        generated={generated}
      />
    </section>
  );
}
