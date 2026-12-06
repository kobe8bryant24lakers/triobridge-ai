import { t } from '../i18n';
import { HeaderPortal, type HeaderSlots } from '../shell/header-slots';
import { ModelMenu, type ModelChoice } from '../shell/ModelMenu';
import { MenuButton, type MenuEntry } from '../ui/MenuButton';
import { Tabs } from '../ui/Tabs';

export interface WorkbenchChoice {
  id: string;
  label: string;
}

export type WorkbenchModel = ModelChoice;

export interface WorkbenchHeaderProps {
  slots: HeaderSlots | null | undefined;
  choiceLabel: string;
  choices: WorkbenchChoice[];
  selected: string;
  onSelect: (id: string) => void;
  models: WorkbenchModel[];
  modelId: string;
  onChooseModel: (id: string) => void;
  onSettings: () => void;
  disabled: boolean;
  panelId: string;
}

/**
 * The workbench's part of the header: the task switcher (a menu in the pane, pivot tabs
 * from 960px) and the model menu. Rendered inline when there is no app header.
 */
export function WorkbenchHeader({
  slots,
  choiceLabel,
  choices,
  selected,
  onSelect,
  models,
  modelId,
  onChooseModel,
  onSettings,
  disabled,
  panelId,
}: WorkbenchHeaderProps) {
  const choice = choices.find((item) => item.id === selected)?.label ?? '';

  const switcher = slots?.wide ? (
    <Tabs
      label={choiceLabel}
      items={choices}
      selected={selected}
      onSelect={onSelect}
      idPrefix="task"
      panelId={panelId}
      disabled={disabled}
    />
  ) : (
    <MenuButton
      className="workbench-task-menu"
      label={choice}
      accessibleLabel={t('任务：', 'Task: ') + choice}
      title={choice}
      menuLabel={choiceLabel}
      chevron
      disabled={disabled}
      entries={choices.map((item): MenuEntry => ({
        kind: 'radio',
        id: item.id,
        label: item.label,
        checked: item.id === selected,
        onSelect: () => {
          if (item.id !== selected) onSelect(item.id);
        },
      }))}
    />
  );

  const modelMenu = (
    <ModelMenu
      models={models}
      modelId={modelId}
      onChooseModel={onChooseModel}
      onSettings={onSettings}
      disabled={disabled}
    />
  );

  if (slots === undefined)
    return (
      <div className="workbench-header-inline">
        {switcher}
        {modelMenu}
      </div>
    );
  return (
    <>
      <HeaderPortal slots={slots} slot="start">
        {switcher}
      </HeaderPortal>
      <HeaderPortal slots={slots} slot="end">
        {modelMenu}
      </HeaderPortal>
    </>
  );
}
