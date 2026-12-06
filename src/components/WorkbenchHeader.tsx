import { t } from '../i18n';
import { HeaderPortal, type HeaderSlots } from '../shell/header-slots';
import { MenuButton, type MenuEntry } from '../ui/MenuButton';
import { Tabs } from '../ui/Tabs';

export interface WorkbenchChoice {
  id: string;
  label: string;
}

export interface WorkbenchModel {
  id: string;
  /** The full name in the menu, such as "Name · model-id". */
  label: string;
  /** The short name on the button. */
  short: string;
}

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
  const current = models.find((model) => model.id === modelId);
  const short =
    current?.short ??
    (models.length ? t('选择模型', 'Choose a model') : t('添加模型', 'Add a model'));
  const full = current?.label ?? short;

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
    <MenuButton
      className="workbench-model-menu"
      variant="secondary"
      size="compact"
      align="end"
      label={short}
      accessibleLabel={t('当前模型：', 'Current model: ') + full}
      title={full}
      menuLabel={t('模型', 'Models')}
      chevron
      disabled={disabled}
      entries={[
        ...models.map((model): MenuEntry => ({
          kind: 'radio',
          id: model.id,
          label: model.label,
          checked: model.id === modelId,
          onSelect: () => {
            if (model.id !== modelId) onChooseModel(model.id);
          },
        })),
        ...(models.length ? [{ kind: 'separator', id: 'models-end' } as const] : []),
        {
          kind: 'item',
          id: 'model-settings',
          label: t('模型设置…', 'Model settings…'),
          onSelect: onSettings,
        },
      ]}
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
