import { t } from '../i18n';
import { MenuButton, type MenuEntry } from '../ui/MenuButton';

export interface ModelChoice {
  id: string;
  /** The full name in the menu, such as "Name · model-id". */
  label: string;
  /** The short name on the button. */
  short: string;
}

export interface ModelMenuProps {
  models: ModelChoice[];
  modelId: string;
  onChooseModel: (id: string) => void;
  onSettings: () => void;
  /** Disables the whole menu, such as while a reply is running. */
  disabled: boolean;
  /** Disables only the models, leaving Model settings… reachable. */
  modelsDisabled?: boolean;
}

/**
 * The model menu, shared by the workbench header and Chat: the current model on the
 * button, the models as radio items, then Model settings….
 */
export function ModelMenu({
  models,
  modelId,
  onChooseModel,
  onSettings,
  disabled,
  modelsDisabled,
}: ModelMenuProps) {
  const current = models.find((model) => model.id === modelId);
  const short =
    current?.short ??
    (models.length ? t('选择模型', 'Choose a model') : t('添加模型', 'Add a model'));
  const full = current?.label ?? short;
  return (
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
          disabled: modelsDisabled,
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
}
