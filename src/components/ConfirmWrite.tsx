import { t } from '../i18n';
import { uiMessage } from '../i18n-errors';
import { useRef, useState } from 'react';
import { ArrowRight, LoaderCircle } from '../ui/icons';
import type { OutputKind, WriteKind, WritePlan } from '../core/types';
import { outlineToText } from '../core/output';
import { parseReport, parseTable, reportToText, tableToText } from '../core/structured-output';
import { Button } from '../ui/Button';
import { Dialog } from '../ui/Dialog';
import { MessageBar } from '../ui/MessageBar';
import { WordTextPreview } from './WordTextPreview';

/** The dialog asks the action as a question, as Office does. */
export function confirmTitle(kind: WriteKind): string {
  switch (kind) {
    case 'replace':
      return t('替换选区？', 'Replace the selection?');
    case 'insert':
      return t('插入到光标处？', 'Insert at the cursor?');
    case 'formula':
      return t('写入公式？', 'Write the formula?');
    case 'document':
      return t('插入报告？', 'Insert the report?');
    case 'table':
      return t('创建新工作表？', 'Create the new sheet?');
    case 'slides':
      return t('创建幻灯片？', 'Create the slides?');
  }
}

interface Props {
  plan: WritePlan;
  /** The write that was prepared; it names the dialog. */
  kind: WriteKind;
  output: string;
  outputKind?: OutputKind;
  wordText?: boolean;
  returnFocus?: HTMLElement | null;
  busy: boolean;
  error: string;
  onCancel: () => void;
  /** Called with the chosen way to write, when the plan offers choices. */
  onConfirm: (choice?: string) => void;
  /** The way to write selected when the dialog opens; the plan's first choice otherwise. */
  initialChoice?: string;
}
export function ConfirmWrite({
  plan,
  kind,
  output,
  outputKind,
  wordText,
  returnFocus,
  busy,
  error,
  onCancel,
  onConfirm,
  initialChoice,
}: Props) {
  const cancel = useRef<HTMLButtonElement>(null);
  const [choice, setChoice] = useState(initialChoice ?? plan.choices?.[0]?.id);
  return (
    <Dialog
      title={confirmTitle(kind)}
      className="confirm-dialog"
      busy={busy}
      onCancel={onCancel}
      initialFocus={cancel}
      returnFocus={returnFocus}
      footer={
        <>
          <Button ref={cancel} variant="secondary" onClick={onCancel} disabled={busy}>
            {t('返回检查', 'Back to review')}
          </Button>
          <Button
            variant="primary"
            icon={busy ? <LoaderCircle size={16} className="spin" /> : undefined}
            onClick={() => onConfirm(choice)}
            disabled={busy || Boolean(error)}
          >
            {busy ? t('正在写入…', 'Writing…') : t('确认写入', 'Write')}
          </Button>
        </>
      }
    >
      <p className="target-label">{uiMessage(plan.label)}</p>
      <div className="write-comparison">
        <div>
          <h3 id="confirm-before-heading">{t('目标当前内容', 'Current content')}</h3>
          <pre tabIndex={0} role="region" aria-labelledby="confirm-before-heading">
            {plan.before || t('（空）', '(Empty)')}
          </pre>
        </div>
        <ArrowRight size={18} />
        <div>
          <h3 id="confirm-after-heading">{t('即将写入的结果', 'Content to write')}</h3>
          {wordText ? (
            <WordTextPreview
              text={output}
              tabIndex={0}
              role="region"
              aria-labelledby="confirm-after-heading"
            />
          ) : (
            <pre tabIndex={0} role="region" aria-labelledby="confirm-after-heading">
              {outputKind === 'outline'
                ? outlineToText(output)
                : outputKind === 'document'
                  ? reportToText(parseReport(output))
                  : outputKind === 'table'
                    ? tableToText(parseTable(output))
                    : output}
            </pre>
          )}
        </div>
      </div>
      {plan.choices?.length ? (
        <fieldset className="write-choices" disabled={busy}>
          <legend>{t('写入方式', 'How to write')}</legend>
          {plan.choices.map((item) => {
            const id = `write-choice-${item.id}`;
            return (
              <div key={item.id} className="write-choice">
                <input
                  type="radio"
                  id={id}
                  name="write-choice"
                  value={item.id}
                  checked={choice === item.id}
                  aria-describedby={
                    [item.detail && `${id}-detail`, item.warning && `${id}-warning`]
                      .filter(Boolean)
                      .join(' ') || undefined
                  }
                  onChange={() => setChoice(item.id)}
                />
                <label htmlFor={id}>{item.label}</label>
                {item.detail && (
                  <p id={`${id}-detail`} className="field-help">
                    {item.detail}
                  </p>
                )}
                {item.warning && (
                  <p id={`${id}-warning`} className="write-warning">
                    {item.warning}
                  </p>
                )}
              </div>
            );
          })}
        </fieldset>
      ) : null}
      {plan.warning && <p className="write-warning">{uiMessage(plan.warning)}</p>}
      <p className="field-help">
        {outputKind === 'table'
          ? t(
              '请检查新工作表名称和内容。需要恢复时，请核对表名后删除本次新建的工作表。',
              "Check the new worksheet's name and contents. To reverse this change, verify the sheet name and delete the new worksheet.",
            )
          : kind === 'slides'
            ? t(
                '请检查目标和内容。写入后可使用 Office 的撤销功能恢复；添加幻灯片可能需要多次撤销。',
                'Check the destination and content. You can undo the change in Office. Adding slides may take more than one Undo.',
              )
            : t(
                '请检查目标和内容。写入后可使用 Office 的撤销功能恢复。',
                'Check the destination and content. You can undo the change in Office.',
              )}
      </p>
      {error && <MessageBar intent="error">{uiMessage(error)}</MessageBar>}
    </Dialog>
  );
}
