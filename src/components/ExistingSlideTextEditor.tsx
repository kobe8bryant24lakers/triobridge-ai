import { useState } from 'react';
import { ToolSheet } from './presentation/ToolSheet';
import { PencilLine } from '../ui/icons';
import { t } from '../i18n';
import type { EditProposal, PresentationSnapshot } from '../presentation/types';

interface Props {
  initialSlide?: string;
  source: PresentationSnapshot;
  preview: PresentationSnapshot;
  disabled: boolean;
  stage: (make: () => EditProposal, onStaged: () => void) => Promise<void>;
}

export function ExistingSlideTextEditor({ initialSlide, source, preview, disabled, stage }: Props) {
  const [open, setOpen] = useState(Boolean(initialSlide));
  const [slideId, setSlideId] = useState(initialSlide || '');
  const [shapeId, setShapeId] = useState('');
  const [drafts, setDrafts] = useState<{
    source: PresentationSnapshot;
    text: Record<string, { slideId: string; shapeId: string; before: string; after: string }>;
  }>();
  const slide = preview.slides.find((item) => item.id === slideId) || preview.slides[0];
  const shapes = slide?.shapes.filter((item) => typeof item.text === 'string') || [];
  const shape =
    shapes.find((item) => item.id === shapeId) ||
    shapes.find((item) => source.selectedShapeIds.includes(item.id)) ||
    shapes.find((item) => item.role === 'title') ||
    shapes[0];
  const key = JSON.stringify([slide?.id, shape?.id]);
  const before = shape?.text ?? '';
  const edits = drafts?.source === source ? drafts.text : {};
  const value = edits[key]?.before === before ? edits[key].after : before;
  const pending = Object.values(edits).filter((edit) => {
    const target = preview.slides.find((item) => item.id === edit.slideId);
    return (
      edit.after !== edit.before &&
      target?.shapes.find((item) => item.id === edit.shapeId)?.text === edit.before
    );
  });
  return (
    <div className="ppt-text-tool">
      <button
        type="button"
        className="secondary"
        aria-expanded={open}
        disabled={disabled || !slide}
        onClick={() => setOpen(!open)}
      >
        <PencilLine size={16} />
        {t('直接改文字', 'Edit slide text')}
      </button>
      {open && slide && (
        <ToolSheet>
          <div className="ppt-field-grid">
            <label>
              {t('要修改的页面', 'Slide to edit')}
              <select
                value={slide.id}
                disabled={disabled}
                onChange={(event) => {
                  setSlideId(event.target.value);
                  setShapeId('');
                }}
              >
                {preview.slides.map((item) => (
                  <option key={item.id} value={item.id}>
                    {item.index + 1}. {item.title}
                  </option>
                ))}
              </select>
            </label>
            {shape && (
              <label>
                {t('文字对象', 'Text object')}
                <select
                  value={shape.id}
                  disabled={disabled}
                  onChange={(e) => setShapeId(e.target.value)}
                >
                  {shapes.map((item) => (
                    <option key={item.id} value={item.id}>
                      {item.name || t('文本框', 'Text box')} ·{' '}
                      {item.text?.slice(0, 40) || t('空白', 'Empty')}
                    </option>
                  ))}
                </select>
              </label>
            )}
          </div>
          {shape ? (
            <>
              <label>
                {t('修改后的文字', 'Revised text')}
                <textarea
                  rows={3}
                  maxLength={4000}
                  disabled={disabled}
                  value={value}
                  onChange={(e) =>
                    setDrafts({
                      source,
                      text: {
                        ...edits,
                        [key]: {
                          slideId: slide.id,
                          shapeId: shape.id,
                          before,
                          after: e.target.value,
                        },
                      },
                    })
                  }
                />
              </label>
            </>
          ) : (
            <p className="field-help">
              {t(
                '这页没有可直接编辑的文本框。可以选择其他页面。',
                'This slide has no editable text boxes. Choose another slide.',
              )}
            </p>
          )}
          {(shape || pending.length > 0) && (
            <button
              className="secondary"
              disabled={disabled || pending.length === 0}
              onClick={() =>
                void stage(
                  () => ({
                    summary: t(
                      `修改 ${pending.length} 处文字。`,
                      `Update ${pending.length} text field(s).`,
                    ),
                    changes: pending.map(({ slideId, shapeId, after }) => ({
                      slideId,
                      shapeId,
                      text: after,
                    })),
                  }),
                  () => setDrafts(undefined),
                )
              }
            >
              {pending.length > 1
                ? t(`预览 ${pending.length} 处文字改动`, `Preview ${pending.length} text changes`)
                : t('预览文字改动', 'Preview text change')}
            </button>
          )}
        </ToolSheet>
      )}
    </div>
  );
}
