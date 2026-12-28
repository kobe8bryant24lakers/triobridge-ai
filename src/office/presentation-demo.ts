import { t } from '../i18n';
import type { PresentationAccess, PresentationSnapshot } from '../presentation/types';
import { stillApplies } from '../presentation/apply-check';
import { reorderedIds, validateEdit } from '../presentation/editing';

/** The slides of the browser demo. In the `objects` sample the first one's three boxes are selected. */
export function createDemoPresentation(
  onWrite: (text: string) => void,
  sample: 'slide' | 'objects' = 'slide',
): PresentationAccess {
  const initialSnapshot = (): PresentationSnapshot => ({
    scope: 'selected',
    slideIds: ['demo-1', 'demo-2', 'demo-3'],
    selectedShapeIds: sample === 'objects' ? ['body-1', 'body-2', 'body-3'] : [],
    size: { width: 960, height: 540 },
    skipped: 0,
    slides: [
      t('季度业务回顾', 'Quarterly business review'),
      t('增长与挑战', 'Growth and challenges'),
      t('下季度行动', "Next quarter's actions"),
    ].map((title, i) => ({
      id: `demo-${i + 1}`,
      index: i,
      title,
      background: { kind: 'master' },
      shapes: [
        {
          id: 'title',
          name: t('标题', 'Title'),
          type: 'TextBox',
          role: 'title',
          text: title,
          left: 40,
          top: 35,
          width: 880,
          height: 60,
          font: { name: 'Arial', size: 32, color: '#333333', bold: true },
          alignment: 'Left',
          fill: 'none',
          line: 'none',
        },
        ...[
          t(
            '客户响应时间从 24 小时缩短至 8 小时',
            'Customer response time fell from 24 hours to 8 hours',
          ),
          t('新版入门指南已上线', 'The new onboarding guide is live'),
          t('优化跨团队协作流程', 'Improve cross-team handovers'),
        ].map((text, n) => ({
          id: `body-${n + 1}`,
          name: t(`要点 ${n + 1}`, `Bullet ${n + 1}`),
          type: 'TextBox',
          role: 'body' as const,
          text,
          left: 40 + n * 280,
          top: 150,
          width: 240,
          height: 180,
          font: {
            name: n === 1 ? 'Aptos' : 'Arial',
            size: n === 1 ? 18 : 20,
            color: '#444444',
            bold: false,
          },
          alignment: 'Left',
          fill: '#F3F6FC',
          line: '#C9D5EE',
        })),
      ],
    })),
  });
  let stored: PresentationSnapshot | undefined;
  const current = () => (stored ??= initialSnapshot());
  let made = 0;
  const renumber = () => {
    const { slides } = current();
    slides.forEach((slide, i) => (slide.index = i));
    current().slideIds = slides.map(({ id }) => id);
  };
  const read = async (scope: 'selected' | 'all') =>
    structuredClone({
      ...current(),
      scope,
      slides: scope === 'all' ? current().slides : current().slides.slice(0, 1),
    });
  return {
    capabilities: {
      read: true,
      selected: true,
      reorder: true,
      insert: true,
      create: false,
      thumbnail: false,
      backup: false,
      backgrounds: true,
    },
    read,
    prepareInsert: async (position) =>
      structuredClone({
        slideIds: current().slideIds,
        size: current().size,
        ...(position ? { afterSlideId: current().slides[0].id } : {}),
      }),
    apply: async (before, input) => {
      const snapshot = current();
      const plan = validateEdit(input, before);
      const { changes, left } = stillApplies(before, await read('all'), plan);
      for (const a of plan.actions || []) {
        if (a.kind !== 'background')
          throw Error(t('请打开 PPTX 工作副本。', 'Open a PPTX working copy.'));
        const source =
          a.fill.kind === 'reference'
            ? before.slides.find((s) => s.id === (a.fill as { sourceId: string }).sourceId)
                ?.background
            : a.fill;
        snapshot.slides.find((s) => s.id === a.slideId)!.background = structuredClone(source);
      }
      for (const p of changes) {
        const shape = snapshot.slides
          .find((s) => s.id === p.slideId)!
          .shapes.find((s) => s.id === p.shapeId)!;
        for (const key of ['text', 'left', 'top', 'width', 'height', 'alignment'] as const)
          if (p[key] !== undefined) Object.assign(shape, { [key]: p[key] });
        if (p.fontName !== undefined) shape.font!.name = p.fontName;
        if (p.fontSize !== undefined) shape.font!.size = p.fontSize;
        if (p.fontColor !== undefined) shape.font!.color = p.fontColor;
        if (p.bold !== undefined) shape.font!.bold = p.bold;
        if (p.fillColor !== undefined) shape.fill = p.fillColor;
        if (p.lineColor !== undefined) shape.line = p.lineColor;
      }
      if (plan.slideOrder) {
        snapshot.slideIds = reorderedIds(before, plan.slideOrder);
        snapshot.slides.sort(
          (a, b) => snapshot.slideIds.indexOf(a.id) - snapshot.slideIds.indexOf(b.id),
        );
        snapshot.slides.forEach((s, i) => (s.index = i));
      }
      onWrite(
        t(
          `演示编辑：${plan.summary}\n${JSON.stringify(plan, null, 2)}`,
          `Demo edit: ${plan.summary}
${JSON.stringify(plan, null, 2)}`,
        ),
      );
      return { snapshot: await read(before.scope), left, differs: [] };
    },
    insert: async (_base64, count, target, afterSlideId) => {
      const anchor = target.afterSlideId ?? afterSlideId;
      const page = anchor ? target.slideIds.indexOf(anchor) + 1 : 0;
      const { slides } = current();
      const at = anchor ? page : anchor === null ? 0 : slides.length;
      // The demo has no PowerPoint to open the file, so it only knows that they are there.
      const added = Array.from({ length: count }, () => {
        const id = `demo-new-${++made}`;
        return { id, index: 0, title: t('新页', 'New slide'), shapes: [] };
      });
      slides.splice(at, 0, ...added);
      renumber();
      onWrite(
        t(
          `演示：已模拟在${page ? '第 ' + page + ' 页后' : '末尾'}插入 ${count} 页。`,
          `Demo: inserted ${count} slides ${page ? 'after slide ' + page : 'at the end'}.`,
        ),
      );
    },
    copy: async (id, after) => {
      const { slides } = current();
      const from = slides.find((slide) => slide.id === id)!;
      const at = after === null ? 0 : slides.findIndex((slide) => slide.id === after) + 1;
      slides.splice(at, 0, { ...structuredClone(from), id: `demo-copy-${++made}` });
      renumber();
    },
    write: async (boxes) => {
      for (const { slideId, box } of boxes) {
        const { fontName = 'Arial', fontSize, fontColor, bold = false, ...own } = box;
        const font = { name: fontName, size: fontSize, color: fontColor, bold };
        current()
          .slides.find(({ id }) => id === slideId)!
          .shapes.push({ ...own, id: `text-${++made}`, type: 'TextBox', role: 'body', font });
      }
      onWrite(
        t(`演示：在 ${boxes.length} 页上加了文字。`, `Demo: added text to ${boxes.length} slides.`),
      );
    },
    erase: async (objects) => {
      for (const { slideId, shapeId } of objects) {
        const slide = current().slides.find(({ id }) => id === slideId)!;
        slide.shapes = slide.shapes.filter(({ id }) => id !== shapeId);
      }
    },
    discard: async (ids) => {
      current().slides = current().slides.filter(({ id }) => !ids.includes(id));
      renumber();
    },
    remove: async (ids) => {
      const before = [...current().slides];
      current().slides = before.filter(({ id }) => !ids.includes(id));
      renumber();
      return async () => {
        const later = current().slides.filter((slide) => !before.includes(slide));
        current().slides = [...before, ...later];
        renumber();
        return {};
      };
    },
    create: async () => {
      throw new Error(
        t(
          '浏览器演示请下载 PPTX，在 PowerPoint 中打开。',
          'Download the PPTX from the browser demo and open it in PowerPoint.',
        ),
      );
    },
    thumbnail: async () => '',
    backup: async () => {
      throw new Error(t('演示文档无需备份。', 'Demo presentations do not need a backup.'));
    },
  };
}
