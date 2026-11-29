import { t } from '../i18n';
import { validateEdit } from './editing';
import type {
  DeckSlide,
  EditProposal,
  PresentationSnapshot,
  ShapePatch,
  ShapeState,
} from './types';

export type Arrangement = 'imageRight' | 'bulletsInColumns' | 'stackSteps';
export function suggestedArrangement(slide: DeckSlide): Arrangement | undefined {
  if (slide.layout === 'image' && slide.bullets?.length) return 'imageRight';
  if (slide.layout === 'bullets' && (slide.bullets?.length || 0) >= 3) return 'bulletsInColumns';
  if (slide.layout === 'process' && (slide.steps?.length || 0) >= 3) return 'stackSteps';
}
export function arrangementName(value: Arrangement) {
  return {
    imageRight: t('左侧讲解，右侧配图', 'Text left, image right'),
    bulletsInColumns: t('要点分为两栏', 'Two-column list'),
    stackSteps: t('步骤纵向排列', 'Vertical steps'),
  }[value];
}
type PageSize = NonNullable<PresentationSnapshot['size']>;
type Box = Pick<ShapeState, 'left' | 'top' | 'width' | 'height'>;
const overlap = (a: Box, b: Box) =>
  Math.max(0, Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left)) *
  Math.max(0, Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top));
const hasBox = (s: Box) =>
  [s.left, s.top, s.width, s.height].every(Number.isFinite) && s.width > 0 && s.height > 0;
// PPTX, Office.js, PowerPoint for Mac (JXA), and Windows (MsoShapeType) expose different names.
const geometricTypes = new Set(['Shape', 'GeometricShape', 'shape type auto', '1']);
const textTypes = new Set([
  ...geometricTypes,
  'TextBox',
  'Placeholder',
  'shape type text box',
  'shape type place holder',
  '17',
  '14',
]);
const pictureTypes = new Set([
  'Image',
  'shape type picture',
  'shape type linked picture',
  '13',
  '11',
]);
const isBackdrop = (s: ShapeState, size: PageSize) =>
  (geometricTypes.has(s.type) || pictureTypes.has(s.type)) &&
  !s.text?.trim() &&
  s.left <= 1 &&
  s.top <= 1 &&
  s.left + s.width >= size.width - 1 &&
  s.top + s.height >= size.height - 1;
const isEditableText = (s: ShapeState) =>
  textTypes.has(s.type) &&
  !!s.text?.trim() &&
  s.role !== 'footer' &&
  !/logo|标志|徽标/i.test(s.name);
const sameTextStyle = (a: ShapeState, b: ShapeState) =>
  a.role === b.role &&
  a.alignment === b.alignment &&
  a.font?.size === b.font?.size &&
  a.font?.bold === b.font?.bold &&
  a.font?.name === b.font?.name;

function fitToPage(s: Box, page: PageSize): Box {
  const width = Math.min(s.width, page.width);
  const height = Math.min(s.height, page.height);
  return {
    left: Math.max(0, Math.min(s.left, page.width - width)),
    top: Math.max(0, Math.min(s.top, page.height - height)),
    width,
    height,
  };
}

function columnRows(words: ShapeState[], pageWidth: number): ShapeState[][] {
  const columns: ShapeState[][] = [];
  const tolerance = Math.min(14, Math.max(6, pageWidth * 0.015));
  // The drawing order is the layer order. Read the rows from top to bottom instead.
  for (const s of [...words].sort((a, b) => a.top - b.top || a.left - b.left)) {
    const column = columns.find((group) => {
      const first = group[0],
        last = group[group.length - 1];
      const gap = s.top - (last.top + last.height);
      return (
        sameTextStyle(first, s) &&
        Math.abs(first.width - s.width) <= Math.max(4, Math.min(12, s.width * 0.05)) &&
        Math.abs(first.left - s.left) <= tolerance &&
        gap >= -Math.min(16, Math.min(last.height, s.height) * 0.4) &&
        gap <= Math.max(40, last.height * 1.5)
      );
    });
    if (column) column.push(s);
    else columns.push([s]);
  }
  return columns;
}

function arrangeRows(rows: ShapeState[], pageHeight: number): Box[] {
  const edges = rows.map((r) => r.left).sort((a, b) => a - b);
  // Use a real edge. If two rows disagree, the first row anchors the column.
  const median =
    (edges[Math.floor((edges.length - 1) / 2)] + edges[Math.floor(edges.length / 2)]) / 2;
  const left = rows.reduce((a, b) =>
    Math.abs(a.left - median) <= Math.abs(b.left - median) ? a : b,
  ).left;
  const gaps = rows.slice(1).map((r, i) => r.top - rows[i].top - rows[i].height);
  const minGap = Math.min(...gaps),
    maxGap = Math.max(...gaps);
  // A large gap or a change in row height can mark a new section. Preserve that spacing.
  const clearance = Math.min(6, Math.max(3, pageHeight * 0.012));
  const regularList =
    rows.length >= 3 &&
    rows.every((r) => Math.abs(r.height - rows[0].height) <= 2) &&
    maxGap <= 32 &&
    (minGap < 0 || (maxGap - minGap >= 3 && maxGap <= Math.max(20, minGap * 3)));
  const targetGap = Math.max(
    minGap < 0 ? clearance : 0,
    gaps.reduce((a, b) => a + b, 0) / gaps.length,
  );
  let bottom = rows[0].top;
  return rows.map((row, i) => {
    let top = row.top;
    if (i > 0) {
      if (regularList) top = bottom + targetGap;
      else if (top < bottom) top = bottom + clearance;
    }
    bottom = top + row.height;
    return { left, top, width: row.width, height: row.height };
  });
}

export function optimizeLayout(snapshot: PresentationSnapshot): EditProposal {
  const size = snapshot.size;
  if (!size) throw Error(t('请先读取页面尺寸。', 'Read the slide size first.'));
  const changes: ShapePatch[] = [];
  for (const slide of snapshot.slides) {
    const { width: pageWidth, height: pageHeight } = size;
    const boxes = slide.shapes.filter(hasBox);
    const placed = new Map<string, Box>(boxes.map((s) => [s.id, s]));
    const obstacles = boxes.filter((s) => !isBackdrop(s, size));
    const texts = boxes.filter(isEditableText);
    // Check a column as a unit, so an overlap can be repaired even when rows were created in reverse order.
    function place(rows: ShapeState[], targets: Box[]): boolean {
      const proposed = new Map(rows.map((r, i) => [r.id, targets[i]]));
      for (const [i, r] of rows.entries()) {
        const dest = targets[i];
        if (
          dest.left < 0 ||
          dest.top < 0 ||
          dest.left + dest.width > pageWidth + 0.01 ||
          dest.top + dest.height > pageHeight + 0.01
        )
          return false;
        for (const other of obstacles) {
          if (r.id === other.id) continue;
          const current = placed.get(other.id)!;
          const limit = overlap(placed.get(r.id)!, current) + 1;
          if (overlap(dest, proposed.get(other.id) ?? current) > limit) return false;
          // Layout previews allow an individual text box to be declined.
          if (overlap(dest, other) > overlap(r, other) + 1) return false;
        }
      }
      for (const [id, dest] of proposed) placed.set(id, dest);
      return true;
    }
    for (const s of texts) {
      const fit = fitToPage(s, size);
      if (
        fit.left !== s.left ||
        fit.top !== s.top ||
        fit.width !== s.width ||
        fit.height !== s.height
      )
        place([s], [fit]);
    }
    const words = texts
      .map((s) => ({ ...s, ...placed.get(s.id)! }))
      .filter(
        (s) =>
          // Captions printed over a graphic, or paired with a separate bullet/icon, form a visual unit.
          !obstacles.some(
            (o) =>
              o.id !== s.id &&
              !o.text?.trim() &&
              (overlap(s, o) >= s.width * s.height * 0.5 ||
                (o.width <= 22 &&
                  o.height <= s.height &&
                  o.left + o.width <= s.left + 1 &&
                  o.left + o.width >= s.left - 22 &&
                  o.top >= s.top - 1 &&
                  o.top + o.height <= s.top + s.height + 1)),
          ),
      );
    for (const rows of columnRows(words, size.width)) {
      if (rows.length < 2) continue;
      const proposed = arrangeRows(rows, pageHeight);
      if (place(rows, proposed)) continue;
      // If pushing the lower rows down is blocked, share the displacement with earlier rows.
      // The candidate offsets are the original row edges; do not move an entire column arbitrarily.
      const shifts = new Set<number>();
      for (let i = 1; i < rows.length; i++) {
        const shift = rows[i].top - proposed[i].top;
        if (shift < 0) {
          shifts.add(shift);
          shifts.add(rows[i].top - (proposed[i - 1].top + proposed[i - 1].height));
        }
      }
      const shifted = [...shifts]
        .filter((offset) => offset < 0 && offset >= -32)
        .sort((a, b) => b - a)
        .some((offset) =>
          place(
            rows,
            proposed.map((r) => ({ ...r, top: r.top + offset })),
          ),
        );
      if (!shifted) {
        // Keep the axis that can be adjusted safely when the other would hit a chart or another column.
        place(
          rows,
          proposed.map((b, i) => ({ ...b, left: rows[i].left })),
        );
        place(
          rows,
          rows.map((r, i) => ({ ...placed.get(r.id)!, left: proposed[i].left })),
        );
      }
    }
    for (const s of texts) {
      const dest = placed.get(s.id)!;
      const patch: ShapePatch = { slideId: slide.id, shapeId: s.id };
      for (const k of ['width', 'height', 'left', 'top'] as const)
        if (Math.abs(dest[k] - s[k]) > 0.01) patch[k] = dest[k];
      if (Object.keys(patch).length > 2) changes.push(patch);
    }
  }
  const pages = new Set(changes.map((c) => c.slideId)).size;
  const summary = changes.length
    ? t(
        `调整 ${pages} 页中的 ${changes.length} 个文本框，修正越界、列对齐或行间距。`,
        `Adjust ${changes.length} text ${changes.length === 1 ? 'box' : 'boxes'} across ${pages} ${pages === 1 ? 'slide' : 'slides'} to correct overflow, column alignment or row spacing.`,
      )
    : t(
        '当前范围内未发现可安全修正的越界、同列错位或行间距问题。',
        'No overflow, column alignment or row spacing issues could be corrected safely in this range.',
      );
  return validateEdit({ summary, changes }, snapshot);
}

/** Swap an existing side-by-side picture and its text column as groups. */
export function swapPictureColumns(snapshot: PresentationSnapshot): EditProposal {
  const size = snapshot.size;
  if (!size) throw Error(t('请先读取页面尺寸。', 'Read the slide size first.'));
  const width = size.width,
    changes: ShapePatch[] = [];
  for (const slide of snapshot.slides) {
    const boxes = slide.shapes.filter((s) => hasBox(s) && !isBackdrop(s, size));
    const images = boxes.filter(
      (s) =>
        pictureTypes.has(s.type) &&
        !/logo|标志|徽标/i.test(s.name) &&
        s.width > width * 0.18 &&
        s.height > size.height * 0.17,
    );
    if (images.length !== 1) continue;
    const pic = images[0],
      words = boxes.filter(
        (s) =>
          s.role === 'body' &&
          isEditableText(s) &&
          s.width > width * 0.1 &&
          s.top >= size.height * 0.19 &&
          s.top < size.height * 0.88 &&
          Math.min(s.top + s.height, pic.top + pic.height) - Math.max(s.top, pic.top) >=
            Math.min(s.height, pic.height) * 0.5,
      );
    if (!words.length) continue;
    const min = Math.min(...words.map((s) => s.left)),
      max = Math.max(...words.map((s) => s.left + s.width));
    if (!(max <= pic.left - 2 || min >= pic.left + pic.width + 2)) continue;
    const top = Math.min(...words.map((s) => s.top)),
      bottom = Math.max(...words.map((s) => s.top + s.height));
    const marks = boxes.filter(
      (s) =>
        geometricTypes.has(s.type) &&
        !/logo|标志|徽标/i.test(s.name) &&
        !s.text &&
        s.width > 0 &&
        s.width < width * 0.025 &&
        s.height < size.height * 0.05 &&
        s.left >= min - width * 0.035 &&
        s.left <= min &&
        s.top >= top - 2 &&
        s.top <= bottom &&
        words.some((w) => s.top >= w.top - 2 && s.top + s.height <= w.top + w.height + 2),
    );
    const group = [...words, ...marks],
      groupLeft = Math.min(min, ...marks.map((s) => s.left));
    const shift = width - max - groupLeft,
      imgLeft = width - pic.left - pic.width;
    const moves = [{ s: pic, left: imgLeft }, ...group.map((s) => ({ s, left: s.left + shift }))];
    const keep = boxes.filter((o) => !moves.some((m) => m.s === o));
    if (
      moves.some(
        ({ s, left }) =>
          !Number.isFinite(left) ||
          left < 0 ||
          left + s.width > width + 0.1 ||
          keep.some((other) => {
            const original = overlap(s, other),
              moved = overlap({ ...s, left }, other);
            // Preserve captions inside a picture or panel, and keep tables and SmartArt clear.
            return (
              moved > original + 1 || (original > s.width * s.height * 0.5 && moved < original - 1)
            );
          }),
      )
    )
      continue;
    for (const { s, left } of moves)
      if (Math.abs(left - s.left) > 0.25) changes.push({ slideId: slide.id, shapeId: s.id, left });
  }
  return validateEdit(
    {
      summary: changes.length
        ? t(
            '调换独立图片与文字栏的位置，保留栏内顺序、图片比例和原始尺寸。',
            'Swap the image and text columns while keeping their internal order and original dimensions.',
          )
        : t(
            '需要一张独立配图和并排的正文栏，且交换后两个位置均有足够空间。',
            'Choose a slide with one standalone image beside a text column and enough space to swap them.',
          ),
      changes,
    },
    snapshot,
  );
}
