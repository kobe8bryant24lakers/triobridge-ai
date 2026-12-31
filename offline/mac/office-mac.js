ObjC.import('Foundation');

function fail(message) {
  throw new Error(message);
}
function optional(read, fallback) {
  try {
    const v = read();
    return v == null ? fallback : v;
  } catch (_) {
    return fallback;
  }
}
// The request box's wording, where Send reads the selection again. Word and Excel are read and
// written only from the box, and so are PowerPoint's selected text and outline slides. The
// defaults are More tools' wording: it reads slides before Apply and insert, which it shares with
// the box, and the box rewords them.
const BOX_CHANGED = '文档、选区或内容已变化。请重新选中内容后再发送。';
const BOX_TOO_LONG = '选区文字过长。请缩小选区后再发送。';
function same(before, now, message = '文档、选区或内容已发生变化。请重新读取并确认写入位置。') {
  if (JSON.stringify(before) !== JSON.stringify(now)) fail(message);
}
function limited(text, message = '选区文字过长，请缩小选区再读取。') {
  if (text.length > 48000) fail(message);
  return text;
}
function documentKey(doc) {
  return [String(doc.name()), String(optional(() => doc.fullName(), ''))];
}
/** Which file is in front, by its name and its place, and nothing of what is in it. */
function openFile(a, host) {
  const front = { word: 'activeDocument', excel: 'activeWorkbook', powerpoint: 'activePresentation' };
  return optional(() => documentKey(a[front[host]]), null);
}
function wordDocumentKeys(a) {
  // Word can return null entries for documents.name() after Save As, even
  // though the corresponding indexed document exposes both name and fullName.
  const keys = [];
  const count = a.documents.length;
  for (let i = 0; i < count; i++) keys.push(documentKey(a.documents[i]));
  return keys;
}
function wordDocument(a, key, keys = wordDocumentKeys(a)) {
  const matches = keys.filter((entry) => entry[1] === key[1]);
  if (!key[1] || matches.length !== 1)
    fail('无法唯一定位目标 Word 文档，请关闭重复副本后重试。');
  same(key, matches[0], BOX_CHANGED);
  // A short byName() key can fail after Save As, and an index moves when Word
  // opens the import. Word accepts the complete HFS filename as its document key.
  // Unlike a whose() predicate, that key also works for activation/write commands.
  let doc;
  try {
    doc = a.documents.byName(key[1]);
    documentKey(doc);
  } catch (error) {
    // Word reports /private/var for an import opened through /var; its complete
    // path lookup can then fail. Only a unique, fully verified short name may
    // serve as the alternate key. Never use an ambiguous same-name document.
    if (Number(error.errorNumber) !== -1728) throw error;
    if (keys.filter((entry) => entry[0] === key[0]).length !== 1)
      fail('无法唯一定位目标 Word 文档，请关闭同名副本后重试。');
    doc = a.documents.byName(key[0]);
  }
  same(key, documentKey(doc), BOX_CHANGED);
  return doc;
}
function rangeValue(v) {
  return Array.isArray(v)
    ? v.map((row) => (Array.isArray(row) ? row.join('\t') : String(row))).join('\n')
    : String(v == null ? '' : v);
}
function col(n) {
  let s = '';
  for (; n; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s;
  return s;
}

function word(a, q) {
  if (q.op.startsWith('document')) return wordAll(a, q);
  const doc = a.activeDocument,
    sel = a.selection;
  function current() {
    const start = sel.selectionStart(),
      end = sel.selectionEnd();
    // Some Word versions return the next character for a collapsed selection.
    const text = start === end ? '' : limited(String(sel.content() || ''), BOX_TOO_LONG);
    const guard = {
      doc: documentKey(doc),
      start,
      end,
      story: String(sel.storyType()),
      text,
    };
    // Fail closed if a version of Word cannot inspect a potentially structured range.
    const protectedRange =
      [
        'tables',
        'fields',
        'inlineShapes',
        'mathObjects',
        'formFields',
        'footnotes',
        'endnotes',
        'hyperlinkObjects',
      ].some((k) => optional(() => sel[k].length, 1) > 0) || /[\u0001\u0007]/.test(text);
    const writable = text.trim().length > 0 && !protectedRange;
    return { guard, text, label: 'Word · 当前选区', writable };
  }
  const target = current();
  if (q.op === 'selection') {
    if (!target.text.trim()) fail('请在 Word 中先选中需要处理的文字。');
    if (!target.writable)
      target.warning = '选区包含表格、域或其他文档对象，可以读取并在选区后插入结果。';
    return target;
  }
  if (q.op === 'target')
    return Object.assign(target, { label: 'Word · 在当前选区后插入', writable: true });
  same(q.guard, target.guard, BOX_CHANGED);
  if (optional(() => doc.readOnly(), false)) fail('文档为只读，请打开可编辑副本。');
  if (q.file && (q.kind === 'replace' || q.kind === 'insert')) {
    if (q.kind === 'replace' && !target.writable) fail('这段选区包含特殊对象，请使用插入。');
    // activeDocument and selection are deferred JXA specifiers. Bind the original
    // by full identity before opening the private HTML file.
    const original = wordDocument(a, target.guard.doc);
    same(target.guard.doc, documentKey(original), BOX_CHANGED);
    // A range rooted in selection produces unusable specifiers in current Word.
    // Keep every main-story range rooted in its named document. Other stories
    // must be matched to the actual selected story, not just its story type.
    let story;
    if (target.guard.story !== 'main text story') {
      story = a.getStoryRange(original, { storyType: target.guard.story });
      for (let i = 0; i < 128; i++) {
        if (a.inStory(story, { textRange: sel.textObject })) break;
        story = story.nextStoryRange;
        if (i === 127) fail('无法确认此处的文字范围，请在正文中插入格式化内容。');
      }
    }
    const originalRange = (start, end) => {
      try {
        const range = story
          ? a.setRange(story, { start, end })
          : a.createRange(original, { start, end });
        // Word may return an unresolved range after Save As even when document
        // properties remain readable. Resolve it before any original-text write.
        range.startOfContent();
        return range;
      } catch (error) {
        if (
          Number(error.errorNumber) === -1728 ||
          /(?:^|\D)-1728(?:$|\D)/.test(String(error.message))
        )
          fail('Word 无法定位这份文档的文字范围。请保存并重新打开该文档，选中内容后再发送。');
        throw error;
      }
    };
    const selected = originalRange(target.guard.start, target.guard.end);
    if (
      selected.startOfContent() !== target.guard.start ||
      selected.endOfContent() !== target.guard.end ||
      String(selected.content() || '') !== target.text ||
      (story && !a.isEquivalent(selected, { textRange: sel.textObject }))
    )
      fail('无法确认选区的文字范围。请重新选中内容后再发送。');
    const destinationStart = q.kind === 'insert' ? target.guard.end : target.guard.start;
    let destinationEnd = target.guard.end;
    let prefixMark;
    if (q.block) {
      const paragraph = originalRange(destinationStart, destinationStart).paragraphs[0].textObject;
      if (destinationStart > paragraph.startOfContent()) {
        const end = paragraph.endOfContent();
        prefixMark = originalRange(end - 1, end);
        if (String(prefixMark.content()) !== '\r') fail('请在普通文字段落中插入格式化内容。');
      }
      const ending = originalRange(destinationEnd, destinationEnd).paragraphs[0].textObject;
      if (
        !(q.kind === 'replace' && target.text.endsWith('\r')) &&
        destinationEnd === ending.endOfContent() - 1 &&
        String(ending.content()).endsWith('\r') &&
        optional(() => ending.tables.length, 1) === 0 &&
        String(originalRange(destinationEnd, destinationEnd + 1).content()) === '\r'
      )
        destinationEnd++;
    }
    same(q.guard, current().guard, BOX_CHANGED);
    const sourceName = String(q.file).split('/').pop();
    if (wordDocumentKeys(a).some((key) => key[0] === sourceName))
      fail('格式化临时文档已打开，请重新生成。');
    let source;
    try {
      a.open(Path(q.file), { readOnly: false, addToRecentFiles: false, confirmConversions: false });
      const sourceKeys = wordDocumentKeys(a).filter((key) => key[0] === sourceName);
      if (sourceKeys.length !== 1) fail('无法唯一定位格式化临时文档，请重新生成。');
      source = wordDocument(a, sourceKeys[0]);
      const openedKey = documentKey(a.activeDocument);
      if (
        JSON.stringify(openedKey) !== JSON.stringify(documentKey(source)) &&
        JSON.stringify(openedKey) !== JSON.stringify(target.guard.doc)
      )
        fail('目标文档已改变。请重新选中内容后再发送。');
      // Word's range commands can move the active selection even when passed a
      // document-rooted range. Prepare paragraphs only while the source is active.
      a.activateObject(source);
      same(documentKey(source), documentKey(a.activeDocument), BOX_CHANGED);
      if (prefixMark) {
        const start = source.textObject.startOfContent();
        a.insertParagraph({ at: a.createRange(source, { start, end: start }) });
        const leading = a.createRange(source, { start, end: start + 1 });
        leading.formattedText = prefixMark.formattedText;
      }
      const sourceStart = source.textObject.startOfContent();
      let sourceEnd = source.textObject.endOfContent();
      const selectedParagraphEnd = q.kind === 'replace' && target.text.endsWith('\r');
      if (!q.block && !selectedParagraphEnd) {
        if (!String(source.textObject.content()).endsWith('\r'))
          fail('无法确认格式化内容的段落边界。');
        sourceEnd--;
      }
      if (sourceEnd <= sourceStart) fail('格式化内容为空，请重新生成。');
      const content = a.createRange(source, { start: sourceStart, end: sourceEnd });
      const activeKey = documentKey(a.activeDocument);
      if (JSON.stringify(activeKey) === JSON.stringify(documentKey(source)))
        a.activateObject(original);
      else same(target.guard.doc, activeKey, BOX_CHANGED);
      same(q.guard, current().guard, BOX_CHANGED);
      if (optional(() => original.readOnly(), false)) fail('文档为只读，请打开可编辑副本。');
      if (q.kind === 'replace' && !current().writable) fail('这段选区包含特殊对象，请使用插入。');
      const destination = originalRange(destinationStart, destinationEnd);
      same(q.guard, current().guard, BOX_CHANGED);
      const expected =
        (q.kind === 'insert' ? '' : target.text) + (destinationEnd > target.guard.end ? '\r' : '');
      if (
        String(destination.content() || '') !== expected ||
        (story && !a.inStory(destination, { textRange: sel.textObject }))
      )
        fail('写入位置的段落边界已改变。请重新选中内容后再发送。');
      wordDocument(a, target.guard.doc);
      destination.formattedText = content.formattedText;
    } finally {
      if (source) {
        const activeKey = optional(() => documentKey(a.activeDocument), null);
        const restore =
          JSON.stringify(activeKey) === JSON.stringify(target.guard.doc) ||
          JSON.stringify(activeKey) === JSON.stringify(documentKey(source));
        a.close(source, { saving: 'no' });
        if (
          restore &&
          JSON.stringify(documentKey(a.activeDocument)) !== JSON.stringify(target.guard.doc)
        )
          a.activateObject(original);
      }
    }
    return;
  }
  if (q.kind === 'replace') {
    if (!target.writable) fail('这段选区包含特殊对象，请使用插入。');
    sel.content = String(q.value);
  } else if (q.kind === 'document' || q.kind === 'insert') {
    const range = a.collapseRange(sel.textObject, { direction: 'collapse end' });
    if (range.startOfContent() !== target.guard.end || range.endOfContent() !== target.guard.end)
      fail('未能确认选区末尾的插入位置，请重新选择。');
    if (q.kind === 'document')
      a.insertFile({ at: range, fileName: q.file, confirmConversions: false, link: false });
    else range.content = String(q.value);
  } else fail('未知 Word 操作。');
}
function excel(a, q) {
  if (q.op === 'workbook' || q.op === 'workbookRun') return workbook(a, q);
  const book = a.activeWorkbook,
    sheet = a.activeSheet;
  const bookKey = documentKey(book);
  if (q.kind === 'table') {
    const guard = { doc: bookKey, sheets: book.worksheets.name() };
    if (q.op === 'target')
      return {
        guard,
        text: '新建工作表，保留已有数据',
        label: 'Excel · 新建工作表',
        writable: true,
      };
    same(q.guard, guard, BOX_CHANGED);
    const data = q.value,
      m = data.matrix;
    if (!m.length || !m[0].length || m.length > 1001 || m[0].length > 40)
      fail('数据表尺寸超出限制。');
    let base =
        String(data.name)
          .replace(/[:\\/?*\[\]]/g, ' ')
          .trim()
          .slice(0, 24) || 'AI 数据',
      name = base,
      i = 2;
    const names = guard.sheets.map((x) => x.toLowerCase());
    while (names.includes(name.toLowerCase())) name = base + ' ' + i++;
    const ws = a.Worksheet({ name });
    book.worksheets.push(ws);
    const added = book.worksheets.byName(name);
    try {
      const r = added.ranges.byName('A1:' + col(m[0].length) + m.length);
      r.formula = m;
      added.ranges.byName('A1:' + col(m[0].length) + '1').fontObject.bold = true;
      for (let j = 0; j < data.formats.length && m.length > 1; j++)
        added.ranges.byName(col(j + 1) + '2:' + col(j + 1) + m.length).numberFormat =
          data.formats[j];
    } catch (e) {
      const alerts = a.displayAlerts();
      try {
        a.displayAlerts = false;
        a.delete(added);
      } finally {
        a.displayAlerts = alerts;
      }
      throw e;
    }
    return;
  }
  const r = q.kind === 'formula' ? a.activeCell : a.selection;
  // Excel's macOS dictionary declares countLarge as null. Collection counts
  // work through JXA; check dimensions too because cells.length can overflow.
  const rows = Number(r.rows.length),
    columns = Number(r.columns.length),
    count = Number(r.cells.length);
  if (rows * columns > 2000 || count > 2000) fail('请把选区缩小到 2,000 个单元格以内。');
  if (
    !Number.isSafeInteger(rows) ||
    !Number.isSafeInteger(columns) ||
    !Number.isSafeInteger(count) ||
    rows < 1 ||
    columns < 1 ||
    count < 1 ||
    rows * columns !== count
  )
    fail('无法确认选区大小，请选择一块连续的单元格区域。');
  const address = String(a.getAddress(r)),
    values = r.value(),
    formula = r.formula();
  const guard = { doc: bookKey, sheet: sheet.name(), address, values, formula };
  const text = limited(
    rangeValue(values) +
      (JSON.stringify(formula) !== JSON.stringify(values) ? '\n公式\n' + rangeValue(formula) : ''),
    BOX_TOO_LONG,
  );
  if (q.op === 'selection' || q.op === 'target')
    return {
      guard,
      text,
      label: 'Excel · ' + sheet.name() + '!' + address,
      writable: q.kind === 'formula',
    };
  same(q.guard, guard, BOX_CHANGED);
  if (q.kind !== 'formula' || count !== 1) fail('请选择一个公式目标单元格。');
  if (optional(() => r.mergeCells(), false) || optional(() => r.hasArray(), false))
    fail('请选择普通单元格，不能覆盖合并区域或数组公式。');
  r.formula = String(q.value);
}
function pptHex(rgb) {
  if (!Array.isArray(rgb) || rgb.length < 3) return null;
  return (
    '#' +
    rgb
      .slice(0, 3)
      .map((c) =>
        Math.round(c > 255 ? c / 257 : c)
          .toString(16)
          .padStart(2, '0'),
      )
      .join('')
      .toUpperCase()
  );
}
function pptBackground(slide) {
  if (slide.followMasterBackground()) return { kind: 'master' };
  const fill = slide.background.fillFormat,
    type = String(fill.fillFormatType());
  if (type === 'fill solid' && !fill.transparency())
    return { kind: 'solid', color: pptHex(fill.foreColor()) };
  if (
    type === 'fill gradient' &&
    String(fill.gradientColorType()) === 'two colors gradient type' &&
    String(fill.gradientStyle()) === 'vertical gradient' &&
    fill.gradientVariant() === 1
  )
    return { kind: 'gradient', from: pptHex(fill.foreColor()), to: pptHex(fill.backColor()) };
  return { kind: 'other', label: type };
}
function pptSetBackground(app, slide, style) {
  if (style.kind === 'master') {
    slide.followMasterBackground = true;
    return;
  }
  const rgb = (hex) => [1, 3, 5].map((i) => parseInt(hex.slice(i, i + 2), 16));
  const fill = slide.background.fillFormat;
  slide.followMasterBackground = false;
  if (style.kind === 'solid') {
    app.solid(fill);
    fill.foreColor = rgb(style.color);
    fill.transparency = 0;
  } else if (style.kind === 'gradient') {
    app.twoColorGradient(fill, { style: 'vertical gradient', variant: 1 });
    fill.foreColor = rgb(style.from);
    fill.backColor = rgb(style.to);
  } else fail('请在 PPTX 工作副本中使用此背景。');
}
function pptSlideIds(doc) {
  return doc.slides.length ? doc.slides.slideID().map(String) : [];
}
function pptSelectedSlideIds(win) {
  const selection = win.selection,
    range = selection.slideRange,
    kind = String(optional(() => selection.selectionType(), ''));
  if (!/slides|shapes|text/.test(kind)) return [];
  // PowerPoint's slide range exposes indexed members but rejects bulk slideID().
  const count = optional(() => range.slides.length, 0);
  if (count) {
    const ids = [];
    for (let i = 0; i < count; i++) {
      const id = optional(() => range.slides[i].slideID(), null);
      if (!id) return [];
      ids.push(String(id));
    }
    return ids;
  }
  const owner = /shapes|text/.test(kind) && optional(() => win.view.slide.slideID(), null);
  return owner ? [String(owner)] : [];
}
function pptPageSize(doc) {
  // The PowerPoint scripting dictionary exposes both dimensions in points on the master.
  return optional(() => {
    const width = doc.slideMaster.width(),
      height = doc.slideMaster.height();
    return Number.isFinite(width) && width > 0 && Number.isFinite(height) && height > 0
      ? { width, height }
      : null;
  }, null);
}
function pptInsertTarget(app, selected) {
  const doc = app.activePresentation,
    ids = pptSlideIds(doc);
  if (ids.length > 500) fail('演示稿超过 500 页，请拆分后再插入。');
  const size = pptPageSize(doc);
  if (!size) fail('无法读取当前演示稿的页面尺寸。');
  const target = { slideIds: ids, size };
  if (selected) {
    if (!ids.length) fail('当前演示稿没有页面。可选择「插入当前演示稿末尾」。');
    const anchors = pptSelectedSlideIds(app.activeWindow);
    if (anchors.length !== 1 || !ids.includes(anchors[0]))
      fail('请在 PowerPoint 的缩略图中只选中一页，再插入。');
    target.afterSlideId = anchors[0];
  }
  return { guard: documentKey(doc), target };
}

// Puts slides into the order `wanted`. PowerPoint's AppleScript move command accepts a relative
// insertion location, which the JavaScript scripting bridge cannot express. Slides only move up,
// each checked by its ID and that of the one it goes before.
function pptOrder(dest, name, wanted) {
  const order = pptSlideIds(dest),
    D = $.NSAppleEventDescriptor,
    list = (values) => {
      const made = D.listDescriptor;
      values.forEach((v, i) => made.insertDescriptorAtIndex(v, i + 1));
      return made;
    },
    moves = [];
  if (wanted.length !== order.length || wanted.some((id) => !order.includes(id)))
    fail('插入位置已变化。');
  wanted.forEach((id, i) => {
    const from = order.indexOf(id);
    if (from === i) return;
    moves.push([id, from + 1, order[i], i + 1].map((n) => D.descriptorWithInt32(Number(n))));
    order.splice(i, 0, order.splice(from, 1)[0]);
  });
  if (!moves.length) return;
  const source = [
    'on moveSlides(docName, moves)',
    'tell application "Microsoft PowerPoint"',
    'set dest to presentation docName',
    'repeat with i from 1 to count of moves',
    'set {movedID, fromPlace, nextID, toPlace} to item i of moves',
    'if (slide ID of slide fromPlace of dest) is not movedID then error "source changed"',
    'if (slide ID of slide toPlace of dest) is not nextID then error "anchor changed"',
    'move slide fromPlace of dest to before slide toPlace of dest',
    'end repeat',
    'end tell',
    'end moveSlides',
  ].join('\n');
  const code = (s) => s.split('').reduce((n, c) => n * 256 + c.charCodeAt(0), 0);
  const event = D.appleEventWithEventClassEventIDTargetDescriptorReturnIDTransactionID(
    code('ascr'),
    code('psbr'),
    D.nullDescriptor,
    -1,
    0,
  );
  event.setParamDescriptorForKeyword(D.descriptorWithString('moveSlides'), code('snam'));
  event.setParamDescriptorForKeyword(
    list([D.descriptorWithString(name), list(moves.map(list))]),
    code('----'),
  );
  const error = Ref();
  $.NSAppleScript.alloc.initWithSource(source).executeAppleEventError(event, error);
  if (error[0] && !error[0].isNil()) fail('插入位置已变化。');
  same(wanted, pptSlideIds(dest));
}

// Works through the clipboard, and gives it back as it was. Something copied by the person in the
// meantime stops the work: pasting it would put that into the deck.
function withClipboard(work) {
  ObjC.import('AppKit');
  const board = $.NSPasteboard.generalPasteboard,
    saved = $.NSMutableArray.alloc.init,
    before = Number(board.changeCount);
  let own;
  for (let i = 0; i < board.pasteboardItems.count; i++) {
    const old = board.pasteboardItems.objectAtIndex(i),
      copy = $.NSPasteboardItem.alloc.init;
    for (let j = 0; j < old.types.count; j++) {
      const type = old.types.objectAtIndex(j),
        data = old.dataForType(type);
      if (!data || data.isNil() || !copy.setDataForType(data, type))
        fail('无法暂存当前剪贴板，请使用内嵌窗格插页。');
    }
    saved.addObject(copy);
  }
  try {
    return work({
      board,
      check() {
        if (Number(board.changeCount) !== (own === undefined ? before : own))
          fail('剪贴板已变化，请重新选择插入位置。');
      },
      mine() {
        own = Number(board.changeCount);
      },
    });
  } finally {
    if (own !== undefined && Number(board.changeCount) === own) {
      board.clearContents;
      if (saved.count) board.writeObjects(saved);
    }
  }
}
// What a slide is designed with: the objects of its master, and the fonts and colors of its theme.
// PowerPoint has no name or number for a design here.
function pptDesign(slide) {
  const { shapes, theme } = { shapes: slide.slideMaster.shapes, theme: slide.slideMaster.theme };
  return JSON.stringify([
    shapes.name(),
    optional(() => shapes.leftPosition(), null),
    optional(() => shapes.top(), null),
    optional(() => theme.themeFontScheme.majorThemeFonts.name(), null),
    optional(() => theme.themeFontScheme.minorThemeFonts.name(), null),
    optional(() => theme.themeColorScheme.themeColors.RGB(), null),
  ]);
}
// A pasted slide gets the first design of a presentation. Whether this one has another.
const pptOtherDesign = (doc, slide) => pptDesign(slide) !== pptDesign(doc);
const SLIDE_LOOKS =
  '这个窗口没法原样恢复这一页的背景或母版，所以没有删除或复制它。请用 PowerPoint 里的窗格来做，或直接在 PowerPoint 中操作。';
// Copies a slide to the end, and gives it what PowerPoint leaves out: its own background, whether it
// shows the drawings of its master, and its layout when that belongs to another design (measured in
// 16.115). Backgrounds can only be set again when they are of one or two colors.
function pptPasteSlide(app, dest, expected, clipboard, slide, { layoutOf, exact = true } = {}) {
  const background = pptBackground(slide),
    drawings = optional(() => slide.displayMasterShapes(), true);
  if (exact && background.kind === 'other') fail(SLIDE_LOOKS);
  clipboard.check();
  app.copyObject(slide);
  clipboard.mine();
  const id = pptPaste(app, dest, expected),
    made = dest.slides[expected.length];
  try {
    // As a reference: PowerPoint doesn't understand the layout itself here.
    if (layoutOf) made.customLayout = layoutOf.customLayout;
    if (/^(solid|gradient)$/.test(background.kind)) {
      pptSetBackground(app, made, background);
      if (exact) same(background, pptBackground(made), SLIDE_LOOKS);
    }
    if (drawings === false) made.displayMasterShapes = false;
  } catch (e) {
    if (exact) {
      app.delete(made);
      throw e;
    }
  }
  return id;
}
// PowerPoint pastes entire slides at the end. Says which ID the new one has.
function pptPaste(app, dest, expected) {
  app.pasteObject(dest);
  const after = pptSlideIds(dest),
    made = after[after.length - 1];
  if (
    after.length !== expected.length + 1 ||
    expected.includes(made) ||
    expected.some((id, n) => id !== after[n])
  )
    fail('插入后的页数或位置核对未通过。');
  return made;
}
// The presentation that was read, by its name: another one may come to the front meanwhile.
function pptNamed(app, guard) {
  same(guard, documentKey(app.activePresentation));
  const dest = app.presentations.byName(guard[0]);
  same(guard, documentKey(dest));
  return dest;
}

function pastePowerPointSlides(app, q) {
  const now = pptInsertTarget(app, Boolean(q.target.afterSlideId));
  same(q.guard, now.guard);
  same(q.target, now.target);
  const before = now.target.slideIds,
    atEnd = q.afterSlideId === undefined,
    // null is the front.
    position = atEnd ? before.length : before.indexOf(q.afterSlideId) + 1;
  if (
    (!atEnd && q.afterSlideId !== null && !position) ||
    (now.target.afterSlideId && now.target.afterSlideId !== q.afterSlideId)
  )
    fail('选中页已变化，请重新选择插入位置。');
  // Bind the original document before opening the temporary source presentation.
  const dest = app.presentations.byName(now.guard[0]),
    ids = () => pptSlideIds(dest);
  const added = [];
  let changed = false;
  withClipboard((clipboard) => {
    try {
      pptOpened(app, q.file, q.count, (source) => {
        for (let i = 0; i < q.count; i++) {
          same(now.guard, documentKey(dest));
          const expected = before.concat(added);
          same(expected, ids());
          changed = true;
          added.push(
            pptPasteSlide(app, dest, expected, clipboard, source.slides[i], { exact: false }),
          );
        }
      });
      const wanted = before.slice(0, position).concat(added, before.slice(position));
      pptOrder(dest, now.guard[0], wanted);
      same(wanted, ids());
    } catch (e) {
      if (changed) {
        // Remove only IDs positively observed as ours. Never delete unrelated slides.
        try {
          for (const id of added.slice().reverse()) {
            const index = ids().indexOf(id);
            if (index >= 0) app.delete(dest.slides[index]);
          }
          same(before, ids());
        } catch (_) {
          fail('可能已插入部分页面，请检查插入位置后再试。');
        }
      }
      throw e;
    }
  });
}
// A presentation of ours, opened from its file for `work` and closed again without saving.
function pptOpened(app, file, count, work) {
  const path = $(file).stringByResolvingSymlinksInPath.js,
    name = $(file).lastPathComponent.js;
  let source;
  try {
    app.open(Path(file));
    const opened = app.presentations.byName(name);
    if ($(String(opened.fullName())).stringByResolvingSymlinksInPath.js !== path)
      fail('无法确认生成页的来源。');
    source = opened;
    if (source.slides.length !== count) fail('导入页数与预览不一致。');
    work(source);
  } finally {
    if (source) optional(() => app.close(source, { saving: 'no' }), null);
  }
}
// An exact copy of a slide, pasted at the end as new slides are, then moved after the slide q.after,
// or to the front without one.
function pptCopy(app, q) {
  const dest = pptNamed(app, q.guard),
    order = pptSlideIds(dest),
    at = q.after === null ? 0 : order.indexOf(q.after) + 1;
  if (!order.includes(q.id) || (q.after !== null && !at)) fail(SLIDE_DELETED);
  const slide = dest.slides[order.indexOf(q.id)],
    layoutOf = pptOtherDesign(dest, slide) ? slide : undefined;
  withClipboard((clipboard) => {
    const made = pptPasteSlide(app, dest, order, clipboard, slide, { layoutOf });
    try {
      pptOrder(dest, q.guard[0], order.slice(0, at).concat(made, order.slice(at)));
    } catch (e) {
      // It isn't where it was asked for, so it goes again.
      const index = pptSlideIds(dest).indexOf(made);
      if (index >= 0) app.delete(dest.slides[index]);
      throw e;
    }
  });
}
// A copied slide is on the clipboard as a package too, a presentation of its own that can be opened
// later on. PowerPoint's other types are pictures, or handles that stop working.
function pptKeepCopy(board, path) {
  const items = board.pasteboardItems;
  for (let i = 0; i < items.count; i++) {
    const item = items.objectAtIndex(i);
    for (let j = 0; j < item.types.count; j++) {
      const type = item.types.objectAtIndex(j);
      if (!/PowerPoint.*Slide/i.test(type.js)) continue;
      const data = item.dataForType(type);
      if (!data || data.isNil() || Number(data.length) < 100) continue;
      const start = data.subdataWithRange($.NSMakeRange(0, 4)).base64EncodedStringWithOptions(0).js;
      // A ZIP package begins with PK\x03\x04.
      if (start === 'UEsDBA==' && data.writeToFileAtomically(path, true)) return;
    }
  }
  fail(NO_COPY);
}
const NO_COPY = 'PowerPoint 没有交出可以留底的页面，没有删除。';
// Which slides those that go get their layouts from when they come back, by their IDs. A pasted
// slide has the first design. The layouts of another can only be had from a slide that stays, and
// PowerPoint doesn't tell those of a template apart. A design goes with the last slide that has it.
function pptLikes(doc, order, going) {
  const at = (id) => doc.slides[order.indexOf(id)],
    first = pptDesign(doc),
    known = {},
    design = (id) => (known[id] = known[id] || pptDesign(at(id))),
    stay = order.filter((id) => !going.includes(id));
  return going.map((id) => {
    const same = (one) => design(one) === design(id),
      kind = String(at(id).layout());
    if (pptBackground(at(id)).kind === 'other') fail(SLIDE_LOOKS);
    if (design(id) === first && (!stay.length || stay.some(same))) return undefined;
    const like =
      design(id) !== first &&
      kind !== 'slide layout custom' &&
      stay.find((one) => String(at(one).layout()) === kind && same(one));
    return like || fail(SLIDE_LOOKS);
  });
}
// A copy of each slide in a folder, and what it takes to put it back.
function pptKeep(app, doc, order, ids, folder) {
  const like = pptLikes(doc, order, ids);
  return withClipboard((clipboard) =>
    ids.map((id, i) => {
      clipboard.check();
      app.copyObject(doc.slides[order.indexOf(id)]);
      clipboard.mine();
      // It says of itself that it may hold macros, and opens as nothing else.
      const file = i + '.pptm';
      pptKeepCopy(clipboard.board, folder + '/' + file);
      return Object.assign({ id, file }, like[i] && { like: like[i] });
    }),
  );
}
// Takes slides out. First a copy of each is kept, so that Undo can bring it back: without one,
// nothing is deleted. Those that were made here needn't come back, and there is no folder.
function pptRemove(app, q) {
  const dest = pptNamed(app, q.guard),
    order = pptSlideIds(dest);
  if (q.ids.some((id) => !order.includes(id))) fail(SLIDE_DELETED);
  const ids = order.filter((id) => q.ids.includes(id)),
    kept = q.folder && pptKeep(app, dest, order, ids, q.folder),
    rest = order.slice();
  same(order, pptSlideIds(dest));
  for (const id of ids.slice().reverse()) {
    const index = rest.indexOf(id);
    app.delete(dest.slides[index]);
    rest.splice(index, 1);
    same(rest, pptSlideIds(dest), '没有删除全部页面。请在 PowerPoint 中撤销后再试。');
  }
  return kept ? { order, kept } : null;
}
// Puts them back, each after the nearest slide before it that is still there: all of them or none,
// so that it can be tried again. Says which IDs they have now. PowerPoint pastes no package that
// somebody else puts on the clipboard, so each is opened from its file and copied from there.
function pptRestore(app, q) {
  const dest = pptNamed(app, q.guard),
    ids = {};
  try {
    withClipboard((clipboard) =>
      q.slides.forEach(({ id, file, after, like }) => {
        same(q.guard, documentKey(dest));
        const order = pptSlideIds(dest),
          anchor = after.map((one) => ids[one] || one).find((one) => order.includes(one)),
          layoutOf = like && dest.slides[order.indexOf(ids[like] || like)];
        pptOpened(app, file, 1, (source) => {
          ids[id] = pptPasteSlide(app, dest, order, clipboard, source.slides[0], { layoutOf });
        });
        order.splice(anchor ? order.indexOf(anchor) + 1 : 0, 0, ids[id]);
        pptOrder(dest, q.guard[0], order);
      }),
    );
  } catch (e) {
    for (const made of Object.values(ids)) {
      const index = pptSlideIds(dest).indexOf(made);
      if (index >= 0) app.delete(dest.slides[index]);
    }
    throw e;
  }
  return { ids };
}
// The colour of a text: what its runs say, since the whole range counts its last paragraph mark,
// which often has no colour of its own, and is then called black. Several colours are black too,
// so black is looked into, and several are none.
function pptTextColor(range) {
  const runs = range.textFlows,
    color = optional(() => runs.font.fontColor(), null);
  if (!color || color.some(Boolean)) return pptHex(color);
  const found = pptHex(color),
    count = Math.min(optional(() => runs.length, 0), 20);
  for (let i = 0; count > 1 && i < count; i++)
    if (pptHex(optional(() => runs[i].font.fontColor(), null)) !== found) return null;
  return found;
}
// What has a fill of its own, and what has only a line: a line itself, or a picture's border. The
// parts of a table, a chart or a group have theirs.
const FILLED = /^shape type (auto|callout|free form|place holder|text box)$/,
  LINED = /^shape type (auto|callout|free form|line|linked picture|picture|place holder|text box)$/;
// The color something is filled with, 'none', or null for a gradient, a picture or a pattern. What
// is fully transparent can't be seen, so it is none too.
function pptFillColor(fill) {
  if (fill.visible === false || fill.transparency === 1) return 'none';
  return fill.visible === true && String(fill.fillFormatType) === 'fill solid'
    ? pptHex(fill.foreColor)
    : null;
}
// The same for an outline, which has no `visible`: one that isn't there has no style. One with a
// gradient can't say how transparent it is and takes no color, so it isn't read at all.
function pptLineColor(line) {
  if (String(line.lineStyle) === 'line style unset' || line.transparency === 1) return 'none';
  return line.transparency >= 0 ? pptHex(line.foreColor) : undefined;
}
const pptRgb = (color) => [1, 3, 5].map((i) => parseInt(color.slice(i, i + 2), 16));
function pptSetFill(app, fill, color, undo) {
  const visible = fill.visible(),
    old = fill.foreColor(),
    clear = fill.transparency(),
    solid = String(fill.fillFormatType()) === 'fill solid';
  undo.push(() => {
    fill.visible = visible;
  });
  if (color === 'none') {
    fill.visible = false;
    return;
  }
  fill.visible = true;
  if (!solid) app.solid(fill);
  else
    undo.push(() => {
      fill.foreColor = old;
      fill.transparency = clear;
    });
  if (clear === 1) fill.transparency = 0;
  fill.foreColor = pptRgb(color);
}
// An outline can't be taken away from here, only made fully transparent. A weight is what adds one:
// a color alone changes nothing.
function pptSetLine(line, color, undo) {
  const there = String(line.lineStyle()) !== 'line style unset',
    old = line.foreColor(),
    clear = line.transparency();
  undo.push(() => {
    line.transparency = there ? clear : 1;
  });
  if (color === 'none') {
    if (there) line.transparency = 1;
    return;
  }
  if (!there) line.lineWeight = 1;
  else {
    undo.push(() => {
      line.foreColor = old;
    });
    if (clear === 1) line.transparency = 0;
  }
  line.foreColor = pptRgb(color);
}
// Which objects on the slide in view are selected, by their place in the pile. Several can have one
// name, as the boxes of a deck made here do, so a name counts only when the places aren't said.
// Each is asked by its number: asked for all of them at once, PowerPoint says they don't exist.
function pptSelected(window, slide, n) {
  const ask = (key) =>
      optional(() => {
        const { shapes } = window.selection.shapeRange;
        return Array.from({ length: shapes.length }, (_, i) => shapes[i][key]());
      }, null),
    places = ask('zOrderPosition'),
    all = places && optional(() => slide.shapes.zOrderPosition(), null);
  if (Array.isArray(all) && all.length === n) return (k) => places.includes(all[k]);
  const names = ask('name') || [];
  return (_k, name) => names.includes(name);
}
function pptReadStyle(shape, range) {
  const font = optional(() => range.font.properties(), {}),
    fontValue = (key) => (key in font ? font[key] : optional(() => range.font[key](), null));
  shape.font = {
    name: fontValue('fontName'),
    size: fontValue('fontSize'),
    bold: fontValue('bold'),
    color: pptTextColor(range),
  };
  shape.alignment = optional(
    () =>
      String(range.paragraphFormat.alignment())
        .replace(/^paragraph align /, '')
        .replace(/^./, (c) => c.toUpperCase()),
    null,
  );
}
// What Apply says when the slides a proposal was made from changed or were deleted. Office.js
// says the same, and neither names the selection: Apply does not read it.
const SLIDES_CHANGED = '页面或内容已变化，尚未应用改动。请重新读取并生成方案。';
const SLIDE_DELETED = '目标页面已经删除，请重新读取。';
// How many objects are read in one go. More, over several slides, are asked for by slide: a
// helper has 95 seconds, and an object takes about an eighth of one.
const ONE_READ = 250;
// Without how things look an object takes about a sixtieth of a second.
const ONE_QUICK_READ = 1200;
// `bare` leaves out how things look: Apply only has to know the objects again. `lean` does so for
// the assistant, which reads the whole deck: all slides but the few that are selected.
function pptSnapshot(a, scope, { reviewed, guard, tooLong, bare, lean } = {}) {
  const doc = a.activePresentation,
    window = a.activeWindow;
  // Apply checks the presentation before it looks for the reviewed slides in it.
  if (guard) same(guard, documentKey(doc));
  const slideIds = pptSlideIds(doc);
  if (slideIds.length > 500) fail('演示稿超过 500 页，请拆分后再编辑。');
  let ids = slideIds,
    selectedShapeIds = [];
  const chosen = lean && !reviewed ? pptSelectedSlideIds(window) : [];
  if (reviewed) {
    // Apply reads the slides the proposal was made from, by ID, whatever is selected now.
    if (reviewed.some((id) => !slideIds.includes(id))) fail(SLIDE_DELETED);
    ids = reviewed;
  } else if (scope === 'selected') {
    ids = pptSelectedSlideIds(window);
    if (!ids.length) fail('无法识别选中页，请在 PowerPoint 的缩略图中选择目标页。');
  }
  const sizes = ids.map((id) => {
    const index = slideIds.indexOf(id);
    if (index < 0) fail('无法识别所选页面。');
    return { id, objects: doc.slides[index].shapes.length };
  });
  const most = lean ? ONE_QUICK_READ : ONE_READ,
    selection = lean && !reviewed && { selected: chosen };
  if (!reviewed && ids.length > 1 && sizes.reduce((n, s) => n + s.objects + 2, 0) > most)
    return {
      guard: documentKey(doc),
      ...selection,
      sizes,
      snapshot: { scope, slideIds, selectedShapeIds, size: pptPageSize(doc) },
    };
  let skipped = 0,
    typing = false;
  const slides = sizes.map(({ id, objects: n }) => {
    const index = slideIds.indexOf(id),
      slide = doc.slides[index];
    const alone = lean ? chosen.length === 1 && chosen[0] === id : ids.length === 1,
      selected =
        !reviewed && (lean || scope === 'selected') && alone ? pptSelected(window, slide, n) : null,
      // A few selected slides are what the request is about.
      brief = lean && !(chosen.length <= 3 && chosen.includes(id)),
      plain = bare || brief;
    // Every question takes PowerPoint about a sixtieth of a second. What belongs to the objects
    // themselves is asked for all of them at once, and what belongs to a text's font together.
    const asked = {},
      of = (key, k) => {
        if (!(key in asked)) asked[key] = optional(() => slide.shapes[key](), null);
        const all = asked[key];
        return Array.isArray(all) && all.length === n ? all[k] : slide.shapes[k][key]();
      };
    const shapes = [];
    for (let k = 0; k < n; k++) {
      const s = slide.shapes[k],
        name = String(of('name', k)),
        shape = {
          id: String(k + 1),
          name,
          type: String(of('shapeType', k)),
          left: of('leftPosition', k),
          top: of('top', k),
          width: of('width', k),
          height: of('height', k),
        };
      if (selected && selected(k, name)) selectedShapeIds.push(shape.id);
      // Asked for all objects at once, PowerPoint answers with nothing for each of them.
      const paint = (kinds, key) =>
          !plain && kinds.test(shape.type) && optional(() => s[key].properties(), null),
        fill = paint(FILLED, 'fillFormat'),
        line = paint(LINED, 'lineFormat');
      if (fill) shape.fill = pptFillColor(fill);
      if (line) shape.line = pptLineColor(line);
      const value = optional(() => s.textFrame.textRange.content(), null);
      if (typeof value === 'string') {
        shape.text = limited(value, tooLong);
        shape.role = /footer|页脚/i.test(name)
          ? 'footer'
          : /title|标题/i.test(name)
            ? 'title'
            : 'body';
        if (!plain) pptReadStyle(shape, s.textFrame.textRange);
      } else skipped++;
      shapes.push(shape);
    }
    // A cursor in a text selects its box as well.
    if (selected)
      typing =
        selectedShapeIds.length === 1 &&
        /text/.test(String(optional(() => window.selection.selectionType(), '')));
    return {
      id,
      index,
      ...(brief && { brief }),
      background: optional(() => pptBackground(slide), undefined),
      title:
        (shapes.find((s) => s.role === 'title' && s.text) || shapes.find((s) => s.text) || {})
          .text || '第 ' + (index + 1) + ' 页',
      shapes,
    };
  });
  return {
    guard: documentKey(doc),
    ...selection,
    snapshot: {
      scope,
      slides,
      slideIds,
      selectedShapeIds,
      ...(typing && { typing }),
      skipped,
      size: pptPageSize(doc),
    },
  };
}
// A model writes \n. PowerPoint has \r between paragraphs and \v within one.
function pptLines(text) {
  return String(text == null ? '' : text).replace(/\r\n?|\v/g, '\n');
}
// Why a change can't be made any more. An object is only a number in the pile here, and one taken
// out from under it changes that. So it has to be recognisable: by its words and its place, or by
// either one while the pile is as it was.
function pptConflict(p, before, pile, shapes) {
  const found = shapes[Number(p.shapeId) - 1];
  if (!found) return 'deleted';
  // As it was read, or as this change made it the last time it was applied.
  const kinds = (list) => JSON.stringify(list.slice(0, pile.length).map((s) => [s.name, s.type])),
    asked = p.text !== undefined && pptLines(found.text) === pptLines(p.text),
    words = asked || pptLines(found.text) === pptLines(before.text),
    at = (key) =>
      found[key] === before[key] ||
      (p[key] !== undefined && Math.abs(found[key] - p[key]) <= 0.15),
    place = at('left') && at('top');
  if (found.name !== before.name || found.type !== before.type) return 'changed';
  if (kinds(shapes) === kinds(pile) ? !words && !place : !words || !place) return 'changed';
  // Words edited since are never overwritten, unless they are the ones asked for.
  return p.text === undefined || words ? undefined : 'changed';
}
function pptChange(app, obj, p, undo) {
  const r = obj.textFrame.textRange;
  function set(target, key, v) {
    const old = target[key]();
    target[key] = v;
    undo.push(() => {
      target[key] = old;
    });
  }
  if (p.text !== undefined) set(r, 'content', p.text);
  if (p.fontName !== undefined) set(r.font, 'fontName', p.fontName);
  if (p.fontSize !== undefined) set(r.font, 'fontSize', p.fontSize);
  if (p.bold !== undefined) set(r.font, 'bold', p.bold);
  if (p.fontColor !== undefined)
    set(
      r.font,
      'fontColor',
      [1, 3, 5].map((i) => parseInt(p.fontColor.slice(i, i + 2), 16)),
    );
  if (p.alignment !== undefined)
    set(r.paragraphFormat, 'alignment', 'paragraph align ' + p.alignment.toLowerCase());
  for (const key of ['left', 'top', 'width', 'height'])
    if (p[key] !== undefined) set(obj, key === 'left' ? 'leftPosition' : key, p[key]);
  if (p.lineColor !== undefined) pptSetLine(obj.lineFormat, p.lineColor, undo);
  // Last: a gradient or a picture that gave way to a color can't be put back from here.
  if (p.fillColor !== undefined) pptSetFill(app, obj.fillFormat, p.fillColor, undo);
}
// What the snapshot leaves out, for slides that are made again: their tables' cells and the theme's
// colours. What PowerPoint won't say is left out, and nothing is changed.
function pptTable(shape) {
  const rows = shape.tableObject.rows,
    count = rows.length,
    table = [];
  if (!count || count > 40) return null;
  let found = false;
  for (let r = 0; r < count; r++) {
    const cells = rows[r].cells,
      texts = [];
    if (cells.length > 12) return null;
    for (let c = 0; c < cells.length; c++) {
      // One cell of a merged pair has no text of its own.
      const text = optional(() => String(cells[c].shape.textFrame.textRange.content()), null);
      if (text !== null) found = true;
      texts.push(text || '');
    }
    table.push(texts);
  }
  return found ? table : null;
}
// In the order of the color scheme: two darks and lights by turns, then the six accents.
function pptThemeColors(slide) {
  const colors = slide.slideMaster.theme.themeColorScheme.themeColors,
    at = (i) => pptHex(colors[i].rgb()),
    accents = [4, 5, 6, 7, 8, 9].map(at);
  return { accents, light: at(1), dark: at(0) };
}
// What is said with a slide, for one that is made again: it goes on with the new slide.
function pptNotes(slide) {
  const places = slide.notesPage.placeHolders;
  for (let k = 0; k < places.length; k++)
    if (
      optional(() => String(places[k].placeholderType()), '') === 'placeholder type body placeholder'
    )
      return String(places[k].textFrame.textRange.content());
  return '';
}
function pptDetails(a, q) {
  const doc = a.activePresentation,
    tables = [];
  same(q.guard, documentKey(doc));
  const slideIds = pptSlideIds(doc);
  if (q.ids.some((id) => !slideIds.includes(id))) fail(SLIDE_DELETED);
  if (q.notes) {
    const notes = {};
    for (const id of q.ids) {
      const text = optional(() => pptNotes(doc.slides[slideIds.indexOf(id)]), '');
      if (text) notes[id] = text;
    }
    return { notes };
  }
  for (const id of q.ids) {
    const shapes = doc.slides[slideIds.indexOf(id)].shapes;
    for (let k = 0; k < shapes.length; k++) {
      const shape = shapes[k];
      if (optional(() => shape.hasTable(), false) !== true) continue;
      const rows = optional(() => pptTable(shape), null);
      if (rows) tables.push({ slideId: id, shapeId: String(k + 1), rows });
    }
  }
  const colors = optional(() => pptThemeColors(doc.slides[slideIds.indexOf(q.ids[0])]), undefined);
  return { tables, ...(colors && { colors }) };
}
const OBJECTS_CHANGED = '对象已经变化，没有删除。请再试一次。';
// Text boxes on top of what is there. The place is set again at the end: PowerPoint fits a box to
// its text while that is written.
function pptWriteTexts(app, q) {
  const doc = pptNamed(app, q.guard),
    order = pptSlideIds(doc);
  if (q.boxes.some(({ slideId }) => !order.includes(slideId))) fail(SLIDE_DELETED);
  for (const { slideId, box } of q.boxes) {
    const slide = doc.slides[order.indexOf(slideId)],
      count = slide.shapes.length,
      { name, left, top, width, height, ...look } = box;
    // Added to the slide's list, as other apps have it, it is a “Parameter error” (16.115).
    app.make({
      new: 'textBox',
      at: slide,
      withProperties: { leftPosition: left, top, width, height },
    });
    if (slide.shapes.length !== count + 1) fail('PowerPoint 没有加上文字，请直接在页面上插入文本框。');
    const shape = slide.shapes[count],
      frame = shape.textFrame;
    shape.name = name;
    frame.wordWrap = true;
    optional(() => (frame.autoSize = 'auto size none'));
    pptChange(app, shape, look, []);
    pptChange(app, shape, { left, top, width, height }, []);
  }
}
// All of the objects or none. The highest number goes first: the others keep theirs that way.
function pptErase(app, q) {
  const doc = pptNamed(app, q.guard),
    order = pptSlideIds(doc);
  const found = q.objects.map(({ slideId, shapeId, name }) => {
    const slide = doc.slides[order.indexOf(slideId)],
      at = Number(shapeId) - 1;
    if (!slide || !(at >= 0 && at < slide.shapes.length)) fail(OBJECTS_CHANGED);
    if (String(slide.shapes[at].name()) !== name) fail(OBJECTS_CHANGED);
    return { slide, at };
  });
  for (const { slide, at } of found.sort((a, b) => b.at - a.at)) app.delete(slide.shapes[at]);
}
function powerpoint(a, q) {
  if (q.op === 'presentationDetails') return pptDetails(a, q);
  if (q.op === 'presentationTarget') return pptInsertTarget(a, q.position === 'selected');
  if (q.op === 'append') return pastePowerPointSlides(a, q);
  if (q.op === 'openDeck') {
    a.open(Path(q.file));
    a.activate();
    return;
  }
  if (q.op === 'presentation')
    return pptSnapshot(a, q.scope, { reviewed: q.ids, guard: q.guard, lean: q.lean });
  if (q.op === 'duplicate') return pptCopy(a, q);
  if (q.op === 'writeTexts') return pptWriteTexts(a, q);
  if (q.op === 'eraseShapes') return pptErase(a, q);
  if (q.op === 'remove') return pptRemove(a, q);
  if (q.op === 'restore') return pptRestore(a, q);
  if (q.op === 'presentationCopy') {
    const current = a.activePresentation,
      path = String(current.fullName());
    if (!current.saved() || !/\.pptx$/i.test(path) || path[0] !== '/')
      fail('请先在 PowerPoint 中将当前演示稿保存为本地 PPTX，再读取工作副本。');
    if (!$.NSFileManager.defaultManager.copyItemAtPathToPathError(path, q.file, null))
      fail('无法读取当前文件，请通过文件选择器打开 PPTX。');
    return;
  }
  const doc = a.activePresentation;
  if (q.op === 'selection') {
    const data = pptSnapshot(a, 'selected', { tooLong: BOX_TOO_LONG });
    if (data.sizes) fail('选区对象过多，请减少选中的页面。');
    const text = data.snapshot.slides
      .map((s) =>
        s.shapes
          .map((sh) => sh.text)
          .filter(Boolean)
          .join('\n'),
      )
      .join('\n');
    if (!text) fail('选中的页面没有可读取的文字。');
    return {
      guard: data.guard,
      label: 'PowerPoint · 选中页面',
      text: limited(text, BOX_TOO_LONG),
      writable: false,
    };
  }
  if (q.op === 'target' || q.op === 'write') {
    const guard = { doc: documentKey(doc), ids: doc.slides.slideID().map(String) };
    if (q.op === 'target')
      return { guard, text: '保留现有页面', label: 'PowerPoint · 末尾添加页面', writable: true };
    same(q.guard, guard, BOX_CHANGED);
    const added = [];
    try {
      for (const spec of q.value) {
        const slide = a.Slide({ layout: 'slide layout text slide' });
        doc.slides.push(slide);
        const last = doc.slides[doc.slides.length - 1];
        added.push(last.slideID());
        last.shapes[0].textFrame.textRange.content = spec.title;
        last.shapes[1].textFrame.textRange.content = spec.bullets.join('\r');
      }
    } catch (e) {
      for (const id of added.reverse()) {
        const i = doc.slides.slideID().indexOf(id);
        if (i >= 0) a.delete(doc.slides[i]);
      }
      throw e;
    }
    return;
  }
  if (q.op !== 'edit') fail('该操作不适用于此 PowerPoint 入口。');
  // The slides the proposal was made from, read by ID. What is selected now does not matter, nor
  // does anything else that changed since, except the words the proposal would overwrite.
  const reviewed = q.snapshot.slides,
    now = pptSnapshot(a, q.snapshot.scope, {
      reviewed: reviewed.map((s) => s.id),
      guard: q.guard,
      bare: true,
    });
  same(q.snapshot.size, now.snapshot.size, SLIDES_CHANGED);
  const namedDoc = a.presentations.byName(q.guard[0]);
  same(q.guard, documentKey(namedDoc));
  let placeOf = (id) => now.snapshot.slides.find((s) => s.id === id).index;
  const backgrounds = (q.proposal.actions || []).map((action) => {
    const target = now.snapshot.slides.find((s) => s.id === action.slideId);
    if (
      action.kind !== 'background' ||
      !target ||
      !target.background ||
      target.background.kind === 'other'
    )
      fail('使用 PPTX 工作副本处理此页面操作。');
    const fill =
      action.fill.kind === 'reference'
        ? (now.snapshot.slides.find((s) => s.id === action.fill.sourceId) || {}).background
        : action.fill;
    if (!fill || !['master', 'solid', 'gradient'].includes(fill.kind))
      fail('请通过 PPTX 工作副本处理图片或模板背景。');
    return { target, fill };
  });
  const left = [],
    changes = [];
  for (const p of q.proposal.changes) {
    const slideOf = (view) => view.find((s) => s.id === p.slideId),
      before = slideOf(reviewed).shapes.find((s) => s.id === p.shapeId),
      why = pptConflict(p, before, slideOf(reviewed).shapes, slideOf(now.snapshot.slides).shapes);
    if (why) left.push({ slideId: p.slideId, shapeId: p.shapeId, why });
    else changes.push(p);
  }
  if (left.length && !changes.length && !backgrounds.length && !q.proposal.slideOrder)
    fail(SLIDES_CHANGED);
  // The order goes first: if it can't be changed, nothing else has been written. It is that of the
  // slides the proposal is about, and the others keep their places.
  if (q.proposal.slideOrder) {
    const previous = now.snapshot.slideIds,
      about = q.proposal.slideOrder.map(String);
    same(q.snapshot.slideIds, previous, SLIDES_CHANGED);
    let at = 0;
    const order = previous.map((id) => (about.includes(id) ? about[at++] : id));
    try {
      pptOrder(namedDoc, q.guard[0], order);
    } catch (e) {
      try {
        pptOrder(namedDoc, q.guard[0], previous);
      } catch (_) {
        fail('请在 PowerPoint 中撤销部分改动并检查目标页面。');
      }
      throw e;
    }
    placeOf = (id) => order.indexOf(id);
  }
  for (const task of backgrounds) {
    const slide = namedDoc.slides[placeOf(task.target.id)];
    try {
      pptSetBackground(a, slide, task.fill);
      same(task.fill, pptBackground(slide));
    } catch (_) {
      optional(() => pptSetBackground(a, slide, task.target.background), null);
      left.push({ slideId: task.target.id, why: 'refused' });
    }
  }
  for (const p of changes) {
    const undo = [];
    try {
      const slide = namedDoc.slides[placeOf(p.slideId)];
      pptChange(a, slide.shapes[Number(p.shapeId) - 1], p, undo);
    } catch (_) {
      // This object is put back and left out. The others go on.
      for (const back of undo.reverse()) optional(back, null);
      left.push({ slideId: p.slideId, shapeId: p.shapeId, why: 'refused' });
    }
  }
  return { left };
}
function run() {
  try {
    const data = $.NSFileHandle.fileHandleWithStandardInput.readDataToEndOfFile;
    const q = JSON.parse(
      ObjC.unwrap($.NSString.alloc.initWithDataEncoding(data, $.NSUTF8StringEncoding)),
    );
    const names = {
      word: 'Microsoft Word',
      excel: 'Microsoft Excel',
      powerpoint: 'Microsoft PowerPoint',
    };
    if (!Object.prototype.hasOwnProperty.call(names, q.host)) fail('未知的 Office 应用。');
    const app = Application(names[q.host]);
    if (!app.running() && q.op !== 'openDeck') fail('请先在 ' + names[q.host] + ' 中打开文档。');
    const value =
      q.op === 'file' ? openFile(app, q.host) : { word, excel, powerpoint }[q.host](app, q);
    return JSON.stringify({ ok: true, value: value == null ? null : value });
  } catch (e) {
    const msg = String(e.message || '');
    const hint = /(-1743|not authorized|not permitted)/i.test(msg)
      ? '请在“系统设置 → 隐私与安全性 → 自动化”允许工作台控制目标 Office 应用。'
      : /[\u3400-\u9fff]/.test(msg)
        ? msg
        : 'Office 未完成操作。请检查当前文档、选区及编辑权限。';
    return JSON.stringify({ ok: false, message: hint });
  }
}
