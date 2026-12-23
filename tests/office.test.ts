import { afterEach, describe, expect, it, vi } from 'vitest';
import { createOfficeBridge } from '../src/office/bridge';
import { createDemoBridge } from '../src/office/demo';
import { wordSelectionWarning } from '../src/office/word-safety';
import { COMPLEX_REPORT, COMPLEX_TABLE } from '../src/office/complex-samples';
import { setUiLanguage } from '../src/i18n';

const wordXml = (content = '<w:p><w:r><w:t>Original</w:t></w:r></w:p>') =>
  `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${content}</w:body></w:document>`;

afterEach(() => vi.unstubAllGlobals());

function office(supported: string[] = []) {
  const document = {
    getSelectedDataAsync: vi.fn((_type, cb) => cb({ status: 'succeeded', value: 'Selected text' })),
    setSelectedDataAsync: vi.fn((_text, _options, cb) => cb({ status: 'succeeded' })),
    addHandlerAsync: vi.fn((_type, _handler, cb) => cb({ status: 'succeeded' })),
    removeHandlerAsync: vi.fn(),
  };
  vi.stubGlobal('Office', {
    context: {
      requirements: {
        isSetSupported: (name: string, version: string) => supported.includes(`${name}:${version}`),
      },
      document,
    },
    CoercionType: { Text: 'text' },
    AsyncResultStatus: { Succeeded: 'succeeded' },
    EventType: { DocumentSelectionChanged: 'selection' },
  });
  return document;
}

describe('Office API version fallback', () => {
  it('keeps basic PowerPoint text processing without newer APIs', async () => {
    office(['TextCoercion:1.1']);
    const bridge = await createOfficeBridge('powerpoint');
    expect(bridge.capabilities).toMatchObject({
      read: true,
      replace: true,
      slides: false,
    });
    expect((await bridge.readSelection()).text).toBe('Selected text');
    await expect(bridge.prepareWrite('slides')).rejects.toThrow('不支持');
  });
  it('only enables slide creation at PowerPointApi 1.4', async () => {
    office(['PowerPointApi:1.4']);
    expect((await createOfficeBridge('powerpoint')).capabilities.slides).toBe(true);
  });
  it('does not offer unsafe replacement when selection events are unavailable', async () => {
    const doc = office(['TextCoercion:1.1']);
    doc.addHandlerAsync.mockImplementation((_type, _handler, cb) => cb({ status: 'failed' }));
    const bridge = await createOfficeBridge('powerpoint');
    expect(bridge.capabilities.replace).toBe(false);
    expect((await bridge.readSelection()).replace).toBeUndefined();
  });
  it('detects movement even when two selected texts happen to be equal', async () => {
    const doc = office(['TextCoercion:1.1']);
    const bridge = await createOfficeBridge('powerpoint');
    const source = await bridge.readSelection();
    const handler = doc.addHandlerAsync.mock.calls[0][1];
    handler();
    const plan = await bridge.prepareWrite('replace', source);
    await expect(plan.commit('updated')).rejects.toThrow('已经变化');
    expect(doc.setSelectedDataAsync).not.toHaveBeenCalled();
  });
  it('detects edits within a PowerPoint selection before writing', async () => {
    const doc = office(['TextCoercion:1.1']);
    const bridge = await createOfficeBridge('powerpoint');
    const source = await bridge.readSelection();
    doc.getSelectedDataAsync.mockImplementation((_type, cb) =>
      cb({ status: 'succeeded', value: 'Edited text' }),
    );
    await expect(source.replace!('updated')).rejects.toThrow('已经变化');
    expect(doc.setSelectedDataAsync).not.toHaveBeenCalled();
  });
  it('writes only after explicit commit and unregisters its own handler', async () => {
    const doc = office(['TextCoercion:1.1']);
    const bridge = await createOfficeBridge('powerpoint');
    const plan = await bridge.prepareWrite('replace', await bridge.readSelection());
    expect(doc.setSelectedDataAsync).not.toHaveBeenCalled();
    await plan.commit('updated');
    expect(doc.setSelectedDataAsync).toHaveBeenCalledWith(
      'updated',
      { coercionType: 'text' },
      expect.any(Function),
    );
    bridge.dispose!();
    expect(doc.removeHandlerAsync).toHaveBeenCalled();
  });
  it('keeps Word text-only fallback readable without enabling untracked rich-text writes', async () => {
    const doc = office(['TextCoercion:1.1']);
    const bridge = await createOfficeBridge('word');
    const source = await bridge.readSelection();
    expect(source.text).toBe('Selected text');
    expect(source.warning).toContain('不支持自动写入排版结果');
    expect(source.replace).toBeUndefined();
    expect(bridge.capabilities).toMatchObject({ read: true, replace: false, insert: false });
    await expect(bridge.prepareWrite('replace', source, '# 中文标题')).rejects.toThrow('不支持');
    await expect(bridge.prepareWrite('insert', source, '# 中文标题')).rejects.toThrow('不支持');
    expect(doc.setSelectedDataAsync).not.toHaveBeenCalled();
  });
});

describe('Word tracked range and stale content protection', () => {
  const leadingBoundary = '<p class="trioWordBefore"><br></p>';
  const trailingBoundary = '<p class="trioWordAfter"><br></p>';
  function setup(boundaryApi = false, desktopApi = false) {
    office([
      'WordApi:1.1',
      ...(boundaryApi ? ['WordApi:1.3'] : []),
      ...(desktopApi ? ['WordApiDesktop:1.3'] : []),
    ]);
    const paragraph = { insertHtml: vi.fn() };
    const boundary = { before: 'After', after: 'Before' };
    const paragraphStart = {},
      paragraphEnd = {};
    const paragraphs = {
      items: [{ style: 'Normal' }, { style: 'Quote' }],
      load: vi.fn(),
      getFirst: () => ({ getRange: () => paragraphStart }),
      getLast: () => ({ getRange: () => paragraphEnd }),
    };
    const point = {
      paragraphs,
      getRange: (_location: string): unknown => point,
      compareLocationWith: vi.fn((other) => ({
        value: other === paragraphStart ? boundary.before : boundary.after,
      })),
    };
    const range = {
      text: 'Original',
      font: { load: vi.fn(), nameFarEast: 'PingFang SC' },
      paragraphs,
      getRange: vi.fn((_location: string) => point),
      load: vi.fn(),
      insertText: vi.fn(),
      insertHtml: vi.fn(),
      insertParagraph: vi.fn(() => paragraph),
      getOoxml: vi.fn(() => ({ value: wordXml() })),
    };
    const context = {
      document: { getSelection: () => range },
      sync: vi.fn().mockResolvedValue(undefined),
      trackedObjects: { add: vi.fn(), remove: vi.fn() },
    };
    vi.stubGlobal('Word', {
      InsertLocation: { replace: 'Replace', end: 'End', after: 'After' },
      run: vi.fn((...args) => args[args.length - 1](context)),
    });
    return { range, context, paragraph, boundary, point, paragraphs };
  }
  it('writes back to the tracked source rather than a later cursor location', async () => {
    const { range, context } = setup();
    const bridge = await createOfficeBridge('word');
    const source = await bridge.readSelection();
    context.document.getSelection = () => ({
      ...range,
      text: 'Different selection',
      insertText: vi.fn(),
    });
    await source.replace!('New text');
    expect(range.insertText).toHaveBeenCalledWith('New text', 'Replace');
    expect(range.insertHtml).not.toHaveBeenCalled();
    await source.dispose!();
    expect(context.trackedObjects.remove).toHaveBeenCalledWith(range);
  });
  it('restores the current East Asian font only on the replaced text in the same batch', async () => {
    const { range, context } = setup(true, true);
    const inserted = { font: { nameAscii: 'Arial', nameFarEast: 'SimSun' } };
    range.insertText.mockReturnValue(inserted);
    range.font.nameFarEast = 'SimHei';
    const source = await (await createOfficeBridge('word')).readSelection();
    // A change of font while reviewing the preview must be respected.
    range.font.nameFarEast = 'PingFang SC';
    const before = context.sync.mock.calls.length;
    await source.replace!('共 126 人到场。');
    expect(range.font.load).toHaveBeenCalledWith('nameFarEast');
    expect(inserted.font).toEqual({ nameAscii: 'Arial', nameFarEast: 'PingFang SC' });
    expect(context.sync).toHaveBeenCalledTimes(before + 2);
  });
  it('does not impose a single font on a mixed selection or request unsupported font APIs', async () => {
    for (const desktop of [true, false]) {
      const { range } = setup(true, desktop);
      if (desktop) range.font.nameFarEast = '';
      const inserted = { font: {} };
      range.insertText.mockReturnValue(inserted);
      const source = await (await createOfficeBridge('word')).readSelection();
      await source.replace!('新文字');
      expect(range.font.load).toHaveBeenCalledTimes(desktop ? 1 : 0);
      expect(inserted.font).toEqual({});
    }
  });
  it('does not apply a plain-text font over formatted Markdown on desktop Word', async () => {
    const { range } = setup(true, true);
    const source = await (await createOfficeBridge('word')).readSelection();
    await source.replace!('保留**强调**。');
    expect(range.insertHtml).toHaveBeenCalledOnce();
    expect(range.insertText).not.toHaveBeenCalled();
    expect(range.font.load).not.toHaveBeenCalled();
  });
  it('refuses to overwrite user edits after generating a preview', async () => {
    const { range } = setup();
    const source = await (await createOfficeBridge('word')).readSelection();
    range.text = 'User changed this';
    await expect(source.replace!('Generated text')).rejects.toThrow('已经变化');
    expect(range.insertText).not.toHaveBeenCalled();
  });
  it('inserts at the reviewed anchor without replacing the selection', async () => {
    const { range } = setup();
    const plan = await (await createOfficeBridge('word')).prepareWrite('insert');
    await plan.commit('New text');
    expect(range.insertText).toHaveBeenCalledWith('New text', 'End');
    expect(range.insertHtml).not.toHaveBeenCalled();
    expect(range.insertParagraph).not.toHaveBeenCalled();
  });
  it('replaces the tracked selection with formatted Chinese Markdown only after confirmation', async () => {
    const { range, context } = setup();
    const bridge = await createOfficeBridge('word');
    const source = await bridge.readSelection();
    const output = '# 季度经营回顾\n\n**重点结论**：保持原始日期。\n\n- 完成复盘\n- 确认计划';
    const plan = await bridge.prepareWrite('replace', source, output);
    expect(plan.warning).toContain('按 Markdown 排版');
    const laterSelection = { ...range, text: 'Later cursor', insertHtml: vi.fn() };
    context.document.getSelection = () => laterSelection;
    expect(range.insertHtml).not.toHaveBeenCalled();
    await plan.commit(output);
    expect(range.insertHtml).toHaveBeenCalledWith(
      expect.stringContaining('季度经营回顾'),
      'Replace',
    );
    const html = range.insertHtml.mock.calls[0][0];
    expect(html).toContain(leadingBoundary + '<h1');
    expect(html.endsWith(trailingBoundary)).toBe(true);
    expect(html).toContain('<h1');
    expect(html).toContain('<strong>重点结论</strong>');
    expect(html).toContain('<li');
    expect(html).not.toContain('# 季度经营回顾');
    expect(range.insertText).not.toHaveBeenCalled();
    expect(range.insertParagraph).not.toHaveBeenCalled();
    expect(range.insertHtml).toHaveBeenCalledTimes(1);
    expect(laterSelection.insertHtml).not.toHaveBeenCalled();
  });
  it.each(['Original paragraph text', ''])(
    'inserts a bounded Markdown block at the exact reviewed range end or cursor (%j)',
    async (before) => {
      const { range, paragraph } = setup();
      range.text = before;
      range.insertParagraph.mockImplementation(() => {
        throw new Error('Must not move insertion after the whole parent paragraph');
      });
      const output = '# 中文标题\n\n正文中的**重点**。';
      const bridge = await createOfficeBridge('word');
      const plan = await bridge.prepareWrite('insert', undefined, output);
      expect(plan.before).toBe(before);
      expect(plan.label).toContain('新起段落');
      expect(range.insertParagraph).not.toHaveBeenCalled();
      await plan.commit(output);
      expect(range.insertParagraph).not.toHaveBeenCalled();
      expect(paragraph.insertHtml).not.toHaveBeenCalled();
      expect(range.insertHtml).toHaveBeenCalledWith(
        expect.stringContaining(leadingBoundary + '<h1'),
        'End',
      );
      expect(range.insertHtml.mock.calls[0][0]).toContain('中文标题');
      expect(range.insertHtml.mock.calls[0][0].endsWith(trailingBoundary)).toBe(true);
      expect(range.insertHtml).toHaveBeenCalledTimes(1);
      expect(range.insertText).not.toHaveBeenCalled();
      expect(range.text).toBe(before);
    },
  );
  it.each(['replace', 'insert'] as const)(
    'keeps inline emphasis in the existing paragraph during %s',
    async (kind) => {
      const { range, paragraph, point, paragraphs } = setup(true);
      const bridge = await createOfficeBridge('word');
      const source = await bridge.readSelection();
      const output = '中文 **重点** 与原文衔接';
      const plan = await bridge.prepareWrite(kind, source, output);
      expect(plan.label).not.toContain('新起段落');
      await plan.commit(output);
      expect(range.insertHtml).toHaveBeenCalledWith(
        '中文 <strong>重点</strong> 与原文衔接',
        kind === 'replace' ? 'Replace' : 'End',
      );
      expect(range.insertHtml).toHaveBeenCalledTimes(1);
      expect(range.insertText).not.toHaveBeenCalled();
      expect(range.insertParagraph).not.toHaveBeenCalled();
      expect(paragraph.insertHtml).not.toHaveBeenCalled();
      expect(point.compareLocationWith).not.toHaveBeenCalled();
      expect(paragraphs.load).not.toHaveBeenCalled();
    },
  );
  it('isolates a list replacement from neighboring paragraph text in one write', async () => {
    const { range } = setup();
    const source = await (await createOfficeBridge('word')).readSelection();
    await source.replace!('- 第一项\n- 第二项');
    const html = range.insertHtml.mock.calls[0][0];
    expect(html).toContain(leadingBoundary + '<ul');
    expect(html.endsWith('</ul>' + trailingBoundary)).toBe(true);
    expect(range.insertHtml).toHaveBeenCalledTimes(1);
    expect(range.insertText).not.toHaveBeenCalled();
    expect(range.insertParagraph).not.toHaveBeenCalled();
  });
  it.each([false, true])(
    'preserves distinct localized paragraph styles around a block replacement (exact boundaries: %s)',
    async (precise) => {
      const { range, paragraphs } = setup(precise);
      paragraphs.items = [{ style: '正文' }, { style: 'QA Edit 自定义' }];
      const source = await (await createOfficeBridge('word')).readSelection();
      await source.replace!('## 新标题\n\n- 新项目');
      const html = range.insertHtml.mock.calls[0][0];
      expect(paragraphs.load).toHaveBeenCalledWith('items/style');
      expect(html).toContain('p.trioWordBefore{mso-style-name:"正文";}');
      expect(html).toContain('p.trioWordAfter{mso-style-name:"QA Edit 自定义";}');
      expect(html).toContain(leadingBoundary + '<h2');
      expect(html.endsWith(trailingBoundary)).toBe(true);
      expect(range.insertHtml).toHaveBeenCalledTimes(1);
      expect(range.insertParagraph).not.toHaveBeenCalled();
    },
  );
  it('uses the end paragraph style on both sides of an insertion into a multi-paragraph selection', async () => {
    const { range, paragraphs } = setup();
    paragraphs.items = [{ style: 'Heading 1' }, { style: 'Quote' }];
    const output = '## 新标题';
    const plan = await (await createOfficeBridge('word')).prepareWrite('insert', undefined, output);
    await plan.commit(output);
    const html = range.insertHtml.mock.calls[0][0];
    expect(html).toContain('p.trioWordBefore{mso-style-name:"Quote";}');
    expect(html).toContain('p.trioWordAfter{mso-style-name:"Quote";}');
    expect(html).not.toContain('Heading 1');
    expect(range.insertHtml).toHaveBeenCalledTimes(1);
  });
  it('escapes document style names as CSS strings without allowing HTML or CSS injection', async () => {
    const { range, paragraphs } = setup(true);
    paragraphs.items = [{ style: 'QA "quoted"\\style\n</style><img src=x>&' }];
    const source = await (await createOfficeBridge('word')).readSelection();
    await source.replace!('## 新标题');
    const html = range.insertHtml.mock.calls[0][0];
    expect(html).toContain(
      'QA \\22 quoted\\22 \\5c style\\a \\3c /style\\3e \\3c img src=x\\3e \\26 ',
    );
    expect(html.match(/<style>/g)).toHaveLength(1);
    expect(html.match(/<\/style>/g)).toHaveLength(1);
    expect(html).not.toContain('<img');
  });
  it('leaves the source untouched if its outside paragraph style cannot be confirmed', async () => {
    const { range, paragraphs } = setup(true);
    paragraphs.items = [];
    const source = await (await createOfficeBridge('word')).readSelection();
    await expect(source.replace!('## 新标题')).rejects.toThrow('无法确认原段落样式');
    expect(range.insertHtml).not.toHaveBeenCalled();
    expect(range.insertParagraph).not.toHaveBeenCalled();
    expect(range.insertText).not.toHaveBeenCalled();
  });
  it.each([
    ['After', 'Before', true, true],
    ['Equal', 'Before', false, true],
    ['After', 'Equal', true, false],
    ['Equal', 'Equal', false, false],
    ['Equal', 'After', false, false],
  ] as const)(
    'adds only necessary boundaries for a Word 1.3 replacement (%s / %s)',
    async (before, after, leading, trailing) => {
      const { range, boundary, point } = setup(true);
      boundary.before = before;
      boundary.after = after;
      const source = await (await createOfficeBridge('word')).readSelection();
      await source.replace!('# 标题\n\n正文');
      const html = range.insertHtml.mock.calls[0][0];
      expect(html.includes(leadingBoundary)).toBe(leading);
      expect(html.endsWith(trailingBoundary)).toBe(trailing);
      expect(html.includes('<style>')).toBe(leading || trailing);
      expect(point.compareLocationWith).toHaveBeenCalledTimes(2);
      expect(range.insertHtml).toHaveBeenCalledTimes(1);
      expect(range.insertParagraph).not.toHaveBeenCalled();
      expect(range.insertText).not.toHaveBeenCalled();
    },
  );
  it('does not add a trailing blank paragraph when inserting a block at document end', async () => {
    const { range, boundary } = setup(true);
    boundary.before = 'After';
    boundary.after = 'Equal';
    const output = '# 文末标题';
    const plan = await (await createOfficeBridge('word')).prepareWrite('insert', undefined, output);
    await plan.commit(output);
    expect(range.getRange).toHaveBeenCalledWith('End');
    const [html, location] = range.insertHtml.mock.calls[0];
    expect(html.includes(leadingBoundary)).toBe(true);
    expect(html.endsWith(trailingBoundary)).toBe(false);
    expect(location).toBe('End');
    expect(range.insertParagraph).not.toHaveBeenCalled();
  });
  it('rejects a stale Markdown insertion anchor before creating any paragraph', async () => {
    const { range, paragraph } = setup();
    const output = '# 标题\n\n正文';
    const plan = await (await createOfficeBridge('word')).prepareWrite('insert', undefined, output);
    range.text = 'User changed this';
    await expect(plan.commit(output)).rejects.toThrow('已经变化');
    expect(range.insertParagraph).not.toHaveBeenCalled();
    expect(paragraph.insertHtml).not.toHaveBeenCalled();
  });
  it.each(['replace', 'insert'] as const)(
    'does not pre-edit or retry the source when the single Markdown %s fails',
    async (kind) => {
      const { range, paragraph, context } = setup(true);
      const bridge = await createOfficeBridge('word');
      const source = await bridge.readSelection();
      const output = '## 新标题\n\n- 新项目';
      const plan = await bridge.prepareWrite(kind, source, output);
      context.sync
        .mockResolvedValueOnce(undefined)
        .mockRejectedValueOnce(new Error('Word import failed'));
      await expect(plan.commit(output)).rejects.toThrow('Word import failed');
      expect(range.insertHtml).toHaveBeenCalledTimes(1);
      expect(range.text).toBe('Original');
      expect(range.insertText).not.toHaveBeenCalled();
      expect(range.insertParagraph).not.toHaveBeenCalled();
      expect(paragraph.insertHtml).not.toHaveBeenCalled();
    },
  );
  it('rechecks protected Word objects before rich-text replacement', async () => {
    const { range } = setup();
    const source = await (await createOfficeBridge('word')).readSelection();
    range.getOoxml.mockReturnValue({ value: wordXml('<w:drawing/>') });
    await expect(source.replace!('# 新标题\n\n**新文字**')).rejects.toThrow('保留结构');
    expect(range.insertHtml).not.toHaveBeenCalled();
    expect(range.insertText).not.toHaveBeenCalled();
  });
  it('isolates report headings in a new paragraph so existing text is not restyled', async () => {
    const { range, context, paragraph } = setup();
    const bridge = await createOfficeBridge('word');
    const raw = JSON.stringify(COMPLEX_REPORT);
    await expect(bridge.prepareWrite('document', undefined, '{}')).rejects.toThrow();
    expect(context.trackedObjects.add).not.toHaveBeenCalled();
    const plan = await bridge.prepareWrite('document', undefined, raw);
    expect(range.insertHtml).not.toHaveBeenCalled();
    expect(range.insertParagraph).not.toHaveBeenCalled();
    await plan.commit(raw);
    expect(range.insertParagraph).toHaveBeenCalledWith('', 'After');
    expect(paragraph.insertHtml).toHaveBeenCalledWith(expect.stringContaining('<table'), 'Replace');
    expect(range.insertHtml).not.toHaveBeenCalled();
    expect(range.insertText).not.toHaveBeenCalled();
    await plan.dispose!();
    expect(context.trackedObjects.remove).toHaveBeenCalledWith(range);
  });
  it.each([
    'tbl',
    'drawing',
    'pict',
    'object',
    'sdt',
    'fldChar',
    'fldSimple',
    'hyperlink',
    'footnoteReference',
    'endnoteReference',
  ])(
    'keeps %s objects available as context without destructive text replacement',
    async (element) => {
      const { range, context } = setup();
      range.getOoxml.mockReturnValue({
        value: wordXml(`<w:${element}/><w:p><w:r><w:t>Original</w:t></w:r></w:p>`),
      });
      const source = await (await createOfficeBridge('word')).readSelection();
      expect(source.text).toBe('Original');
      expect(source.replace).toBeUndefined();
      expect(source.warning).toContain('保留结构');
      expect(context.trackedObjects.add).not.toHaveBeenCalled();
    },
  );
  it('rechecks inserted objects even if the selected text did not change', async () => {
    const { range } = setup();
    const source = await (await createOfficeBridge('word')).readSelection();
    range.getOoxml.mockReturnValue({ value: wordXml('<w:drawing/>') });
    await expect(source.replace!('Replacement')).rejects.toThrow('保留结构');
    expect(range.insertText).not.toHaveBeenCalled();
  });
  it('inspects namespace-aware body content and fails safely on broken OOXML', () => {
    expect(
      wordSelectionWarning(wordXml().replace(/w:/g, 'doc:').replace('xmlns:w', 'xmlns:doc')),
    ).toBeUndefined();
    expect(wordSelectionWarning('<broken')).toContain('无法确认');
    expect(
      wordSelectionWarning(
        wordXml('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"/>'),
      ),
    ).toContain('保留结构');
    expect(
      wordSelectionWarning(
        wordXml().replace('</w:document>', '<w:styles><w:tbl/></w:styles></w:document>'),
      ),
    ).toBeUndefined();
  });
});

describe('Excel structured table creation', () => {
  const ALL = ['ExcelApi:1.1', 'ExcelApi:1.2', 'ExcelApi:1.3', 'ExcelApi:1.7', 'ExcelApi:1.8'];
  /** A new sheet whose columns autofit to `autofit` (points) and whose ranges are recorded. */
  function setup(supported = ['ExcelApi:1.1', 'ExcelApi:1.2'], autofit: number[] = []) {
    office(supported);
    const columns: { format: { columnWidth: number; load: ReturnType<typeof vi.fn> } }[] = [];
    let wrappedWhenRowsFitted: boolean | undefined;
    const range = {
      formulas: [] as unknown[][],
      numberFormat: [] as string[][],
      text: [
        ['A', 'B'],
        ['1', '2'],
      ],
      format: {
        wrapText: false,
        columnWidth: 0,
        autofitRows: vi.fn(() => {
          wrappedWhenRowsFitted = range.format.wrapText;
        }),
        autofitColumns: vi.fn(),
      },
      load: vi.fn(),
      getColumn: vi.fn(
        (c: number) =>
          (columns[c] ??= { format: { columnWidth: autofit[c] ?? 50, load: vi.fn() } }),
      ),
    };
    const totalsRow = { formulas: [] as unknown[][], numberFormat: [] as string[][] };
    const nativeTable = {
      style: '',
      showTotals: false,
      getTotalRowRange: vi.fn(() => totalsRow),
    };
    // Data rows below the header get list validation; the table itself starts at A1.
    const validated: Record<string, { dataValidation: { rule?: unknown } }> = {};
    const newSheet = {
      getRange: vi.fn((address: string) =>
        address.startsWith('A1:') ? range : (validated[address] ??= { dataValidation: {} }),
      ),
      tables: { add: vi.fn(() => nativeTable) },
      freezePanes: { freezeRows: vi.fn() },
      activate: vi.fn(),
    };
    const sheets = {
      items: [{ name: '数据' }, { name: '数据 (2)' }],
      load: vi.fn(),
      add: vi.fn(() => newSheet),
    };
    const context = {
      workbook: {
        worksheets: sheets,
        application: { load: vi.fn(), calculationMode: 'Automatic', calculationState: 'Done' },
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };
    vi.stubGlobal('Excel', {
      run: (callback: (ctx: typeof context) => unknown) => callback(context),
    });
    return {
      range,
      newSheet,
      sheets,
      context,
      nativeTable,
      columns,
      totalsRow,
      validated,
      wrapped: () => wrappedWhenRowsFitted,
    };
  }
  const raw = JSON.stringify({
    name: '数据',
    headers: ['项目', '值'],
    formats: ['text', 'number'],
    rows: [['001', { formula: '=1+1' }]],
  });
  it('previews a unique name and writes only after commit to a new worksheet', async () => {
    const { sheets, newSheet, range, nativeTable } = setup();
    const plan = await (await createOfficeBridge('excel')).prepareWrite('table', undefined, raw);
    expect(plan.label).toContain('数据 (3)');
    expect(plan.label).toContain('A1:B2');
    expect(sheets.add).not.toHaveBeenCalled();
    const outcome = await plan.commit(raw);
    expect(sheets.add).toHaveBeenCalledWith('数据 (3)');
    // The card names the sheet as Excel has it, not as it was asked for.
    expect(outcome && outcome.done?.()).toBe('已新建工作表「数据 (3)」。');
    expect(newSheet.getRange).toHaveBeenCalledWith('A1:B2');
    expect(range.formulas).toEqual([
      ["'项目", "'值"],
      ["'001", '=1+1'],
    ]);
    expect(range.numberFormat).toEqual([
      ['@', '@'],
      ['@', '#,##0.00'],
    ]);
    expect(newSheet.tables.add).toHaveBeenCalledWith('A1:B2', true);
    expect(nativeTable.style).toBe('TableStyleMedium2');
    expect(newSheet.activate).toHaveBeenCalledTimes(1);
  });
  const totalled = JSON.stringify({
    name: '数据',
    headers: ['项目', '收入', '率', '备注'],
    formats: ['text', 'number', 'percent', 'text'],
    rows: [
      ['A', 100, 0.5, 'x'],
      ['B', 200, 0.25, null],
    ],
    totals: [null, 'sum', 'average', null],
  });
  const statuses = JSON.stringify({
    name: '数据',
    headers: ['任务', '状态'],
    formats: ['text', 'text'],
    rows: [
      ['A', '未开始'],
      ['B', '进行中'],
      ['C', '已完成'],
    ],
    options: [null, ['未开始', '进行中', '已完成']],
  });
  async function write(source: string) {
    const plan = await (await createOfficeBridge('excel')).prepareWrite('table', undefined, source);
    await plan.commit(source);
    return plan;
  }

  it('fits columns to content within 60–260pt, wrapping before rows are fitted', async () => {
    const { range, columns, wrapped } = setup(ALL, [20, 300]);
    await write(raw);
    expect(range.format.autofitColumns).toHaveBeenCalled();
    expect(columns.map((column) => column.format.columnWidth)).toEqual([60, 260]);
    expect(range.format.wrapText).toBe(true);
    expect(wrapped()).toBe(true);
  });

  it('freezes the header row', async () => {
    const { newSheet } = setup(ALL);
    await write(raw);
    expect(newSheet.freezePanes.freezeRows).toHaveBeenCalledWith(1);
  });

  it("writes the table's totals row with SUBTOTAL, in the columns' formats", async () => {
    const { nativeTable, totalsRow } = setup(ALL);
    await write(totalled);
    expect(nativeTable.showTotals).toBe(true);
    expect(totalsRow.formulas).toEqual([
      ['合计', '=SUBTOTAL(109,[收入])', '=SUBTOTAL(101,[率])', ''],
    ]);
    expect(totalsRow.numberFormat).toEqual([['General', '#,##0.00', '0.00%', 'General']]);
  });

  it('escapes structured references', async () => {
    const { totalsRow } = setup(ALL);
    await write(
      JSON.stringify({
        name: '数据',
        headers: ['项目', "成本[元]#'"],
        formats: ['text', 'number'],
        rows: [['A', 1]],
        totals: [null, 'sum'],
      }),
    );
    expect(totalsRow.formulas[0][1]).toBe("=SUBTOTAL(109,[成本'[元']'#''])");
  });

  it("adds list validation to a dropdown column's data rows", async () => {
    const { validated } = setup(ALL);
    await write(statuses);
    expect(validated['B2:B4'].dataValidation.rule).toEqual({
      list: { inCellDropDown: true, source: '未开始,进行中,已完成' },
    });
  });

  it('names totals and dropdown columns in the confirmation', async () => {
    setup(ALL);
    const both = JSON.stringify({
      ...JSON.parse(statuses),
      headers: ['任务', '状态'],
      totals: ['count', null],
    });
    const plan = await (await createOfficeBridge('excel')).prepareWrite('table', undefined, both);
    expect(plan.before).toContain('合计行：任务');
    expect(plan.before).toContain('下拉选项：状态');
    expect(plan.before).not.toMatch(/跳过/);
  });

  it('names the steps older Excel skips before writing, and skips them', async () => {
    const { newSheet, nativeTable, validated } = setup();
    const both = JSON.stringify({ ...JSON.parse(statuses), totals: ['count', null] });
    const plan = await write(both);
    expect(plan.before).toMatch(/冻结首行/);
    expect(plan.before).toMatch(/合计行.*下拉选项.*跳过|跳过/);
    expect(plan.before).toContain('下拉选项');
    expect(newSheet.freezePanes.freezeRows).not.toHaveBeenCalled();
    expect(nativeTable.showTotals).toBe(false);
    expect(Object.keys(validated)).toEqual([]);
  });

  it('rejects a name collision or changed payload before creating any worksheet', async () => {
    const { sheets } = setup();
    const plan = await (await createOfficeBridge('excel')).prepareWrite('table', undefined, raw);
    await expect(plan.commit(raw.replace('001', '002'))).rejects.toThrow('确认时');
    sheets.items.push({ name: '数据 (3)' });
    await expect(plan.commit(raw)).rejects.toThrow('名称已被使用');
    expect(sheets.add).not.toHaveBeenCalled();
  });
  it('reports calculated formula errors while acknowledging the sheet was created', async () => {
    const { range } = setup();
    range.text[1][1] = '#DIV/0!';
    const plan = await (await createOfficeBridge('excel')).prepareWrite('table', undefined, raw);
    expect(await plan.commit(raw)).toMatchObject({
      warning: expect.stringContaining('B2 #DIV/0!'),
    });
  });
  it('does not claim validation or change workbook mode when Excel calculation is manual or pending', async () => {
    const { context } = setup();
    context.workbook.application.calculationMode = 'Manual';
    const plan = await (await createOfficeBridge('excel')).prepareWrite('table', undefined, raw);
    expect(await plan.commit(raw)).toMatchObject({
      warning: expect.stringContaining('手动计算模式'),
    });
    expect(context.workbook.application.calculationMode).toBe('Manual');
    office(['ExcelApi:1.1', 'ExcelApi:1.2', 'ExcelApi:1.9']);
    context.workbook.application.calculationMode = 'Automatic';
    context.workbook.application.calculationState = 'Pending';
    const pendingPlan = await (
      await createOfficeBridge('excel')
    ).prepareWrite('table', undefined, raw);
    expect(await pendingPlan.commit(raw)).toMatchObject({
      warning: expect.stringContaining('待完成的计算'),
    });
  });
  it('names the partial worksheet on a write failure and does not retry automatically', async () => {
    const { context, sheets } = setup();
    const plan = await (await createOfficeBridge('excel')).prepareWrite('table', undefined, raw);
    context.sync
      .mockResolvedValueOnce(undefined)
      .mockResolvedValueOnce(undefined)
      .mockRejectedValueOnce(new Error('write failed'));
    await expect(plan.commit(raw)).rejects.toThrow('数据 (3)');
    expect(sheets.add).toHaveBeenCalledTimes(1);
  });
  it('creates the complete 48-row fixture and gates formatting on ExcelApi 1.2', async () => {
    const { range, newSheet } = setup();
    range.text = Array.from({ length: 49 }, () => Array(8).fill('0'));
    const source = JSON.stringify(COMPLEX_TABLE);
    const plan = await (await createOfficeBridge('excel')).prepareWrite('table', undefined, source);
    await plan.commit(source);
    expect(newSheet.getRange).toHaveBeenCalledWith('A1:H49');
    expect(range.formulas).toHaveLength(49);
    expect(range.formulas[48][5]).toBe('=D49-E49');
    office(['ExcelApi:1.1']);
    const legacy = await createOfficeBridge('excel');
    expect(legacy.capabilities.table).toBe(false);
    await expect(legacy.prepareWrite('table', undefined, source)).rejects.toThrow('不支持');
  });
});

describe('Excel single-cell write protection', () => {
  function setup() {
    office(['ExcelApi:1.1']);
    const range = {
      address: 'Sheet1!C7',
      rowCount: 1,
      columnCount: 1,
      formulas: [['=1+1']],
      values: [[2]],
      text: [['2']],
      load: vi.fn(),
      worksheet: { id: 'sheet-id', name: 'Sheet1', load: vi.fn() },
    };
    const getRange = vi.fn(() => range);
    const context = {
      workbook: {
        getSelectedRange: () => range,
        worksheets: { getItem: vi.fn(() => ({ getRange })) },
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };
    vi.stubGlobal('Excel', {
      run: (cb: (ctx: typeof context) => unknown) => cb(context),
    });
    return { range, context, getRange };
  }
  it('uses the captured worksheet ID and address even if selection moves', async () => {
    const { range, context, getRange } = setup();
    const plan = await (await createOfficeBridge('excel')).prepareWrite('formula');
    expect(plan.label).toContain('Sheet1!C7');
    context.workbook.getSelectedRange = () => ({
      ...range,
      address: 'Sheet1!D8',
    });
    await plan.commit('=SUM(A1:A3)');
    expect(context.workbook.worksheets.getItem).toHaveBeenCalledWith('sheet-id');
    expect(getRange).toHaveBeenCalledWith('C7');
    expect(range.formulas).toEqual([['=SUM(A1:A3)']]);
  });
  it('marks a write into a filled cell as an overwrite', async () => {
    const { range } = setup();
    const bridge = await createOfficeBridge('excel');
    expect((await bridge.prepareWrite('formula')).overwrites).toBe(true);
    Object.assign(range, { formulas: [['']], values: [['']], text: [['']] });
    expect((await bridge.prepareWrite('formula')).overwrites).toBeFalsy();
    Object.assign(range, { formulas: [['42']], values: [[42]], text: [['42']] });
    expect((await bridge.prepareWrite('formula')).overwrites).toBe(true);
  });
  it('refuses multi-cell targets, oversized reads and changed values', async () => {
    const { range } = setup();
    const bridge = await createOfficeBridge('excel');
    range.rowCount = 2;
    await expect(bridge.prepareWrite('formula')).rejects.toThrow('一个目标单元格');
    range.rowCount = 3000;
    await expect(bridge.readSelection()).rejects.toThrow('2,000');
    range.rowCount = 1;
    const plan = await bridge.prepareWrite('formula');
    range.values = [[3]];
    await expect(plan.commit('=3+3')).rejects.toThrow('已经变化');
    expect(range.formulas).toEqual([['=1+1']]);
  });
  it('retains numeric precision, formatted dates and percentages, and multiline cell boundaries', async () => {
    const { range } = setup();
    Object.assign(range, {
      address: "'区域 销售'!A1:D2",
      rowCount: 2,
      columnCount: 4,
      values: [
        ['单价', '完成率', '日期', '备注'],
        [1234.5678, 0.12567, 46000, '含\t制表符\n第二行'],
      ],
      text: [
        ['单价', '完成率', '日期', '备注'],
        ['¥1,234.57', '12.6%', '2025-12-09', '含\t制表符\n第二行'],
      ],
      formulas: [
        ['单价', '完成率', '日期', '备注'],
        [1234.5678, '=1/8+0.00067', 46000, '含\t制表符\n第二行'],
      ],
    });
    const source = await (await createOfficeBridge('excel')).readSelection();
    const content = JSON.parse(source.text);
    expect(content.values[1]).toEqual([1234.5678, 0.12567, 46000, '含\t制表符\n第二行']);
    expect(content.displayValues[1][1]).toBe('12.6%');
    expect(content.formulas[1][1]).toBe('=1/8+0.00067');
    expect(source.label).toContain('2 行 × 4 列');
  });
  it('reads formulas with empty displayed results and shows zero or false before overwriting', async () => {
    const { range } = setup();
    Object.assign(range, { values: [['']], text: [['']], formulas: [['=IF(A1="","",A1)']] });
    const bridge = await createOfficeBridge('excel');
    expect(JSON.parse((await bridge.readSelection()).text).formulas[0][0]).toContain('=IF');
    for (const value of [0, false]) {
      Object.assign(range, { values: [[value]], text: [['']], formulas: [[value]] });
      expect((await bridge.prepareWrite('formula')).before).toBe(String(value));
      expect(JSON.parse((await bridge.readSelection()).text).values[0][0]).toBe(value);
    }
  });
  it('reads exactly 2,000 cells without whitespace exhausting the context budget', async () => {
    const { range } = setup();
    Object.assign(range, {
      rowCount: 200,
      columnCount: 10,
      address: 'Sheet1!A1:J200',
      values: Array.from({ length: 200 }, () => Array(10).fill(1)),
      text: Array.from({ length: 200 }, () => Array(10).fill('1')),
      formulas: Array.from({ length: 200 }, () => Array(10).fill(1)),
    });
    const source = await (await createOfficeBridge('excel')).readSelection();
    expect(JSON.parse(source.text).values.flat()).toHaveLength(2000);
    expect(source.text.length).toBeLessThan(30000);
  });
});

describe('Excel formula target', () => {
  const letters = (n: number) => String.fromCharCode(65 + n);
  /** A selected cell E2 beside a region A1:<last column><rows> of header and numbers. */
  function setup(
    supported = ['ExcelApi:1.1', 'ExcelApi:1.2', 'ExcelApi:1.7'],
    rows = 13,
    columns = 4,
  ) {
    office(supported);
    const grid: (string | number)[][] = Array.from({ length: rows }, (_, r) =>
      Array.from({ length: columns }, (_, c) => (r === 0 ? `列${c}` : r * 10 + c)),
    );
    const block = (values: (string | number)[][]) => ({
      values,
      text: values.map((row) => row.map(String)),
      load: vi.fn(),
    });
    const lastColumn = columns <= 26 ? letters(columns - 1) : 'Z';
    const region = {
      address: `Sheet1!A1:${lastColumn}${rows}`,
      rowCount: rows,
      columnCount: columns,
      rowIndex: 0,
      columnIndex: 0,
      load: vi.fn(),
      getCell: (r: number, c: number) => ({
        getResizedRange: (dr: number, dc: number) =>
          block(grid.slice(r, r + dr + 1).map((row) => row.slice(c, c + dc + 1))),
      }),
    };
    const getUsedRange = vi.fn(() => region);
    const cell = {
      address: 'Sheet1!E2',
      rowCount: 1,
      columnCount: 1,
      rowIndex: 1,
      columnIndex: 4,
      load: vi.fn(),
      getSurroundingRegion: vi.fn(() => region),
      worksheet: { id: 'sheet-id', name: 'Sheet1', load: vi.fn(), getUsedRange },
    };
    const context = {
      workbook: { getSelectedRange: () => cell },
      sync: vi.fn().mockResolvedValue(undefined),
    };
    vi.stubGlobal('Excel', { run: (cb: (ctx: typeof context) => unknown) => cb(context) });
    return { cell, grid, getUsedRange };
  }

  it('captures the selected cell and the table around it', async () => {
    setup();
    const target = await (await createOfficeBridge('excel')).formulaTarget!();
    expect(target).toMatchObject({ address: 'Sheet1!E2', worksheetId: 'sheet-id' });
    expect(target.label).toContain('E2');
    expect(target.label).toContain('A1:D13');
    const context = JSON.parse(target.context);
    expect(context).toMatchObject({
      target: 'E2',
      sheet: 'Sheet1',
      table: 'A1:D13',
      rows: 13,
      columns: 4,
    });
    expect(context.values[0]).toEqual(['列0', '列1', '列2', '列3']);
    expect(context.values[12]).toEqual([120, 121, 122, 123]);
    expect(context.displayValues[12]).toEqual(['120', '121', '122', '123']);
  });

  it('refuses a range of cells', async () => {
    const { cell } = setup();
    cell.rowCount = 2;
    await expect((await createOfficeBridge('excel')).formulaTarget!()).rejects.toThrow('一个');
  });

  it('reads the used range as the table without ExcelApi 1.7', async () => {
    const { cell, getUsedRange } = setup(['ExcelApi:1.1', 'ExcelApi:1.2']);
    const target = await (await createOfficeBridge('excel')).formulaTarget!();
    expect(cell.getSurroundingRegion).not.toHaveBeenCalled();
    expect(getUsedRange).toHaveBeenCalled();
    expect(JSON.parse(target.context).table).toBe('A1:D13');
  });

  it('reads the sheet’s data for a cell set apart from the table, such as a total under a gap', async () => {
    const { cell, getUsedRange } = setup();
    cell.address = 'Sheet1!B15';
    cell.getSurroundingRegion.mockReturnValue({
      address: 'Sheet1!B15',
      rowCount: 1,
      columnCount: 1,
      rowIndex: 14,
      columnIndex: 1,
      load: vi.fn(),
      getCell: () => ({ getResizedRange: () => ({ values: [['']], text: [['']], load: vi.fn() }) }),
    } as never);
    const target = await (await createOfficeBridge('excel')).formulaTarget!();
    expect(getUsedRange).toHaveBeenCalled();
    const context = JSON.parse(target.context);
    expect(context).toMatchObject({ target: 'B15', table: 'A1:D13', rows: 13 });
    expect(context.values[0]).toEqual(['列0', '列1', '列2', '列3']);
    expect(target.label).toContain('A1:D13');
  });

  it('samples the header and 30 rows of up to 20 columns, with long cells clipped', async () => {
    const { grid } = setup(undefined, 40, 25);
    grid[1][0] = '长'.repeat(300);
    const { values, displayValues } = JSON.parse(
      (await (await createOfficeBridge('excel')).formulaTarget!()).context,
    );
    expect(values).toHaveLength(31);
    expect(values[0]).toHaveLength(20);
    expect(values[1][0]).toHaveLength(200);
    expect(displayValues[1][0]).toHaveLength(200);
  });

  it('trims a text-heavy table to fewer rows, header first, within the source limit', async () => {
    const { grid } = setup(undefined, 40, 12);
    grid.forEach((row, r) => row.forEach((_, c) => (row[c] = `备注${r}-${c}`.padEnd(150, '…'))));
    const { context } = await (await createOfficeBridge('excel')).formulaTarget!();
    expect(context.length).toBeLessThanOrEqual(20_000);
    const { values, displayValues, rows } = JSON.parse(context);
    expect(rows).toBe(40);
    expect(values[0][0]).toMatch(/^备注0-0/);
    expect(values.length).toBeGreaterThan(1);
    expect(displayValues).toHaveLength(values.length);
  });

  it('is not offered before ExcelApi 1.2', async () => {
    setup(['ExcelApi:1.1']);
    expect((await createOfficeBridge('excel')).formulaTarget).toBeUndefined();
  });

  it('offers the demo its sample cell B6 with the sample table', async () => {
    const target = await createDemoBridge('excel', vi.fn()).formulaTarget!();
    expect(target.address).toMatch(/!B6$/);
    const context = JSON.parse(target.context);
    expect(context).toMatchObject({ target: 'B6', table: 'A1:D5', rows: 5, columns: 4 });
    expect(context.values[4][1]).toBe(468);
    expect(createDemoBridge('word', vi.fn()).formulaTarget).toBeUndefined();
  });
});

describe('Excel formula writes', () => {
  /**
   * A target E2 beside a table A1:D13: E3:E13 below it, E2:E13 the whole fill. Writing a formula
   * into E2 gives it an R1C1 form, which the fill copies into every row below.
   */
  function setup(options: { rows?: number; supported?: string[]; calculationMode?: string } = {}) {
    const rows = options.rows ?? 13;
    office(options.supported ?? ['ExcelApi:1.1', 'ExcelApi:1.2', 'ExcelApi:1.7']);
    const below = {
      address: `Sheet1!E3:E${rows}`,
      formulas: Array.from({ length: rows - 2 }, () => [''] as unknown[]),
      values: Array.from({ length: rows - 2 }, () => [''] as unknown[]),
      formulasR1C1: undefined as unknown,
      load: vi.fn(),
    };
    const writes: string[] = [];
    let formula: unknown = '';
    const target = {
      address: 'Sheet1!E2',
      rowCount: 1,
      columnCount: 1,
      rowIndex: 1,
      columnIndex: 4,
      values: [['']] as unknown[][],
      text: [['']],
      load: vi.fn(),
      get formulas() {
        return [[formula]];
      },
      set formulas(value: unknown[][]) {
        if (options.calculationMode === 'throw') throw new Error('合并单元格无法写入');
        formula = value[0][0];
        writes.push(String(formula));
      },
      get formulasR1C1() {
        return [[`R1C1:${formula}`]];
      },
      getOffsetRange: () => ({ getResizedRange: () => below }),
      getSurroundingRegion: () => region,
      worksheet: { id: 'sheet-id', name: 'Sheet1', load: vi.fn(), getUsedRange: () => region },
    };
    const region = {
      rowIndex: 0,
      columnIndex: 0,
      rowCount: rows,
      columnCount: 4,
      load: vi.fn(),
    };
    const full = {
      text: Array.from({ length: rows - 1 }, () => ['1']),
      load: vi.fn(),
    };
    const ranges: Record<string, unknown> = {
      E2: target,
      [`E3:E${rows}`]: below,
      [`E2:E${rows}`]: full,
    };
    const getRange = vi.fn((address: string) => ranges[address]);
    const application = {
      calculationMode: options.calculationMode === 'Manual' ? 'Manual' : 'Automatic',
      calculationState: 'Done',
      load: vi.fn(),
    };
    const context = {
      workbook: {
        // Writes never use the selection once a target was captured.
        getSelectedRange: () => ({ ...target, address: 'Sheet1!H9' }),
        worksheets: { getItem: vi.fn(() => ({ getRange })) },
        application,
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };
    vi.stubGlobal('Excel', { run: (cb: (ctx: typeof context) => unknown) => cb(context) });
    const captured = {
      address: 'Sheet1!E2',
      worksheetId: 'sheet-id',
      context: '{}',
      label: 'Sheet1!E2 · 表格 A1:D13',
    };
    const prepare = async () =>
      (await createOfficeBridge('excel')).prepareWrite('formula', undefined, undefined, captured);
    return { target, below, full, writes, getRange, prepare };
  }

  it('offers the target cell alone or the column down to the end of the table', async () => {
    const { prepare } = setup();
    const plan = await prepare();
    expect(plan.label).toContain('Sheet1!E2');
    expect(plan.choices?.map((choice) => choice.id)).toEqual(['cell', 'column']);
    expect(plan.choices![1].label).toContain('E2:E13');
    expect(plan.choices![1].label).toContain('12 行');
  });

  it('does not mark an empty target as an overwrite', async () => {
    const { prepare } = setup();
    expect((await prepare()).overwrites).toBeFalsy();
  });

  it('writes only the captured cell, even after the selection moved', async () => {
    const { prepare, writes, below } = setup();
    await (await prepare()).commit('=B2-C2', 'cell');
    expect(writes).toEqual(['=B2-C2']);
    expect(below.formulasR1C1).toBeUndefined();
  });

  it("fills the column with the target's R1C1 formula, so each row follows its row", async () => {
    const { prepare, writes, below } = setup();
    const outcome = await (await prepare()).commit('=B2-C2', 'column');
    expect(writes).toEqual(['=B2-C2']);
    expect(below.formulasR1C1).toEqual(Array.from({ length: 11 }, () => ['R1C1:=B2-C2']));
    expect(outcome && outcome.done?.()).toContain('E2:E13');
  });

  it('keeps data below the target: no column fill, and says why', async () => {
    const { prepare, below } = setup();
    below.values[5] = [7];
    below.formulas[5] = [7];
    const plan = await prepare();
    expect(plan.choices).toBeUndefined();
    expect(plan.warning).toContain('E8');
  });

  it('names formulas a column fill would replace', async () => {
    const { prepare, below } = setup();
    below.formulas[0] = ['=1'];
    below.values[0] = [1];
    const plan = await prepare();
    expect(plan.choices![1].warning).toContain('E3');
    setUiLanguage('en');
    try {
      expect((await prepare()).choices![1].warning).toBe('Replaces 1 existing formula: E3.');
    } finally {
      setUiLanguage('zh-CN');
    }
  });

  it('leaves the column fill out for tables over 5,000 rows', async () => {
    const { prepare } = setup({ rows: 6002 });
    const plan = await prepare();
    expect(plan.choices).toBeUndefined();
    expect(plan.warning).toContain('5,000');
  });

  it('reports formula errors with their cells, and manual calculation as unverified', async () => {
    const errored = setup();
    errored.full.text[3] = ['#DIV/0!'];
    const outcome = await (await errored.prepare()).commit('=B2/C2', 'column');
    expect(outcome && outcome.warning).toContain('E5');
    const manual = setup({ calculationMode: 'Manual' });
    const unverified = await (await manual.prepare()).commit('=B2/C2', 'cell');
    expect(unverified && unverified.warning).toContain('手动');
  });

  it('refuses a fill whose cells changed after the dialog opened, before writing anything', async () => {
    const { prepare, below, writes } = setup();
    const plan = await prepare();
    below.values[6] = ['新数据'];
    await expect(plan.commit('=B2-C2', 'column')).rejects.toThrow('已经变化');
    expect(writes).toEqual([]);
  });

  it('rejects the commit when Excel refuses the write', async () => {
    const { prepare } = setup({ calculationMode: 'throw' });
    await expect((await prepare()).commit('=B2-C2', 'cell')).rejects.toThrow('合并单元格');
  });
});

describe('PowerPoint outline write boundaries', () => {
  function setup(modern = false) {
    office(['PowerPointApi:1.4', ...(modern ? ['PowerPointApi:1.10'] : [])]);
    const existingDelete = vi.fn();
    const newPlaceholderDeletes: ReturnType<typeof vi.fn>[] = [];
    const textBoxes: {
      text: string;
      options: unknown;
      textFrame: {
        textRange: { font: Record<string, unknown> };
        autoSizeSetting?: string;
      };
    }[] = [];
    const slides = [
      {
        id: 'existing-slide',
        shapes: {
          items: [{ delete: existingDelete }],
          load: vi.fn(),
          addTextBox: vi.fn(),
        },
      },
    ];
    const collection = {
      get items() {
        return [...slides];
      },
      load: vi.fn(),
      getCount: () => ({ value: slides.length }),
      add: vi.fn(() => {
        const remove = vi.fn();
        newPlaceholderDeletes.push(remove);
        slides.push({
          id: `new-${slides.length}`,
          shapes: {
            items: [{ delete: remove }],
            load: vi.fn(),
            addTextBox: vi.fn((text, options) => {
              const shape = {
                text,
                options,
                textFrame: { textRange: { font: {} } },
              };
              textBoxes.push(shape);
              return shape;
            }),
          },
        });
      }),
      getItemAt: (index: number) => slides[index],
      getItem: vi.fn((id: string) => slides.find((slide) => slide.id === id)!),
    };
    const context = {
      presentation: {
        slides: collection,
        pageSetup: { slideWidth: 540, slideHeight: 960, load: vi.fn() },
      },
      sync: vi.fn().mockResolvedValue(undefined),
    };
    vi.stubGlobal('PowerPoint', {
      run: (callback: (ctx: typeof context) => unknown) => callback(context),
    });
    return { slides, collection, context, existingDelete, textBoxes, newPlaceholderDeletes };
  }
  it('validates before adding slides and leaves existing content untouched', async () => {
    const { slides, collection, existingDelete, textBoxes, newPlaceholderDeletes } = setup();
    const plan = await (await createOfficeBridge('powerpoint')).prepareWrite('slides');
    await expect(plan.commit('{"slides":[]}')).rejects.toThrow();
    expect(collection.add).not.toHaveBeenCalled();
    await plan.commit(
      JSON.stringify({
        slides: [
          { title: 'A', bullets: ['One'] },
          { title: 'B', bullets: ['Two'] },
        ],
      }),
    );
    expect(slides).toHaveLength(3);
    expect(existingDelete).not.toHaveBeenCalled();
    expect(textBoxes.map((box) => box.text)).toEqual(['A', '• One', 'B', '• Two']);
    expect(
      textBoxes.every((box) => box.textFrame.autoSizeSetting === 'AutoSizeTextToFitShape'),
    ).toBe(true);
    expect(newPlaceholderDeletes.every((remove) => remove.mock.calls.length === 1)).toBe(true);
  });
  it('stops before deleting any shapes if another edit changes the page order during creation', async () => {
    const { slides, context, existingDelete, newPlaceholderDeletes } = setup();
    let syncs = 0;
    context.sync.mockImplementation(async () => {
      if (++syncs === 2) slides.reverse();
    });
    const plan = await (await createOfficeBridge('powerpoint')).prepareWrite('slides');
    await expect(
      plan.commit(JSON.stringify({ slides: [{ title: '新页', bullets: ['要点'] }] })),
    ).rejects.toThrow('页序发生变化');
    expect(existingDelete).not.toHaveBeenCalled();
    expect(newPlaceholderDeletes[0]).not.toHaveBeenCalled();
  });
  it('reserves readable line spacing before native auto-fit for dense Chinese slides', async () => {
    const { context, textBoxes } = setup(true);
    context.presentation.pageSetup.slideWidth = 720;
    context.presentation.pageSetup.slideHeight = 540;
    const plan = await (await createOfficeBridge('powerpoint')).prepareWrite('slides');
    await plan.commit(
      JSON.stringify({
        slides: [
          { title: '验收范围', bullets: ['保留原始资料', '核对全部数据'] },
          {
            title: '复杂项目验收'.repeat(8),
            bullets: Array.from({ length: 5 }, () => '验收数据完整性'.repeat(21)),
          },
        ],
      }),
    );
    expect(textBoxes[0].textFrame.textRange.font.size).toBe(28);
    expect(textBoxes[1].textFrame.textRange.font.size).toBe(16);
    expect(textBoxes[2].textFrame.textRange.font.size).toBeGreaterThanOrEqual(18);
    expect(textBoxes[2].textFrame.textRange.font.size).toBeLessThan(28);
    expect(textBoxes[3].textFrame.textRange.font.size).toBe(12);
    expect(textBoxes[3].textFrame.autoSizeSetting).toBe('AutoSizeTextToFitShape');
  });
  it('creates twelve dense slides by ID within a portrait presentation', async () => {
    const { context, textBoxes, collection, existingDelete } = setup(true);
    const plan = await (await createOfficeBridge('powerpoint')).prepareWrite('slides');
    await plan.commit(
      JSON.stringify({
        slides: Array.from({ length: 12 }, (_, i) => ({
          title: `第 ${i + 1} 页`,
          bullets: Array(5).fill('长内容'.repeat(50)),
        })),
      }),
    );
    expect(textBoxes).toHaveLength(24);
    expect(collection.getItem).toHaveBeenCalledTimes(12);
    for (const box of textBoxes) {
      const rect = box.options as { left: number; top: number; width: number; height: number };
      expect(rect.left + rect.width).toBeLessThanOrEqual(context.presentation.pageSetup.slideWidth);
      expect(rect.top + rect.height).toBeLessThanOrEqual(
        context.presentation.pageSetup.slideHeight,
      );
    }
    expect(existingDelete).not.toHaveBeenCalled();
  });
});
