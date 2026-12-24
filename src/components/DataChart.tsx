import type { PresentationInsertTarget } from '../presentation/types';
import { t, getUiLanguage } from '../i18n';
import {
  useEffect,
  useImperativeHandle,
  useMemo,
  useRef,
  useState,
  type ReactNode,
  type Ref,
} from 'react';
import { Download, Info, PencilLine, Sparkles } from '../ui/icons';
import {
  CHART_FORMS,
  chartData,
  formLabel,
  tableFromText,
  tableSlideFits,
  tableText,
  type ChartForm,
} from '../presentation/charts';
import { allTables } from '../presentation/content';
import { chartColumns } from '../presentation/plan';
import { materialMessages } from '../presentation/materials';
import {
  parseTextChart,
  sourceText,
  strayFigures,
  textChartMessages,
  type TextChart,
} from '../presentation/text-data';
import { fields, json, text } from '../presentation/validation';
import { DEFAULT_THEME, downloadPresentation, renderDeck, WIDE } from '../presentation/render';
import type {
  ChartData,
  ChartKind,
  DeckContent,
  MaterialContext,
  MaterialTable,
} from '../presentation/types';
import { ChartPreview } from './PresentationPreview';
import {
  englishCount,
  type CardHandle,
  type CardStatus,
  type PresentationRuntime,
  type Variant,
} from './presentation-runtime';
import {
  appendEditingTurn,
  buildEditingFollowUp,
  type EditingTurn,
} from '../core/editing-conversation';
import { EditingConversation } from './EditingConversation';
import { MessageBar } from '../ui/MessageBar';
import { useWideLayout } from '../shell/useWideLayout';
import { AutoGrowTextarea } from '../ui/AutoGrowTextarea';
import { Button } from '../ui/Button';
import type { TextSource } from './assistant/powerpoint/read';
import { TextDataNote } from './workbench/figure-notes';
import { InsertBar, type InsertBarProps } from './presentation/InsertBar';
import { plainFrame, type CardFrame } from './presentation/card-frame';

/** A table's cells as the model gets them back: plain numbers as numbers, blanks as null. */
const cellsOf = (table: MaterialTable) =>
  table.rows.map((row) =>
    row.map((cell, i) =>
      cell === ''
        ? null
        : i && typeof cell === 'string' && /^-?\d+(?:\.\d+)?$/.test(cell)
          ? Number(cell)
          : cell,
    ),
  );

/** The columns a table's chart starts from: the first two, or the first ones that make a chart. */
function firstColumns(table: MaterialTable | undefined) {
  const usual = { category: 0, series: [1] };
  if (!table) return usual;
  const rows = { ...table, rows: table.rows.slice(0, 12) };
  try {
    chartData(rows, usual.category, usual.series, 'column');
    return usual;
  } catch {
    return chartColumns(rows) ?? usual;
  }
}

const tooLong = () =>
  t(
    '单页表格最多 6 列、10 行，单元格最多 80 字符；请选择精简数据。',
    'A table slide supports up to 6 columns, 10 rows and 80 characters per cell. Use a smaller table.',
  );

export function DataChart({
  context,
  access,
  busy,
  run,
  request,
  notify,
  modelStamp,
  demo,
  sources,
  variant = 'page',
  entry,
  handle,
  onStatus,
  frame = plainFrame,
}: PresentationRuntime & {
  /** The sources picker, shown first in the inputs. */
  sources?: ReactNode;
  /** A card in the thread: recommends from `entry`, takes replies through `handle`. */
  variant?: Variant;
  /** The sent request, and its data: `'paste'` with a pasted table, a file table's id, or the
      text that the model takes a table from. */
  entry?: { words: string; source: string; pasted: string; text?: TextSource };
  handle?: Ref<CardHandle>;
  onStatus?: (status: CardStatus) => void;
  /** Puts a card's parts in the card around it. */
  frame?: CardFrame;
}) {
  const card = variant === 'card';
  const wide = useWideLayout();
  const prose = entry?.text;
  // A chart from a slide goes in beside it, so it looks like it.
  const look = prose?.look ?? DEFAULT_THEME;
  const tables = allTables(context),
    [source, setSource] = useState(entry?.source ?? 'paste'),
    [pasted, setPasted] = useState(entry?.pasted ?? ''),
    [customTitle, setTitle] = useState<string>(),
    [form, setForm] = useState<ChartForm>('column'),
    [unit, setUnit] = useState('');
  // Data taken from text: the figures the text doesn't have. Undefined until there is any.
  const [stray, setStray] = useState<string[]>(),
    [editingData, setEditingData] = useState(false);
  // How many columns the data had when it was last a whole table.
  const columnCount = useRef(0);
  const dataField = useRef<HTMLTextAreaElement>(null),
    editButton = useRef<HTMLButtonElement>(null);
  const [columns] = useState(() => {
    if (!card || prose) return firstColumns(undefined);
    try {
      return firstColumns(
        source === 'paste' ? tableFromText(pasted) : tables.find(({ id }) => id === source),
      );
    } catch {
      return firstColumns(undefined);
    }
  });
  const [category, setCategory] = useState(columns.category),
    [series, setSeries] = useState(columns.series),
    [startInput, setStartInput] = useState('1'),
    [lengthInput, setLengthInput] = useState('12'),
    [reason, setReason] = useState(''),
    [confirm, setConfirm] = useState(false),
    [inserted, setInserted] = useState('');
  const [after, setAfter] = useState(''),
    [location, setLocation] = useState<{ target: PresentationInsertTarget; id: string }>(),
    // The slide the chart went in after, counted before it did; 0 at the end.
    [insertedAfter, setInsertedAfter] = useState(0);
  // 返回预览 returns focus to the button that opened the confirmation.
  const insertFrom = useRef<HTMLElement | null>(null);
  async function reviewInsertion() {
    if (!after || !access) {
      setLocation(undefined);
      setConfirm(true);
      return;
    }
    await run(t('核对插入页码', 'Checking insertion point'), async () => {
      const target = await access.prepareInsert(),
        page = Number(after);
      if (!Number.isInteger(page) || page < 1 || page > target.slideIds.length)
        throw Error(t('请输入当前稿中存在的页码。', 'Enter a slide number in the current deck.'));
      setLocation({ target, id: target.slideIds[page - 1] });
      setConfirm(true);
    });
  }
  const [turns, setTurns] = useState<EditingTurn[]>([]),
    [followUp, setFollowUp] = useState(''),
    [conversationStamp, setConversationStamp] = useState('');
  const title = customTitle ?? t('业务数据对比', 'Business comparison');
  const language = getUiLanguage();
  const start = Number(startInput),
    length = Number(lengthInput);
  const parsed = useMemo((): {
    table?: MaterialTable;
    originalRows?: number;
    /** What a chart draws; a table slide shows the table itself. */
    data?: ChartData;
    error: string;
  } => {
    try {
      if (
        !Number.isInteger(start) ||
        start < 1 ||
        start > 1000 ||
        !Number.isInteger(length) ||
        length < 1 ||
        length > 30
      )
        throw new Error(
          t(
            '起始行请输入 1–1,000，纳入行数请输入 1–30。',
            'Enter a starting row from 1 to 1,000 and a row count from 1 to 30.',
          ),
        );
      const original =
        source === 'paste' ? tableFromText(pasted) : tables.find((t) => t.id === source);
      if (!original) throw new Error(t('请重新选择素材表格。', 'Select the source table again.'));
      if (start > original.rows.length)
        throw new Error(
          t(
            `起始数据行超过总行数 ${original.rows.length}。`,
            `The starting row exceeds the ${original.rows.length} data rows available.`,
          ),
        );
      const table: MaterialTable = {
        ...original,
        rows: original.rows.slice(start - 1, start - 1 + length),
      };
      const originalRows = original.rows.length;
      if (form !== 'table')
        return { table, originalRows, data: chartData(table, category, series, form), error: '' };
      if (!tableSlideFits(table)) throw new Error(tooLong());
      return { table, originalRows, error: '' };
    } catch (e) {
      return { error: e instanceof Error ? e.message : t('数据无效。', 'Invalid data.') };
    }
  }, [source, pasted, context, start, length, category, series, form, language]);
  // What an inserted chart was made from. A pasted table's name is only a label in the
  // interface language, so it doesn't make the chart another one.
  const fingerprint = JSON.stringify([
    source,
    pasted,
    after,
    parsed.table && { ...parsed.table, name: '' },
    category,
    series,
    form,
    title,
    unit,
  ]);
  const dataStamp = JSON.stringify([source, pasted, parsed.table, category, series, modelStamp]);
  // A card's reply works on the data as it stands. The page asks before going on from other data.
  const conversationOutdated =
    !card && Boolean(conversationStamp && conversationStamp !== dataStamp);
  function reset() {
    setConfirm(false);
    setReason('');
  }
  /**
   * New rows for the data, typed or pasted. Columns that went are no longer charted, and one
   * added to data from text is, as the ones it came with were.
   */
  function changeRows(value: string) {
    setPasted(value);
    reset();
    let count: number;
    try {
      count = tableFromText(value).headers.length;
    } catch {
      // Half typed. The columns settle once it is a table again.
      return;
    }
    const added = prose ? count - (columnCount.current || count) : 0;
    columnCount.current = count;
    const names = category < count ? category : 0;
    const next = [
      ...series,
      ...Array.from({ length: Math.max(0, added) }, (_, i) => count - added + i),
    ].filter((i) => i < count && i !== names);
    setCategory(names);
    setSeries(next.length ? next.slice(0, 6) : [names ? 0 : 1]);
  }
  /** `words`, a card's request, go with its first recommendation, so it can follow them. */
  function recommendationMessages(words = '') {
    return materialMessages(
      { materials: [], includeImages: false },
      t(
        '你是数据可视化助手。根据提供的数据推荐图表类型与简明标题，不修改数字。只返回 JSON：{"type":"column|bar|line|pie|doughnut|table","title":"≤64字符","reason":"≤300字符"}。饼图和圆环图只能一个系列、最多8个分类，不能包含负数、空值或全零；趋势适用折线，比较适用柱形或条形；用户要表格时用 table，最多6列10行。',
        'Recommend a chart type and concise title for the supplied data without changing any numbers. Return only JSON with type (column, bar, line, pie, doughnut or table), title (up to 64 characters), and reason (up to 300 characters). Pie and doughnut charts require one complete nonnegative series, at most 8 categories and a positive total. Use a line for trends and bars or columns for comparisons. Use table when the user asks for a table, with at most 6 columns and 10 rows.',
      ),
      {
        title,
        unit,
        data: parsed.data ?? (parsed.table && { ...parsed.table, id: undefined }),
        ...(words.trim() && { instruction: words.trim() }),
      },
    );
  }
  function parseRecommendation(raw: string) {
    const result = json(raw);
    fields(result, ['type', 'title', 'reason'], t('图表建议', 'Chart recommendation'));
    if (result.type !== 'table')
      chartData(parsed.table!, category, series, result.type as ChartKind);
    else if (!tableSlideFits(parsed.table!)) throw new Error(tooLong());
    return {
      type: result.type as ChartForm,
      title: text(result.title, 64, t('图表标题', 'Chart title')),
      reason: text(result.reason, 300, t('推荐理由', 'Recommendation')),
    };
  }
  /** A chart's settings and data, as the model gives and gets them: the columns it shows. */
  const answer = (
    chart: Omit<TextChart, 'table'>,
    table: MaterialTable,
    columns = table.headers.map((_, i) => i),
  ) =>
    JSON.stringify({
      type: chart.form,
      title: chart.title,
      reason: chart.reason,
      unit: chart.unit,
      headers: columns.map((i) => table.headers[i]),
      rows: cellsOf(table).map((row) => columns.map((i) => row[i])),
    });
  /**
   * Puts a table taken from text where a pasted one would be: from there on it is one. Its
   * figures are looked for in the text, in what the person said, and in their own corrections.
   */
  function accept(result: TextChart, said: string[]) {
    const own = parsed.table
      ? strayFigures(parsed.table, '').filter((figure) => !stray?.includes(figure))
      : [];
    setStray(
      demo ? [] : strayFigures(result.table, sourceText(prose!.context, ...said, own.join(' '))),
    );
    setSource('paste');
    setPasted(tableText(result.table));
    setStartInput('1');
    setLengthInput('30');
    setCategory(0);
    setSeries(result.table.headers.slice(1).map((_, i) => i + 1));
    columnCount.current = result.table.headers.length;
    setForm(result.form);
    setUnit(result.unit);
    setTitle(result.title);
    setReason(result.reason);
    setConfirm(false);
    setEditingData(false);
    setConversationStamp('text');
  }
  /** The first run on text: its figures as a table, with the chart that shows them. */
  async function takeFromText(words: string) {
    await run(
      t('从文字整理数据', 'Taking the figures from the text'),
      async (signal) => {
        const raw = await request(
          textChartMessages(prose!.context, words),
          signal,
          JSON.stringify({
            type: 'column',
            title: t('客户响应时间缩短到三分之一', 'Response time fell to a third'),
            reason: t(
              '固定演示：用柱形图比较前后两个数字。',
              'Fixed demo: columns compare the two figures.',
            ),
            unit: t('小时', 'hours'),
            headers: [t('阶段', 'Stage'), t('响应时间', 'Response time')],
            rows: [
              [t('之前', 'Before'), 24],
              [t('现在', 'Now'), 8],
            ],
          }),
        );
        if (signal.aborted) return;
        const result = parseTextChart(raw);
        accept(result, [words]);
        setTurns([{ instruction: words, result: answer(result, result.table) }]);
      },
      true,
    );
  }
  async function recommend(words = '') {
    if (!parsed.table) return;
    await run(
      t('根据数据推荐图表', 'Recommending a chart'),
      async (signal) => {
        const raw = await request(
          recommendationMessages(words),
          signal,
          JSON.stringify({
            type: 'column',
            title: t('业务数据对比 · 演示建议', 'Business comparison · Demo recommendation'),
            reason: t(
              '固定演示：用柱形图比较各分类；真实模型会根据数据推荐。',
              'The demo compares categories with columns. A connected model can recommend a chart for your data.',
            ),
          }),
        );
        if (signal.aborted) return;
        const result = parseRecommendation(raw);
        setForm(result.type);
        setTitle(result.title);
        setReason(result.reason);
        setConfirm(false);
        setConversationStamp(dataStamp);
        setTurns([
          {
            instruction: t('根据当前数据推荐图表。', 'Recommend a chart for the current data.'),
            result: JSON.stringify(result),
          },
        ]);
        setFollowUp('');
      },
      true,
    );
  }
  async function refine(words = followUp) {
    const instruction = words.trim();
    const table = parsed.table;
    if (!table || !conversationStamp || conversationOutdated || busy || !instruction) return;
    await run(
      t('根据对话调整图表建议', 'Refining the chart recommendation'),
      async (signal) => {
        if (prose) {
          // A column left out in the settings stays out.
          const current = answer(
            { form, title, reason, unit },
            table,
            form === 'table' ? undefined : [category, ...series],
          );
          const raw = await request(
            buildEditingFollowUp(
              textChartMessages(prose.context, entry.words),
              turns,
              current,
              instruction,
            ),
            signal,
            current,
          );
          if (signal.aborted) return;
          const result = parseTextChart(raw);
          accept(result, [entry.words, ...turns.map((turn) => turn.instruction), instruction]);
          setTurns((previous) =>
            appendEditingTurn(previous, current, instruction, answer(result, result.table)),
          );
          notify(
            demo
              ? t(
                  '固定演示保留当前图表；连接真实模型后可按对话调整。',
                  'The demo keeps the current chart. Connect a model to refine it through conversation.',
                )
              : t(
                  '已更新图表和数据，请检查后再插入。',
                  'Chart and data updated. Review them before insertion.',
                ),
          );
          return;
        }
        const current = JSON.stringify({
          type: form,
          title,
          reason: reason || t('当前预览中的图表设置。', 'Chart settings in the current preview.'),
        });
        const messages = buildEditingFollowUp(
          recommendationMessages(),
          turns,
          current,
          instruction,
        );
        const raw = await request(messages, signal, current);
        if (signal.aborted) return;
        const result = parseRecommendation(raw);
        setForm(result.type);
        setTitle(result.title);
        setReason(result.reason);
        setConfirm(false);
        setTurns((previous) =>
          appendEditingTurn(previous, current, instruction, JSON.stringify(result)),
        );
        setFollowUp('');
        notify(
          demo
            ? t(
                '固定演示保留当前图表；连接真实模型后可按对话调整。',
                'The demo keeps the current chart. Connect a model to refine it through conversation.',
              )
            : t(
                '已更新图表预览，数据保持不变。请检查后再插入。',
                'Chart preview updated without changing the data. Review it before insertion.',
              ),
        );
      },
      true,
    );
  }
  async function exportChart(target: 'download' | 'insert') {
    if (!parsed.table || !title.trim()) return;
    const rows = t(
      `数据行 ${start}–${start + parsed.table.rows.length - 1}`,
      `Data rows ${start}–${start + parsed.table.rows.length - 1}`,
    );
    // A slide names a source its audience could ask for: a file, not the person's request.
    const cited = !prose || prose.citable;
    const origin = prose
      ? t(`${prose.name()}（由模型整理）`, `${prose.name()} (arranged by the model)`)
      : `${parsed.table.name} · ${rows}`;
    await run(
      target === 'insert'
        ? t('插入并核对图表页', 'Inserting and verifying the chart slide')
        : t('生成可编辑图表文件', 'Building an editable chart'),
      async (signal) => {
        const insertTarget =
          target === 'insert' && access
            ? location?.target || (await access.prepareInsert())
            : undefined;
        if (target === 'insert' && !insertTarget?.size)
          throw new Error(
            t(
              '无法确认当前页面尺寸，请下载图表页后手动导入。',
              'The slide size could not be confirmed. Download the chart slide and import it in PowerPoint.',
            ),
          );
        const chartContext: MaterialContext = {
          materials: [
            {
              id: 'chart-source',
              name: prose?.citable ? prose.name() : origin,
              kind: 'spreadsheet',
              text: '',
              tables: [parsed.table!],
            },
          ],
          includeImages: false,
        };
        const deck: DeckContent = {
          title,
          slides: [
            {
              title,
              ...(form === 'table'
                ? { layout: 'table' as const, tableId: parsed.table!.id }
                : {
                    layout: 'chart' as const,
                    chart: { type: form, tableId: parsed.table!.id, category, series, unit },
                  }),
              notes: t(
                `数据源：${origin}。空值保持为空，不作为零。`,
                `Data source: ${origin}. Blank cells are preserved as missing values.`,
              ),
              sources: cited ? ['chart-source'] : [],
            },
          ],
        };
        const base64 = await renderDeck(deck, chartContext, look, insertTarget?.size || WIDE);
        if (signal.aborted) return;
        if (target === 'download') {
          downloadPresentation(base64, title);
          notify(
            t(
              '已生成图表 PPT；可在 PowerPoint 中右键图表编辑数据。',
              'Chart slide downloaded. Right-click the chart in PowerPoint to edit its data.',
            ),
          );
        } else if (access && insertTarget) {
          setConfirm(false);
          setInserted(fingerprint);
          const { slideIds } = insertTarget;
          const from =
            prose?.slide && slideIds.includes(prose.slide.id) ? prose.slide.id : undefined;
          const anchor = location?.id ?? from;
          if (anchor) await access.insert(base64, 1, insertTarget, anchor);
          else await access.insert(base64, 1, insertTarget);
          setInsertedAfter(anchor ? slideIds.indexOf(anchor) + 1 : 0);
          setWritten(true);
          // A card's footer says so itself.
          if (card) return;
          notify(
            location
              ? t(
                  `已在第 ${after} 页后插入并核对图表页。`,
                  `Inserted and verified the chart after slide ${after}.`,
                )
              : t(
                  '已在末尾插入 1 页原生图表，并核对页数。可右键图表编辑数据。',
                  'One editable chart slide was appended and the slide count verified. Right-click the chart to edit its data.',
                ),
          );
        }
      },
    );
  }
  // A card recommends from the request it was sent with, once (decision P2-3), or first takes
  // the figures from its text.
  const [written, setWritten] = useState(false);
  const started = useRef(false);
  useEffect(() => {
    if (!card || !entry || started.current) return;
    started.current = true;
    void (prose ? takeFromText(entry.words) : recommend(entry.words));
  }, []);
  useEffect(() => {
    if (editingData) dataField.current?.focus();
  }, [editingData]);
  useImperativeHandle(handle, () => ({ reply: (words: string) => refine(words) }));
  const status: CardStatus | undefined = card
    ? {
        ready: Boolean(parsed.table && conversationStamp),
        written,
        title: form === 'table' ? t('表格', 'Table') : t('图表', 'Chart'),
        count: !conversationStamp
          ? undefined
          : form === 'table'
            ? parsed.table &&
              t(`${parsed.table.rows.length} 行`, englishCount(parsed.table.rows.length, 'row'))
            : formLabel(form),
        text: conversationStamp ? [title, reason].filter(Boolean).join('\n') : '',
      }
    : undefined;
  const statusKey = JSON.stringify(status);
  useEffect(() => {
    if (status) onStatus?.(status);
  }, [statusKey]);
  // The data and chart settings: the page's form; in a card, under the chart.
  const settings = (
    <section className="ppt-compose" aria-label={t('数据图表设置', 'Chart settings')}>
      {!card && sources}
      {!card && (
        <label>
          {t('数据来源', 'Data source')}
          <select
            value={source}
            disabled={busy}
            onChange={(e) => {
              setSource(e.target.value);
              setStartInput('1');
              setCategory(0);
              setSeries([1]);
              reset();
            }}
          >
            <option value="paste">{t('粘贴 Excel / CSV 数据', 'Paste Excel or CSV data')}</option>
            {tables.map((sourceTable) => (
              <option key={sourceTable.id} value={sourceTable.id}>
                {sourceTable.name} · {sourceTable.rows.length}
                {t(' 行 / ', ' rows / ')}
                {sourceTable.headers.length}
                {t(' 列', ' columns')}
              </option>
            ))}
          </select>
        </label>
      )}
      {!card && source === 'paste' && (
        <label>
          {t('含表头的数据', 'Data with headers')}
          <textarea
            rows={7}
            value={pasted}
            maxLength={60000}
            disabled={busy}
            onChange={(e) => changeRows(e.target.value)}
            placeholder={t(
              '月份\t华东\t华南\n1月\t128\t96\n2月\t156\t112\n3月\t184\t138',
              'Month\tEast\tSouth\nJanuary\t128\t96\nFebruary\t156\t112\nMarch\t184\t138',
            )}
          />
        </label>
      )}
      <div className="ppt-field-grid">
        <label>
          {t('起始数据行', 'Starting data row')}
          <input
            type="number"
            min={1}
            max={1000}
            value={startInput}
            disabled={busy}
            onChange={(e) => {
              setStartInput(e.target.value);
              reset();
            }}
          />
        </label>
        <label>
          {t('最多纳入行数', 'Maximum rows')}
          <input
            type="number"
            min={1}
            max={30}
            value={lengthInput}
            disabled={busy}
            onChange={(e) => {
              setLengthInput(e.target.value);
              reset();
            }}
          />
        </label>
      </div>
      <p className="field-help">
        {t(
          '数据行从表头之后算起。最多 30 个分类、6 个系列；空白单元格保留为空，百分数字符按比例解析。',
          'Count from the first row below the header. Use up to 30 categories and 6 series. Blanks remain empty. Percentages are parsed as proportions.',
        )}
      </p>
      {(() => {
        let sourceTable: MaterialTable | undefined;
        try {
          sourceTable =
            source === 'paste' ? tableFromText(pasted) : tables.find((v) => v.id === source);
        } catch {
          /* Parse error is displayed below. */
        }
        return (
          sourceTable &&
          form !== 'table' && (
            <>
              <label>
                {t('分类列', 'Category column')}
                <select
                  value={category}
                  disabled={busy}
                  onChange={(e) => {
                    setCategory(Number(e.target.value));
                    setSeries(series.filter((i) => i !== Number(e.target.value)));
                    reset();
                  }}
                >
                  {sourceTable.headers.map((h, i) => (
                    <option key={i} value={i}>
                      {h || t(`列 ${i + 1}`, `Column ${i + 1}`)}
                    </option>
                  ))}
                </select>
              </label>
              <fieldset className="chart-series">
                <legend>{t('数值列', 'Value columns')}</legend>
                {sourceTable.headers.map(
                  (h, i) =>
                    i !== category && (
                      <label className="checkbox-label" key={i}>
                        <input
                          type="checkbox"
                          disabled={busy}
                          checked={series.includes(i)}
                          onChange={(e) => {
                            setSeries(
                              e.target.checked ? [...series, i] : series.filter((n) => n !== i),
                            );
                            reset();
                          }}
                        />
                        {h || t(`列 ${i + 1}`, `Column ${i + 1}`)}
                      </label>
                    ),
                )}
              </fieldset>
            </>
          )
        );
      })()}
      <label>
        {t('图表标题', 'Chart title')}
        <input
          value={title}
          maxLength={64}
          disabled={busy}
          onChange={(e) => {
            setTitle(e.target.value);
            reset();
          }}
        />
      </label>
      <div className="ppt-field-grid">
        <label>
          {t('图表类型', 'Chart type')}
          <select
            value={form}
            disabled={busy}
            onChange={(e) => {
              setForm(e.target.value as ChartForm);
              reset();
            }}
          >
            {CHART_FORMS.map((id) => (
              <option key={id} value={id}>
                {formLabel(id)}
              </option>
            ))}
          </select>
        </label>
        {form !== 'table' && (
          <label>
            {t('单位', 'Unit')}
            <input
              value={unit}
              maxLength={24}
              disabled={busy}
              placeholder={t('如：万元、%', 'For example: USD, %')}
              onChange={(e) => {
                setUnit(e.target.value);
                reset();
              }}
            />
          </label>
        )}
      </div>
      {!card && (
        <button
          className="secondary"
          disabled={busy || !parsed.table}
          onClick={() => void recommend()}
        >
          <Sparkles size={16} />
          {t('让模型推荐图表', 'Recommend a chart')}
        </button>
      )}
      {reason && <p className="field-help">{reason}</p>}
      {!card && parsed.error && (pasted || source !== 'paste') && (
        <MessageBar intent="warning">{parsed.error}</MessageBar>
      )}
    </section>
  );
  // Using the chart: the page's pinned bar, or the card's footer.
  const isTable = form === 'table';
  const download = {
    label: isTable
      ? t('下载表格 PPT', 'Download table slide')
      : t('下载图表 PPT', 'Download chart slide'),
    icon: <Download size={16} />,
    disabled: busy || !title.trim(),
    onClick: () => void exportChart('download'),
  };
  const insert: InsertBarProps['primary'] | false = Boolean(access?.capabilities.insert) && {
    label:
      inserted === fingerprint
        ? t('已尝试插入，请检查末尾', 'Insertion attempted. Check the last slide.')
        : isTable
          ? t('插入可编辑表格', 'Insert editable table')
          : t('插入可编辑图表', 'Insert editable chart'),
    disabled: busy || !title.trim() || inserted === fingerprint,
    onClick: (event) => {
      // A card appends at once (decision P2-2).
      if (card) {
        void exportChart('insert');
        return;
      }
      insertFrom.current = event.currentTarget;
      void reviewInsertion();
    },
  };
  const whatWasWritten = () => {
    if (!insertedAfter)
      return isTable
        ? t('已在末尾插入表格', 'Table inserted at the end')
        : t('已在末尾插入图表', 'Chart inserted at the end');
    return isTable
      ? t(`已在第 ${insertedAfter} 页后插入表格`, `Table inserted after slide ${insertedAfter}`)
      : t(`已在第 ${insertedAfter} 页后插入图表`, `Chart inserted after slide ${insertedAfter}`);
  };
  const bar: InsertBarProps | undefined = parsed.table && {
    label: isTable ? t('使用这张表格', 'Use this table') : t('使用这张图表', 'Use this chart'),
    // Until the chart changes: then it can be inserted again.
    written: card && written && inserted === fingerprint ? whatWasWritten() : undefined,
    note:
      prose?.slide && insert
        ? t(
            `插在第 ${prose.slide.index + 1} 页之后。`,
            `Goes in after slide ${prose.slide.index + 1}.`,
          )
        : undefined,
    // A card keeps one row of buttons: the download is behind the main one's arrow.
    secondary: card ? undefined : download,
    primary: insert || (card ? download : undefined),
    alternatives:
      card && insert
        ? [
            {
              kind: 'item',
              id: 'download',
              label: download.label,
              icon: download.icon,
              disabled: download.disabled,
              onSelect: download.onClick,
            },
          ]
        : undefined,
    menuLabel: t('更多使用方式', 'More ways to use this chart'),
    children: (
      <>
        {!card && access?.capabilities.insert && (
          <label className="field-label ppt-insert-after">
            {t('插在第几页之后', 'Insert after slide')}
            <input
              type="number"
              min={1}
              value={after}
              disabled={busy}
              placeholder={t('默认在末尾', 'End of deck by default')}
              onChange={(e) => {
                setAfter(e.target.value);
                setConfirm(false);
                setLocation(undefined);
              }}
            />
          </label>
        )}
        {confirm && (
          <div className="ppt-confirm">
            <p>
              {location
                ? t(
                    `在第 ${after} 页后新增 1 页可编辑图表。`,
                    `Insert one editable chart after slide ${after}.`,
                  )
                : t(
                    '在当前演示稿末尾新增 1 页图表。图表可继续编辑，原有页面保留。',
                    'Append one editable chart slide to the end of the current deck.',
                  )}
            </p>
            <div className="button-row">
              <button
                className="primary"
                disabled={busy}
                onClick={() => void exportChart('insert')}
              >
                {t('确认插入图表页', 'Confirm chart insertion')}
              </button>
              <button
                className="secondary"
                disabled={busy}
                onClick={() => {
                  setConfirm(false);
                  requestAnimationFrame(() => insertFrom.current?.focus());
                }}
              >
                {t('返回预览', 'Back to preview')}
              </button>
            </div>
          </div>
        )}
      </>
    ),
  };
  const shown = parsed.table && {
    headers: parsed.data
      ? [parsed.table.headers[category], ...parsed.data.series.map(({ name }) => name)]
      : parsed.table.headers,
    rows: parsed.data
      ? parsed.data.categories.map((name, i) => [
          name,
          ...parsed.data!.series.map(({ values }) => values[i]),
        ])
      : parsed.table.rows.map((row) => row.map((cell) => (cell === '' ? null : cell))),
  };
  const table = shown && (
    <div className="table-scroll">
      <table>
        <thead>
          <tr>
            {shown.headers.map((header, i) => (
              <th key={i}>{header}</th>
            ))}
          </tr>
        </thead>
        <tbody>
          {shown.rows.map((row, i) => (
            <tr key={i}>
              {row.map((cell, j) => (
                <td key={j}>
                  {cell === null ? (isTable ? '' : t('空值', 'Blank')) : String(cell)}
                </td>
              ))}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
  // Where data from text came from, and whether its figures are there.
  const held = parsed.table ? strayFigures(parsed.table, '') : [];
  const provenance = prose && parsed.table && (
    <div className="result-checks">
      {demo ? (
        <p className="result-check" role="status">
          <Info size={16} />
          {t('固定演示数据，未调用模型。', 'Fixed demo data. No model was called.')}
        </p>
      ) : (
        <TextDataNote
          table={parsed.table}
          stray={(stray ?? []).filter((figure) => held.includes(figure))}
          origin={prose.name()}
        />
      )}
    </div>
  );
  // Data from text can be put right by hand: the rows as text, which the chart follows.
  const editing = prose && editingData && (
    <div className="chart-data-editor">
      <label>
        {t('图表数据', 'Chart data')}
        <AutoGrowTextarea
          ref={dataField}
          minRows={4}
          maxRows={10}
          value={pasted}
          maxLength={60000}
          disabled={busy}
          spellCheck={false}
          onChange={(e) => changeRows(e.target.value)}
        />
      </label>
      <p className="field-help">
        {t(
          '每行一条，列之间用制表符或逗号分隔；第一行是表头。',
          'One row per line, with tabs or commas between columns. The first line is the header.',
        )}
      </p>
      <Button
        variant="secondary"
        size="compact"
        disabled={busy || Boolean(parsed.error)}
        onClick={() => {
          setEditingData(false);
          requestAnimationFrame(() => editButton.current?.focus());
        }}
      >
        {t('完成', 'Done')}
      </Button>
    </div>
  );
  const editData = prose && !editingData && (
    <Button
      ref={editButton}
      variant="subtle"
      size="compact"
      className="chart-edit-data"
      icon={<PencilLine size={16} />}
      disabled={busy}
      onClick={() => setEditingData(true)}
    >
      {t('修改数据', 'Edit data')}
    </Button>
  );
  const hasData = card ? !prose || Boolean(stray) : Boolean(parsed.table);
  const flow = (
    <div className="ppt-flow">
      {!card && settings}
      {!card && !parsed.table && (
        <p className="ppt-empty">
          {t(
            '粘贴含表头的数据，或选择素材中的表格。',
            'Paste data with headers, or choose a table from your files.',
          )}
        </p>
      )}
      {hasData && (
        <section
          className="ppt-result"
          aria-label={isTable ? t('表格预览', 'Table preview') : t('图表预览', 'Chart preview')}
        >
          {/* Data that can't be drawn says why in the preview's place, and a card keeps what
              can put it right. */}
          <h2>{title || t('图表预览', 'Chart preview')}</h2>
          {parsed.data ? (
            <ChartPreview
              data={parsed.data}
              kind={form as ChartKind}
              unit={unit}
              theme={look}
              large={!wide}
            />
          ) : (
            !editing && table
          )}
          {!parsed.table && <MessageBar intent="warning">{parsed.error}</MessageBar>}
          {provenance}
          {!prose && parsed.table && (
            <p className="field-help">
              {t('数据行 ', 'Rows ')}
              {start}–{start + parsed.table.rows.length - 1}
              {t(' / 共 ', ' of ')}
              {parsed.originalRows}
              {t(' 行 ·', ' ·')} {(parsed.data?.series ?? parsed.table.headers.slice(1)).length}
              {t(
                ' 个系列。图表数据来自此范围，不由模型生成。',
                ' series. Chart values come from the selected rows.',
              )}
            </p>
          )}
          {editing}
          {parsed.data && !editing && (
            <details open={Boolean(prose)}>
              <summary>{t('核对实际图表数据', 'View chart data')}</summary>
              {table}
            </details>
          )}
          {editData}
          {!card && conversationStamp && (
            <EditingConversation
              id="chart-conversation"
              turns={turns}
              value={followUp}
              onChange={setFollowUp}
              onSubmit={() => void refine()}
              onReset={() => {
                setTurns([]);
                setFollowUp('');
              }}
              disabled={busy}
              stale={conversationOutdated}
            />
          )}
          {card && (
            <details className="ppt-options chart-settings">
              <summary>{t('图表设置', 'Chart settings')}</summary>
              {settings}
            </details>
          )}
          {!card && bar && <InsertBar {...bar} />}
        </section>
      )}
    </div>
  );
  // Until there is data from the text, the card is the wait for it, or why there is none.
  return card ? frame({ empty: Boolean(prose) && !stray, bar, children: flow }) : flow;
}
