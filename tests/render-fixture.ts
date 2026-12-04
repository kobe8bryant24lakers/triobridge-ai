import { DEFAULT_THEME, STANDARD, WIDE } from '../src/presentation/render';
import type { DeckContent, MaterialContext, PresentationTheme } from '../src/presentation/types';

// A 1×1 PNG; the material's width and height drive the layout, not the pixels.
const PNG =
  'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII=';

export const renderContext: MaterialContext = {
  includeImages: false,
  materials: [
    {
      id: 'm1',
      name: '经营数据.xlsx',
      kind: 'spreadsheet',
      text: '',
      tables: [
        {
          id: 'm1-t1',
          name: '月度',
          headers: ['月份', '收入', '成本'],
          rows: [
            ['七月', 1280, 900],
            ['八月', 1560, 1010],
            ['九月', 1840, 1100],
          ],
        },
        {
          id: 'm1-t2',
          name: '计划',
          headers: ['团队', '里程碑', '月份'],
          rows: [
            ['采购组', '备选供应商清单', '十月'],
            ['质量组', '根因分析', '十一月'],
          ],
        },
      ],
    },
    {
      id: 'img',
      name: '产能看板.png',
      kind: 'image',
      text: '',
      tables: [],
      image: { data: PNG, modelData: PNG, width: 4, height: 3 },
    },
  ],
};

/** Every layout and arrangement, with a chart, a table, an image and a per-slide background. */
export const renderDeckFixture: DeckContent = {
  title: '季度复盘',
  slides: [
    {
      title: '三季度经营复盘',
      layout: 'cover',
      subtitle: '管理层汇报',
      notes: '开场',
      sources: [],
    },
    {
      title: '客户响应提速是最大进展',
      layout: 'bullets',
      bullets: ['响应时间缩短到 8 小时', '新版入门指南上线', '满意度 88%'],
      background: { kind: 'gradient', from: '#EEF4FA', to: '#FFFFFF' },
      notes: '',
      sources: ['m1'],
    },
    {
      title: '四项进展',
      layout: 'bullets',
      arrangement: 'bulletsInColumns',
      bullets: ['一', '二', '三', '四'],
      notes: '',
      sources: [],
    },
    {
      title: '服务改进已见效',
      layout: 'twoColumn',
      columns: [
        { heading: '现状', bullets: ['响应流程优化', '指南上线'] },
        { heading: '下一步', bullets: ['完善跨团队协作'] },
      ],
      notes: '',
      sources: [],
    },
    {
      title: '三项指标向好',
      layout: 'metrics',
      metrics: [
        { label: '营收', value: '4,680万', detail: '同比待补充' },
        { label: '订单', value: '560', detail: '九月' },
        { label: '准时率', value: '96%', detail: '九月' },
      ],
      notes: '',
      sources: [],
    },
    {
      title: '三步落实',
      layout: 'process',
      steps: [
        { title: '梳理', detail: '找出问题' },
        { title: '分配', detail: '明确负责人' },
        { title: '复盘', detail: '按月检查' },
      ],
      notes: '',
      sources: [],
    },
    {
      title: '纵向步骤',
      layout: 'process',
      arrangement: 'stackSteps',
      steps: [
        { title: '准备', detail: '整理资料' },
        { title: '执行', detail: '按计划推进' },
        { title: '检查', detail: '每周复核' },
      ],
      notes: '',
      sources: [],
    },
    {
      title: '营收逐月上升',
      layout: 'chart',
      chart: { type: 'line', tableId: 'm1-t1', category: 0, series: [1, 2], unit: '万元' },
      notes: '',
      sources: ['m1'],
    },
    {
      title: '看板显示利用率提升',
      layout: 'image',
      imageId: 'img',
      arrangement: 'imageRight',
      bullets: ['九月利用率 91%'],
      notes: '',
      sources: ['img'],
    },
    { title: '行动计划表', layout: 'table', tableId: 'm1-t2', notes: '', sources: ['m1'] },
    { title: '产能看板', layout: 'image', imageId: 'img', notes: '', sources: ['img'] },
    { title: '请确认下季度重点', layout: 'closing', subtitle: '谢谢', notes: '', sources: [] },
  ],
};

export const renderConfigs: Record<
  'wide' | 'standard',
  { theme: PresentationTheme; size: typeof WIDE }
> = {
  wide: { theme: DEFAULT_THEME, size: WIDE },
  standard: {
    theme: {
      ...DEFAULT_THEME,
      headingFont: 'Georgia',
      secondary: '#728DA2',
      fill: { kind: 'solid', color: '#FAF3E6' },
    },
    size: STANDARD,
  },
};
