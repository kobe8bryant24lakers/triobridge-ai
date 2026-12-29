// What figures below a table are of: sums, averages and the like, and what doesn’t add up.

/** What a figure is called, and what works it out; in a native table for the rows that are shown. */
export const FIGURES = {
  sum: { called: ['合计', 'Total'], by: 'SUM', code: 109 },
  average: { called: ['平均', 'Average'], by: 'AVERAGE', code: 101 },
  count: { called: ['数量', 'Count'], by: 'COUNTA', code: 103 },
  min: { called: ['最小值', 'Lowest'], by: 'MIN', code: 105 },
  max: { called: ['最大值', 'Highest'], by: 'MAX', code: 104 },
} as const;
export type As = keyof typeof FIGURES;

/** Something divided by a cell of its row, and what else can’t be added up. */
export const RATE = /\/\s*\(*\s*\$?[A-Z]{1,3}\$?\d/i;
export const NO_AMOUNT = /^=\s*(?:AVERAGE|MAX|MIN|RANK(?:\.\w+)?|ROW|YEAR|MONTH|DAY|WEEK\w*)\s*\(/i;
export const SHARE = /%|率\s*$|占比|比例|\b(?:rate|ratio|percent(?:age)?)\b/i;
export const PERIOD = /^\s*(?:year|quarter|month|week|day|row|年份?|季度|月份?|日|周)\s*$/i;
/** Names of figures of one thing. Where there is nothing else to add up, they are amounts as well. */
const SINGLE =
  /\b(?:price|average|avg|mean|median|score|rating|rank|age|temperature)\b|\bunit\s+cost\b|\bper\s+(?:unit|item|piece|person|head|hour)\b|单价|价格|均价|售价|平均|评分|得分|分数|排名|名次|年龄|温度/i;
const AMOUNT = /\btotal\b|\bamount\b|合计|总|金额/i;
/** Whether a column’s name says that its figures are of one thing each, such as prices and averages. */
export const isSingle = (name: string): boolean => SINGLE.test(name) && !AMOUNT.test(name);

/** Numbers of the function SUBTOTAL, with and without hidden rows. */
const CODE_OF: Record<number, As> = { 9: 'sum', 1: 'average', 3: 'count', 4: 'max', 5: 'min' };
/** The figure that a formula works out, when it is a plain one. */
export function figureIn(formula: string | undefined): As | undefined {
  const [, name = '', code] =
    /^=\s*(SUM|AVERAGE|COUNTA|MAX|MIN|SUBTOTAL)\s*\(\s*(?:(\d+)\s*,)?[^,()]+\)\s*$/i.exec(
      formula ?? '',
    ) ?? [];
  if (/^subtotal$/i.test(name)) return CODE_OF[Number(code) % 100];
  return (Object.keys(FIGURES) as As[]).find((as) => FIGURES[as].by === name.toUpperCase());
}
