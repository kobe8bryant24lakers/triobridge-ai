import { addressOf, rowsOf, sheetPrefix, sizeOf, type Area } from '../../workbook/refs';
import type { BookChange } from './changes';

// Changes as the model reads them, in this request and in later ones.

const areas = (all: Area[]) => {
  const some = all.slice(0, 6).map((area) => addressOf(area));
  return (
    some.join(', ') + (all.length > some.length ? ` and ${all.length - some.length} more` : '')
  );
};
const sheet = (name: string) => sheetPrefix(name).slice(0, -1);

/** A change in a few words. */
export function noted(change: BookChange): string {
  switch (change.kind) {
    case 'set':
      return change.formula
        ? `${addressOf(change.area)}: formula ${change.formula}`
        : `${addressOf(change.area)}: ${sizeOf(change.area) > 1 ? 'values' : `now ${JSON.stringify(change.entries[0][0])}`}`;
    case 'column':
      return `new column “${change.name}” in ${addressOf(change.area)}${change.formula ? `, ${change.formula}` : ''}`;
    case 'rows':
      return `new rows in ${addressOf(change.area)}`;
    case 'total':
      return `total row ${addressOf(change.area)} for ${change.of.join(', ')}`;
    case 'clean':
      return `tidied ${change.cells.length} cells of ${addressOf(change.area)}`;
    case 'replace':
      return `“${change.find}” replaced by “${change.with}” in ${change.cells.length} cells of ${areas(change.areas)}`;
    case 'compute':
      return `${addressOf(change.area)}: numbers ${JSON.stringify(change.what)}`;
    case 'sort':
      return `${addressOf(change.area)} sorted by ${change.by.map(({ name, down }) => `${name}${down ? ' descending' : ''}`).join(', ')}`;
    case 'delete': {
      const count = change.areas.reduce(
        (sum, area) => sum + (change.what === 'columns' ? 1 : rowsOf(area)),
        0,
      );
      const what =
        change.what === 'repeated' || change.what === 'empty' ? `${change.what} rows` : change.what;
      return `deleted ${count} ${what}: ${areas(change.areas)}${change.words ? ` where ${change.words}` : ''}`;
    }
    case 'insert':
      return `inserted ${addressOf(change.area)}`;
    case 'format':
      return `looks of ${areas(change.areas)}: ${[...Object.keys(change.look), ...(change.width === undefined ? [] : ['width']), ...(change.like ? [`like ${addressOf(change.like)}`] : [])].join(', ')}`;
    case 'highlight':
      return `rule for ${addressOf(change.area)}: ${JSON.stringify(change.rule)}`;
    case 'options':
      return `dropdown in ${addressOf(change.area)}: ${change.list.join(', ')}`;
    case 'table':
      return `${addressOf(change.area)} is a native table${change.name ? ` “${change.name}”` : ''}`;
    case 'view': {
      const { frozen, filter, where } = change;
      return `${sheet(change.sheet)}: ${[
        frozen && `frozen ${JSON.stringify(frozen)}`,
        filter === null
          ? 'filter off'
          : filter && `filter on ${addressOf(filter, false)}${where ? ` where ${where}` : ''}`,
      ]
        .filter(Boolean)
        .join(', ')}`;
    }
    case 'summary':
      return `summary of ${[change.from, ...(change.others ?? [])].map((area) => addressOf(area)).join(' and ')} by ${change.by.join(' and ')}: ${change.show.join(', ')} in ${addressOf(change.area)}`;
    case 'chart': {
      const { type, title, series, at } = change.chart;
      return `${type} chart “${title}” at ${sheetPrefix(change.sheet)}${at} of ${series.map(({ values }) => values).join(', ')}`;
    }
    case 'rechart':
      return `chart “${change.name}” on ${sheet(change.sheet)}: ${JSON.stringify({ type: change.type, title: change.title })}`;
    case 'unchart':
      return `deleted the chart “${change.name}” on ${sheet(change.sheet)}`;
    case 'sheet':
      return `new sheet “${change.name}” with ${addressOf(change.area, false)}`;
    case 'rename':
      return `the sheet “${change.from}” is called “${change.to}” now`;
    case 'drop':
      return `deleted the sheet “${change.name}”`;
    case 'undo':
      return `took back what the ${change.requests > 1 ? `${change.requests} requests` : 'request'} before changed`;
  }
}
/** What a change was about, for “as a line chart” and “sort it”. */
export function placeOf(change: BookChange): string {
  switch (change.kind) {
    case 'chart':
      return `the chart “${change.chart.title}” on ${sheet(change.sheet)}`;
    case 'rechart':
      return `the chart “${change.title ?? change.name}” on ${sheet(change.sheet)}`;
    case 'summary':
      return `the summary in ${addressOf(change.area)}`;
    case 'column':
      return `the column “${change.name}”, ${addressOf(change.at ?? change.area)}`;
    case 'rename':
      return `the sheet “${change.to}”`;
    case 'view':
      return `the sheet “${change.sheet}”`;
    default:
      return change.at ? addressOf(change.at) : '';
  }
}
