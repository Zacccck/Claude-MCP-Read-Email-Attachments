import * as XLSX from 'xlsx';
import { kid, kids, elements, find, findAll, textOf, ownText, path } from './xml.js';
import { markdownTable } from './text-util.js';

// Charts from DrawingML chart parts (c:chartSpace), shown as tables of the values
// cached in the file: series, categories and numbers.

const MAX_POINTS = 2000;

const CHART_NAMES = {
  'c:barChart': 'bar chart',
  'c:bar3DChart': 'bar chart',
  'c:lineChart': 'line chart',
  'c:line3DChart': 'line chart',
  'c:pieChart': 'pie chart',
  'c:pie3DChart': 'pie chart',
  'c:ofPieChart': 'pie chart',
  'c:doughnutChart': 'doughnut chart',
  'c:areaChart': 'area chart',
  'c:area3DChart': 'area chart',
  'c:scatterChart': 'scatter chart',
  'c:bubbleChart': 'bubble chart',
  'c:radarChart': 'radar chart',
  'c:stockChart': 'stock chart',
  'c:surfaceChart': 'surface chart',
  'c:surface3DChart': 'surface chart',
};

function formatValue(raw, formatCode) {
  if (raw === undefined || raw === null || raw === '') return '';
  const number = Number(raw);
  if (!formatCode || formatCode === 'General' || !Number.isFinite(number)) return String(raw);
  try {
    return XLSX.SSF.format(formatCode, number);
  } catch {
    return String(raw);
  }
}

/** Points of a c:cat / c:val / c:tx style element, as an array indexed by point index. */
function readPoints(node) {
  if (!node) return { values: [], count: 0 };
  const multi = find(node, ['c:multiLvlStrCache', 'c:multiLvlStrLit']);
  if (multi) {
    const count = Math.min(Number(kid(multi, 'c:ptCount')?.attrs.val ?? 0), MAX_POINTS);
    const levels = kids(multi, 'c:lvl').map((level) => {
      const values = [];
      for (const pt of kids(level, 'c:pt')) {
        const index = Number(pt.attrs.idx);
        if (index >= 0 && index < MAX_POINTS) values[index] = ownText(kid(pt, 'c:v'));
      }
      return values;
    });
    const values = [];
    // The first level is the innermost. Outer labels hold until the next one.
    const outerCurrent = levels.map(() => '');
    for (let index = 0; index < count; index += 1) {
      const label = levels
        .map((level, depth) => {
          if (depth > 0 && level[index] !== undefined) outerCurrent[depth] = level[index];
          return depth === 0 ? level[index] ?? '' : outerCurrent[depth];
        })
        .reverse()
        .filter(Boolean)
        .join(' / ');
      values[index] = label;
    }
    return { values, count };
  }
  const cache = find(node, ['c:strCache', 'c:numCache', 'c:strLit', 'c:numLit']);
  if (!cache) {
    const literal = kid(node, 'c:v');
    return literal ? { values: [ownText(literal)], count: 1 } : { values: [], count: 0 };
  }
  const formatCode = ownText(kid(cache, 'c:formatCode'));
  const count = Math.min(Number(kid(cache, 'c:ptCount')?.attrs.val ?? 0), MAX_POINTS);
  const values = [];
  let highest = 0;
  for (const pt of kids(cache, 'c:pt')) {
    const index = Number(pt.attrs.idx);
    if (!(index >= 0 && index < MAX_POINTS)) continue;
    values[index] = formatValue(ownText(kid(pt, 'c:v')), pt.attrs.formatCode || formatCode);
    highest = Math.max(highest, index + 1);
  }
  return { values, count: Math.max(count, highest) };
}

function titleText(titleNode) {
  if (!titleNode) return '';
  const rich = textOf(titleNode, 'a:t').trim();
  if (rich) return rich;
  return readPoints(kid(titleNode, 'c:tx')).values.filter(Boolean).join(' ');
}

/**
 * @param {import('./xml.js').XmlElement} root a c:chartSpace element
 * @returns {string} Markdown, empty when the chart holds nothing readable
 */
export function chartToText(root, label = 'Chart') {
  if (root?.name === 'cx:chartSpace') return chartExToText(root, label);
  const chart = kid(root, 'c:chart');
  if (!chart) return '';
  const title = titleText(kid(chart, 'c:title'));
  const plotArea = kid(chart, 'c:plotArea');
  const groups = elements(plotArea).filter((element) => CHART_NAMES[element.name]);
  const types = [...new Set(groups.map((group) => describeGroup(group)))];

  const series = [];
  for (const group of groups) {
    for (const ser of kids(group, 'c:ser')) {
      const name = readPoints(kid(ser, 'c:tx')).values.filter(Boolean).join(' ') || `Series ${series.length + 1}`;
      const categories = readPoints(kid(ser, 'c:cat') ?? kid(ser, 'c:xVal'));
      const values = readPoints(kid(ser, 'c:val') ?? kid(ser, 'c:yVal'));
      series.push({ name: types.length > 1 ? `${name} (${describeGroup(group)})` : name, categories, values });
    }
  }

  const axisTitles = elements(plotArea)
    .filter((element) => /^c:(cat|val|date|ser)Ax$/.test(element.name))
    .map((axis) => titleText(kid(axis, 'c:title')))
    .filter(Boolean);
  const categoryAxis = elements(plotArea).find((element) => /^c:(cat|date)Ax$/.test(element.name));
  const categoryHeading = titleText(kid(categoryAxis, 'c:title')) || 'Category';

  const heading = [`${label}${title ? ': ' + title : ''}`];
  const facts = [types.join(' + ')];
  if (axisTitles.length) facts.push('axes: ' + axisTitles.join(', '));
  heading[0] += facts.filter(Boolean).length ? ` (${facts.filter(Boolean).join('; ')})` : '';

  if (!series.length) return heading[0];
  const longest = series.reduce((best, item) => (item.categories.count > best.categories.count ? item : best));
  const rowCount = Math.min(
    MAX_POINTS,
    Math.max(longest.categories.count, ...series.map((item) => item.values.count))
  );
  const rows = [[categoryHeading, ...series.map((item) => item.name)]];
  for (let index = 0; index < rowCount; index += 1) {
    const category = longest.categories.values[index] ?? String(index + 1);
    rows.push([category, ...series.map((item) => item.values.values[index] ?? '')]);
  }
  const notes = rowCount >= MAX_POINTS ? `\n(Only the first ${MAX_POINTS} points are shown.)` : '';
  return heading[0] + '\n' + markdownTable(rows) + notes;
}

function describeGroup(group) {
  let name = CHART_NAMES[group.name] ?? 'chart';
  if (group.name.startsWith('c:bar') && kid(group, 'c:barDir')?.attrs.val === 'col') name = 'column chart';
  const grouping = kid(group, 'c:grouping')?.attrs.val;
  if (grouping === 'stacked' || grouping === 'percentStacked') name = (grouping === 'stacked' ? 'stacked ' : '100% stacked ') + name;
  return name;
}

/** The newer chart kinds (waterfall, treemap, funnel...): data lives in cx:chartData. */
function chartExToText(root, label) {
  const title = textOf(path(root, 'cx:chart', 'cx:title') ?? {}, 'a:t').trim();
  const kind = findAll(root, 'cx:series')[0]?.attrs.layoutId ?? '';
  const out = [`${label}${title ? ': ' + title : ''}${kind ? ` (${kind} chart)` : ''}`];
  for (const data of findAll(root, 'cx:data')) {
    const columns = [];
    for (const dim of elements(data)) {
      const level = kid(dim, 'cx:lvl');
      if (!level) continue;
      const values = [];
      for (const pt of kids(level, 'cx:pt')) {
        const index = Number(pt.attrs.idx);
        if (index >= 0 && index < MAX_POINTS) values[index] = ownText(pt);
      }
      columns.push({ name: dim.attrs.type === 'cat' ? 'Category' : dim.attrs.type || 'Value', values });
    }
    if (!columns.length) continue;
    const rowCount = Math.max(...columns.map((column) => column.values.length));
    const rows = [columns.map((column) => column.name)];
    for (let index = 0; index < rowCount; index += 1) rows.push(columns.map((column) => column.values[index] ?? ''));
    out.push(markdownTable(rows));
  }
  return out.join('\n');
}
