import tinycolor from 'tinycolor2';
import * as carto from 'cartocolor';
import { interpolateRgb } from 'd3-interpolate';
import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import React from 'react';
import { renderToStaticMarkup } from 'react-dom/server';
import { createServer } from 'vite';

const server = await createServer({
  configFile: false,
  server: { middlewareMode: true, hmr: false, ws: false, watch: null },
  optimizeDeps: { noDiscovery: true },
  appType: 'custom',
});
after(() => server.close());
const { getReportChartColors, getReportPaletteStep, tableSchemes, columnStyle, reportPaletteOptions } =
  await server.ssrLoadModule('/src/reportChartColors.ts');
const { ReportChart } = await server.ssrLoadModule('/src/ChartSheetPage.tsx');
const { ReportChartAppearance } = await server.ssrLoadModule('/src/ReportChartAppearance.tsx');

const { TableContext } = await server.ssrLoadModule('/src/reportTableView.ts');
const [lowColor, highColor] = [carto.cb_RdYlGn[7][0], carto.cb_RdYlGn[7][6]];
const neutralColor = '#ffffff';
const normalized = color => tinycolor(color).toHexString();
const column = format => ({
  key: 'x', label: 'X', number: row => row.x, display: row => String(row.x), format,
});
const scaleFormat = (low = lowColor, high = highColor, includeTotal = false) =>
  ({ type: 'scale', low, high, includeTotal });
const background = style => style && normalized(style.backgroundColor);
const tableColor = position => normalized(position < 0
  ? interpolateRgb(lowColor, neutralColor)(position + 1)
  : interpolateRgb(neutralColor, highColor)(position));

test('the report catalogue contains curated CARTO schemes and reverses colours without mutations', () => {
  const keys = new Set(reportPaletteOptions.map(option => option.value));
  const schemes = Object.keys(carto).filter(key => !key.startsWith('cb_'));
  assert.equal(schemes.length, 34);
  assert.deepEqual([...keys].sort(), [...keys].filter(key => Object.hasOwn(carto, key)).sort());
  assert.ok(keys.size < Object.keys(carto).length);
  assert.ok([...keys].filter(key => carto[key].tags.includes('qualitative')).length > 6);
  assert.ok([...keys].filter(key => carto[key].tags.includes('quantitative')).length >= 10);
  assert.equal(getReportChartColors()[0].toLowerCase(), carto.Prism[11][0].toLowerCase());
  for (const { value } of reportPaletteOptions) {
    for (const count of [1, 2, 3, 5, 8, 9, 11, 12]) {
      const colors = [...getReportChartColors(value, count)];
      assert.ok(colors.length && colors.every(color => /^#[a-f0-9]{6}$/i.test(color)), value);
      for (const paper of ['#faf7ee', '#f3f1fa', '#fff8ec']) {
        for (const color of colors) assert.ok(tinycolor.readability(paper, color) >= 3, value + ' ' + color);
      }
      assert.deepEqual(getReportChartColors(value, count, true), [...colors].reverse(), value);
      assert.deepEqual(getReportChartColors(value, count), colors);
    }
  }
});

test('qualitative palette step skips swatches and caps before repeating colors', () => {
  for (const key of reportPaletteOptions.map(option => option.value).filter(key => carto[key].tags.includes('qualitative'))) {
    const colors = getReportChartColors(key, 100);
    const maxSize = Math.max(...Object.keys(carto[key]).filter(value => /^\d+$/.test(value)).map(Number));
    const hasUnclassifiedGrey = !key.startsWith('cb_');
    assert.equal(colors.length, carto[key][maxSize].length - Number(hasUnclassifiedGrey), key);
    if (hasUnclassifiedGrey) assert.ok(colors.every(color => color.toLowerCase() !== '#666666'), key);
    assert.deepEqual(getReportChartColors(key, 1), [colors[0]], key);
    assert.deepEqual(getReportChartColors(key, 2), colors.slice(0, 2), key);
    assert.deepEqual(getReportChartColors(key, 3), colors.slice(0, 3), key);
    assert.deepEqual(getReportChartColors(key, 2, false, colors.length - 1), [colors[0], colors.at(-1)], key);
    assert.deepEqual(getReportChartColors(key, 3, false, 2), [colors[0], colors[2], colors[4]], key);
    for (let count = 1; count <= colors.length; count++) {
      assert.equal(new Set(getReportChartColors(key, count)).size, count, key);
    }
  }
});

test('report chart appearance exposes integer palette step with consecutive default', () => {
  const render = step => renderToStaticMarkup(React.createElement(ReportChartAppearance, {
    config: { type: 'pie', reportPaletteStep: step },
    onChange: () => {},
  }));
  assert.match(render(3), /type="number"[^>]*value="3"/);
  assert.match(render(undefined), /type="number"[^>]*value="1"/);
  assert.equal(getReportPaletteStep({ reportPaletteSpacing: 50 }), 6);
  assert.equal(getReportPaletteStep({ reportPaletteSpacing: 'spaced' }), 11);
});

test('continuous schemes interpolate and provide distinct colours', () => {
  for (const key of reportPaletteOptions.map(option => option.value).filter(key => !carto[key].tags.includes('qualitative'))) {
    assert.equal(new Set(getReportChartColors(key, 9)).size, 9, key);
  }
});

test('table schemes use CARTO endpoints and scales are symmetric with a white midpoint', () => {
  const rows = [{ x: -2 }, { x: 0 }, { x: 8 }, { x: null }, { x: Infinity }, { x: NaN }];
  assert.equal(tableSchemes[0].low, lowColor);
  assert.equal(tableSchemes[0].high, highColor);
  for (const { low, high } of tableSchemes) {
    const zero = { x: 0 };
    assert.equal(background(columnStyle([zero], column(scaleFormat(low, high)))(zero)), neutralColor);
  }
  const style = columnStyle(rows, column(scaleFormat()));
  assert.equal(background(style(rows[0])), tableColor(-0.25));
  assert.equal(background(style(rows[1])), neutralColor);
  assert.equal(background(style(rows[2])), normalized(highColor));
  for (const row of rows.slice(3)) assert.equal(style(row), undefined);
  const reversed = columnStyle(rows, column(scaleFormat(highColor, lowColor)));
  assert.equal(background(reversed(rows[2])), normalized(lowColor));
  assert.equal(background(reversed(rows[1])), neutralColor);
  const negative = columnStyle([{ x: -8 }, { x: -2 }], column(scaleFormat()));
  assert.equal(background(negative({ x: -8 })), normalized(lowColor));
  assert.equal(background(negative({ x: -2 })), tableColor(-0.25));
});

test('scale contrast, fills, and total participation', () => {
  const rows = [{ x: -0.5 }, { x: 0.25 }, { x: 1 }];
  const total = { x: 10 };
  const scale = columnStyle(rows, column(scaleFormat()), total);
  for (let i = -100; i <= 100; i++) {
    const { color, backgroundColor } = scale({ x: i / 100 });
    assert.ok(tinycolor.readability(backgroundColor, color) >= 4.5);
  }
  assert.equal(scale(total), undefined);
  const included = columnStyle(rows, column(scaleFormat(lowColor, highColor, true)), total);
  assert.equal(background(included(total)), normalized(highColor));
  assert.equal(background(included(rows[2])), tableColor(0.1));
  const fill = columnStyle(rows, column({ type: 'fill', color: '#123456', includeTotal: true }), total);
  assert.equal(background(fill(rows[0])), '#123456');
  assert.equal(background(fill(total)), '#123456');
  assert.equal(columnStyle(rows, column({ type: 'off' }))(rows[0]), undefined);
});

test('custom scale midpoint uses equal distances on both sides and an optional neutral colour', () => {
  const rows = [-2, 2, 6, 10].map(x => ({ x }));
  const format = { ...scaleFormat(), midpoint: 2, midColor: '#123456' };
  const style = columnStyle(rows, column(format));
  const colorAt = x => background(style({ x }));
  assert.equal(colorAt(2), '#123456');
  assert.equal(colorAt(-2), normalized(interpolateRgb(lowColor, '#123456')(0.5)));
  assert.equal(colorAt(6), normalized(interpolateRgb('#123456', highColor)(0.5)));
  assert.equal(colorAt(10), normalized(highColor));
  const defaultNeutral = columnStyle(rows, column({ ...scaleFormat(), midpoint: 2 }));
  assert.equal(background(defaultNeutral({ x: 2 })), neutralColor);
  const equal = columnStyle([{ x: 5 }, { x: 5 }], column({ ...scaleFormat(), midpoint: 5, midColor: '#123456' }));
  assert.equal(background(equal({ x: 5 })), '#123456');
});

test('explicit scale limits clamp values and preserve the midpoint', () => {
  const rows = [-20, -2, 2, 10, 30].map(x => ({ x }));
  const style = columnStyle(rows, column({
    ...scaleFormat(), midpoint: 2, midColor: '#123456', lowerLimit: -2, upperLimit: 10,
  }));
  const colorAt = x => background(style({ x }));
  assert.equal(colorAt(-20), normalized(lowColor));
  assert.equal(colorAt(-2), normalized(lowColor));
  assert.equal(colorAt(2), '#123456');
  assert.equal(colorAt(10), normalized(highColor));
  assert.equal(colorAt(30), normalized(highColor));
});

test('a single scale limit is supported and the other side is automatic', () => {
  const rows = [-8, -4, 0, 4, 8].map(x => ({ x }));
  const lower = columnStyle(rows, column({ ...scaleFormat(), lowerLimit: -4 }));
  const upper = columnStyle([...rows, { x: 1e6 }], column({ ...scaleFormat(), upperLimit: 4 }));
  assert.equal(background(lower({ x: -8 })), normalized(lowColor));
  assert.equal(background(lower({ x: -4 })), normalized(lowColor));
  assert.equal(background(lower({ x: 0 })), neutralColor);
  assert.equal(background(lower({ x: 8 })), normalized(highColor));
  assert.equal(background(upper({ x: -8 })), normalized(lowColor));
  assert.equal(background(upper({ x: 0 })), neutralColor);
  assert.equal(background(upper({ x: 4 })), normalized(highColor));
  assert.equal(background(upper({ x: 8 })), normalized(highColor));
});

test('percentage scale limits use stored ratios', () => {
  const rows = [-0.5, -0.25, 0, 0.5, 1].map(x => ({ x }));
  const style = columnStyle(rows, column({ ...scaleFormat(), lowerLimit: -0.25, upperLimit: 0.5 }));
  assert.equal(background(style({ x: -0.5 })), normalized(lowColor));
  assert.equal(background(style({ x: -0.25 })), normalized(lowColor));
  assert.equal(background(style({ x: 0 })), neutralColor);
  assert.equal(background(style({ x: 0.5 })), normalized(highColor));
  assert.equal(background(style({ x: 1 })), normalized(highColor));
});

test('report filters apply to pivot totals and change cells alone receive color', async () => {
  const columns = [
    { path: 'item', label: 'Item', type: 'text' },
    { path: 'year', label: 'Year', type: 'text' },
    { path: 'region', label: 'Region', type: 'text' },
    { path: 'amount', label: 'Amount', type: 'decimal' },
  ];
  const rows = [
    { item: 'A', year: '2023', region: 'North', amount: 10 },
    { item: 'A', year: '2024', region: 'North', amount: 20 },
    { item: 'B', year: '2023', region: 'South', amount: 20 },
    { item: 'B', year: '2024', region: 'South', amount: 10 },
  ];
  const { getChartFilters } = await server.ssrLoadModule('/src/chartFilters.ts');
  const config = {
    id: 'pivot', title: 'Pivot', type: 'table', table: 'sales',
    xColumn: 'item', yColumn: 'amount', aggregate: 'sum',
    tableRows: ['item'], tableColumns: ['year'], tablePercentChange: true,
    reportPercentScale: 'zero', reportScaleTotals: true, filters: [{ column: 'region', type: 'single' }],
  };
  const [filter] = getChartFilters(config, columns);
  config.reportFilters = { [filter.key]: { values: ['North'] } };
  const state = {
    getRows: () => rows, getColumnPaths: () => columns, revision: 1,
    resolveColumnPath: (_table, row, path) => String(row[path] ?? ''),
  };
  const html = renderToStaticMarkup(React.createElement(ReportChart, { config, state }));
  assert.ok(html.includes('background-color:'));
  assert.doesNotMatch(html, /scope="row">B</);
  assert.equal((html.match(/background-color:/g) ?? []).length, 2);
  const plain = renderToStaticMarkup(React.createElement(ReportChart, { config: { ...config, reportPercentScale: 'off' }, state }));
  assert.doesNotMatch(plain, /background-color:/);
});

test('saved report date range includes the last day and intersects with selected regions', async () => {
  const { getChartFilters } = await server.ssrLoadModule('/src/chartFilters.ts');
  const { encodeReportChart, decodeReportChart } = await server.ssrLoadModule('/shared/reportChart.ts');
  const columns = [
    { path: 'date', label: 'Date', type: 'datetime' },
    { path: 'region', label: 'Region', type: 'text' },
    { path: 'amount', label: 'Amount', type: 'decimal' },
  ];
  const config = {
    id: 'year', title: 'Sales', type: 'table', table: 'sales', xColumn: 'region', yColumn: 'amount',
    aggregate: 'sum', tableRows: ['region'], filters: [{ column: 'date', type: 'range' }, { column: 'region' }],
  };
  const [date, region] = getChartFilters(config, columns);
  config.reportFilters = {
    [date.key]: { from: '2025-01-01', through: '2025-12-31' },
    [region.key]: { values: ['East'] },
  };
  const state = {
    getRows: () => [
      { region: 'East', date: '2024-12-31T23:59', amount: 100 },
      { region: 'East', date: '2025-01-01T00:00', amount: 10 },
      { region: 'East', date: '2025-12-31T23:59', amount: 15 },
      { region: 'West', date: '2025-12-31T23:59', amount: 30 },
      { region: 'East', date: '2026-01-01T00:00', amount: 40 },
    ],
    getColumnPaths: () => columns, revision: 1,
    resolveColumnPath: (_table, row, path) => String(row[path] ?? ''),
  };
  const saved = decodeReportChart(encodeReportChart(config));
  const html = renderToStaticMarkup(React.createElement(ReportChart, { config: saved, state }));
  assert.match(html, />East</);
  assert.doesNotMatch(html, />West<|<input|<button/);
  const amounts = [...html.matchAll(/<td[^>]*>([^<]*)<\/td>/g)].map(match => match[1]);
  assert.ok(amounts.length > 0);
  assert.deepEqual([...new Set(amounts)], ['25']);
});

function renderScalePivot(overrides = {}, rows = [
  { item: 'A', year: '2023', amount: 10 },
  { item: 'A', year: '2024', amount: 20 },
  { item: 'B', year: '2023', amount: 30 },
  { item: 'B', year: '2024', amount: 40 },
]) {
  const columns = [
    { path: 'item', label: 'Item', type: 'text' },
    { path: 'year', label: 'Year', type: 'text' },
    { path: 'amount', label: 'Amount', type: 'decimal' },
  ];
  const config = {
    id: 'pivot', title: 'Pivot', type: 'table', table: 'sales',
    xColumn: 'item', yColumn: 'amount', aggregate: 'sum',
    tableRows: ['item'], tableColumns: ['year'], tablePercentChange: true,
    ...overrides,
  };
  const state = {
    getRows: () => rows, getColumnPaths: () => columns, revision: 1,
    resolveColumnPath: (_table, row, path) => String(row[path] ?? ''),
  };
  const html = renderToStaticMarkup(React.createElement(ReportChart, { config, state }));
  const body = html.match(/<tbody>([\s\S]*?)<\/tbody>/)?.[1];
  assert.ok(body);
  return [...body.matchAll(/<tr[^>]*>([\s\S]*?)<\/tr>/g)].map(row =>
    [...row[1].matchAll(/<td([^>]*)>([^<]*)<\/td>/g)].map(cell => ({
      value: cell[2],
      color: cell[1].match(/background-color:([^;" ]+(?: [^;" ]+)*)/)?.[1],
    }))
  );
}

test('legacy report scales map to independent symmetric column scales', () => {
  const plain = renderScalePivot();
  assert.ok(plain.flat().every(cell => !cell.color));
  const values = renderScalePivot({ reportValueScale: 'range' });
  const valueCells = values.flat().filter(cell => cell.color);
  assert.equal(valueCells.length, 4);
  assert.equal(normalized(valueCells.find(cell => cell.value === '30').color), normalized(highColor));
  assert.equal(normalized(valueCells.find(cell => cell.value === '40').color), normalized(highColor));
  assert.equal(normalized(valueCells.find(cell => cell.value === '10').color), tableColor(1 / 3));
  const percents = renderScalePivot({ reportPercentScale: 'range' });
  assert.equal(percents.flat().filter(cell => cell.color).length, 2);
  assert.ok(percents.flat().filter(cell => cell.color).every(cell => cell.value.includes('%')));
  const both = renderScalePivot({ reportValueScale: 'range', reportPercentScale: 'range' });
  assert.equal(both.flat().filter(cell => cell.color).length, 6);
  assert.deepEqual(both.flat().filter(cell => cell.color && cell.value.includes('%')),
    percents.flat().filter(cell => cell.color));
  const reversed = renderScalePivot({ reportValueScale: 'range-reversed' }).flat();
  assert.equal(normalized(reversed.find(cell => cell.value === '40').color), normalized(lowColor));
  const noComparison = renderScalePivot({ reportPercentScale: 'range', tablePercentChange: false });
  assert.ok(noComparison.flat().every(cell => !cell.color));
});

test('report pivot totals only participate when opted in', () => {
  const excluded = renderScalePivot({ reportValueScale: 'range', reportPercentScale: 'range' });
  assert.ok(excluded.at(-1).every(cell => !cell.color));
  const included = renderScalePivot({
    reportValueScale: 'range', reportPercentScale: 'range', reportScaleTotals: true,
  });
  assert.ok(included.at(-1).some(cell => cell.color));
  assert.ok(included.flat().filter(cell => cell.color).length > excluded.flat().filter(cell => cell.color).length);
  assert.notEqual(included.flat().find(cell => cell.value === '40')?.color,
    excluded.flat().find(cell => cell.value === '40')?.color);
});

test('one-sided and mixed-sign columns center zero', () => {
  const rows = [
    { item: 'A', year: '2023', amount: -10 },
    { item: 'A', year: '2024', amount: 0 },
    { item: 'B', year: '2023', amount: 20 },
  ];
  const cells = renderScalePivot({ reportValueScale: 'zero', tablePercentChange: false }, rows).flat();
  assert.equal(normalized(cells.find(cell => cell.value === '-10').color), tableColor(-0.5));
  assert.equal(normalized(cells.find(cell => cell.value === '0').color), neutralColor);
  assert.equal(normalized(cells.find(cell => cell.value === '20').color), normalized(highColor));
  const positive = renderScalePivot({ reportValueScale: 'range', tablePercentChange: false }, [
    { item: 'A', year: '2023', amount: 10 },
    { item: 'A', year: '2024', amount: 20 },
    { item: 'B', year: '2023', amount: 30 },
  ]).flat();
  assert.equal(normalized(positive.find(cell => cell.value === '10').color), tableColor(1 / 3));
  assert.equal(normalized(positive.find(cell => cell.value === '20').color), normalized(highColor));
});

test('table context applies formatting to an individual pivot column', () => {
  const config = {
    id: 'pivot', title: 'Pivot', type: 'table', table: 'sales',
    xColumn: 'item', yColumn: 'amount', aggregate: 'sum',
    tableRows: ['item'], tableColumns: ['year'], tablePercentChange: true,
  };
  const columns = [
    { path: 'item', label: 'Item', type: 'text' },
    { path: 'year', label: 'Year', type: 'text' },
    { path: 'amount', label: 'Amount', type: 'decimal' },
  ];
  const rows = [
    { item: 'A', year: '2023', amount: 10 },
    { item: 'A', year: '2024', amount: 20 },
    { item: 'B', year: '2023', amount: 30 },
    { item: 'B', year: '2024', amount: 40 },
  ];
  const state = {
    getRows: () => rows, getColumnPaths: () => columns, revision: 1,
    resolveColumnPath: (_table, row, path) => String(row[path] ?? ''),
  };
  const view = {
    source: JSON.stringify([config.id, config.table, config.tableRows, config.tableColumns]),
    filters: {},
    formats: { [JSON.stringify(['_col', '2024', 'Total'])]: { type: 'scale', low: '#ff0000', high: '#00ff00' } },
  };
  for (const tablePercentChange of [true, false]) {
    const html = renderToStaticMarkup(React.createElement(TableContext.Provider, { value: { view } },
      React.createElement(ReportChart, { config: { ...config, tablePercentChange }, state })));
    const colored = [...html.matchAll(/<td([^>]*background-color:[^>]*)>([^<]*)<\/td>/g)];
    assert.deepEqual(colored.map(match => match[2]), ['20', '40']);
  }
});

test('report filter groups keep fixed values with their columns across an unfinished filter', async () => {
  const { ReportChartConfig } = await server.ssrLoadModule('/src/ChartConfigModal.tsx');
  const { getChartFilters } = await server.ssrLoadModule('/src/chartFilters.ts');
  const columns = [
    { path: 'region', label: 'Region', type: 'text' },
    { path: 'amount', label: 'Amount', type: 'decimal' },
  ];
  const config = {
    id: 'sales', type: 'bar', table: 'sales', xColumn: 'region', yColumn: 'amount', aggregate: 'sum',
    filters: [{ column: 'region' }, { column: '' }, { column: 'amount', type: 'range' }],
  };
  const [region, amount] = getChartFilters(config, columns);
  config.reportFilters = { [region.key]: { values: ['East'] }, [amount.key]: { from: '10', through: '20' } };
  const tableIds = ['sales'];
  const html = renderToStaticMarkup(React.createElement(ReportChartConfig, {
    config, tableIds, getColumnPaths: () => columns, value: '', onChange: () => {},
    reportState: { tableIds, bookReady: true, getRequiredTables: roots => roots, hasRows: () => true, getRows: () => [] },
  }));
  const groups = html.split(/role="group" aria-label="Filter \d+"/).slice(1);
  assert.equal(groups.length, 3);
  assert.match(groups[0], />East</);
  assert.doesNotMatch(groups[1], />East<|Filter Amount by range/);
  assert.match(groups[2], /Filter Amount by range \(10 to 20\)/);
});
