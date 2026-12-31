import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

const server = await createServer({
  configFile: false, server: { middlewareMode: true, hmr: false, watch: null },
  optimizeDeps: { noDiscovery: true }, appType: 'custom',
});
after(() => server.close());
const { reportTableRows } = await server.ssrLoadModule('/src/reportTableView.ts');
const { isReportDefinition } = await server.ssrLoadModule('/shared/reportTypes.ts');

const columns = [
  { key: 'label', display: row => row.label },
  { key: 'value', display: row => String(row.value ?? ''), number: row => row.value },
];
const rows = [
  { label: 'Site 10', value: 12 },
  { label: 'Site 2', value: -2.1 },
  { label: 'Site 2', value: 3 },
  { label: 'Site 1' },
];
const view = { source: 'Sales', filters: {}, sort: { key: 'value', dir: 'asc' } };

test('numeric sort is stable, leaves blanks last, and preserves workbook order', () => {
  assert.deepEqual(reportTableRows(rows, columns, view).map(r => r.value), [-2.1, 3, 12, undefined]);
  const descending = { ...view, sort: { key: 'value', dir: 'desc' } };
  assert.deepEqual(reportTableRows(rows, columns, descending).map(r => r.value), [12, 3, -2.1, undefined]);
  assert.deepEqual(rows.map(r => r.value), [12, -2.1, 3, undefined]);
  assert.deepEqual(reportTableRows(rows, columns, { ...view, sort: { key: 'label', dir: 'asc' } }),
    [rows[3], rows[1], rows[2], rows[0]]);
});

test('filters combine across columns, support blanks and ignore deleted columns', () => {
  const filters = { label: ['Site 2', 'Site 1'], value: ['', '3'], removed: ['x'] };
  assert.deepEqual(reportTableRows(rows, columns, { ...view, filters }), [rows[2], rows[3]]);
  assert.deepEqual(reportTableRows(rows, columns, { ...view, filters: { label: ['missing'] } }), []);
});

test('row limits apply after filtering and sorting without changing the source', () => {
  const filtered = { ...view, filters: { label: ['Site 2', 'Site 10'] },
    sort: { key: 'value', dir: 'desc' } };
  assert.deepEqual(reportTableRows(rows, columns, filtered, 2), [rows[0], rows[2]]);
  assert.deepEqual(reportTableRows(rows, columns, filtered, 1), [rows[0]]);
  assert.deepEqual(reportTableRows(rows, columns, filtered, 10), [rows[0], rows[2], rows[1]]);
  assert.deepEqual(reportTableRows(rows, columns, filtered), [rows[0], rows[2], rows[1]]);
  assert.deepEqual(rows.map(r => r.value), [12, -2.1, 3, undefined]);
});

test('both report table kinds accept saved views and reject malformed settings', () => {
  for (const type of ['Table', 'Chart']) {
    const valid = view => isReportDefinition({ version: 1, data: { root: { props: {} },
      content: [{ type, props: { id: 'block', chart: '', table: 'Sales', view } }] } });
    assert.equal(valid(undefined), true);
    assert.equal(valid({ ...view, filters: { label: ['Site 1'] } }), true);
    assert.equal(valid({ ...view, filters: { label: [null] } }), false);
    assert.equal(valid({ ...view, sort: { key: 'value', dir: 'invalid' } }), false);
  }
});

test('table and chart definitions validate row numbering and row limits', () => {
  for (const type of ['Table', 'Chart']) {
    const valid = props => isReportDefinition({ version: 1, data: { root: { props: {} },
      content: [{ type, props: { id: 'block', chart: '', table: 'Sales', ...props } }] } });
    assert.equal(valid({}), true);
    if (type === 'Table') {
      assert.equal(valid({ showTotalRow: true, rowLimit: 1 }), true);
      assert.equal(valid({ showTotalRow: false }), true);
      assert.equal(valid({ showTotalRow: 'true' }), false);
    }
    for (const showRowNumbers of [true, false]) assert.equal(valid({ showRowNumbers, rowLimit: 5 }), true);
    for (const showRowNumbers of [null, 1, 'true']) assert.equal(valid({ showRowNumbers }), false);
    for (const rowLimit of [1, 20, Number.MAX_SAFE_INTEGER]) {
      assert.equal(valid({ rowLimit }), true, `${type} should accept ${rowLimit}`);
    }
    for (const rowLimit of [0, -1, 1.5, '10', null, Number.MAX_SAFE_INTEGER + 1]) {
      assert.equal(valid({ rowLimit }), false, `${type} should reject ${rowLimit}`);
    }
  }
});

test('report column formats allow only recognised types and six-digit hex colours', () => {
  const valid = format => isReportDefinition({ version: 1, data: { root: { props: {} },
    content: [{ type: 'Table', props: { id: 't', title: '', table: 'Sales',
      view: { ...view, formats: { value: format } } } }] } });
  assert.equal(valid({ type: 'scale', low: '#d73027', high: '#1a9850', includeTotal: true }), true);
  assert.equal(valid({ type: 'fill', color: '#AB12ef' }), true);
  assert.equal(valid({ type: 'off' }), true);
  for (const format of [null, { type: 'gradient' }, { type: 'fill', color: 'red' },
    { type: 'scale', low: '#ffffff' }, { type: 'fill', color: '#ffffff', includeTotal: 'yes' }]) {
    assert.equal(valid(format), false);
  }
});

test('scale formats validate optional finite midpoints and six-digit midpoint colours', () => {
  const valid = format => isReportDefinition({ version: 1, data: { root: { props: {} },
    content: [{ type: 'Table', props: { id: 't', title: '', table: 'Sales',
      view: { ...view, formats: { value: format } } } }] } });
  const scale = { type: 'scale', low: '#d73027', high: '#1a9850' };
  assert.equal(valid({ ...scale, midpoint: -2.5, midColor: '#Ab12EF' }), true);
  assert.equal(valid({ ...scale, midpoint: 0 }), true);
  assert.equal(valid({ ...scale, midColor: '#ffffff' }), true);
  for (const midpoint of [NaN, Infinity, -Infinity, '0', null]) {
    assert.equal(valid({ ...scale, midpoint }), false);
  }
  for (const midColor of ['red', '#fff', '#12345g', '', null, 123]) {
    assert.equal(valid({ ...scale, midColor }), false);
  }
});

test('scale limits must be finite and strictly surround the midpoint', () => {
  const valid = format => isReportDefinition({ version: 1, data: { root: { props: {} },
    content: [{ type: 'Table', props: { id: 't', title: '', table: 'Sales',
      view: { ...view, formats: { value: format } } } }] } });
  const scale = { type: 'scale', low: '#d73027', high: '#1a9850' };
  assert.equal(valid({ ...scale, lowerLimit: -0.25, upperLimit: 0.5 }), true);
  assert.equal(valid({ ...scale, lowerLimit: -1 }), true);
  assert.equal(valid({ ...scale, upperLimit: 1 }), true);
  assert.equal(valid({ ...scale, midpoint: 5, lowerLimit: 2, upperLimit: 8 }), true);
  for (const limit of [NaN, Infinity, -Infinity, '1', null]) {
    assert.equal(valid({ ...scale, lowerLimit: limit }), false);
    assert.equal(valid({ ...scale, upperLimit: limit }), false);
  }
  for (const format of [
    { lowerLimit: 0 }, { lowerLimit: 1 }, { upperLimit: 0 }, { upperLimit: -1 },
    { midpoint: 5, lowerLimit: 5 }, { midpoint: 5, lowerLimit: 6 },
    { midpoint: 5, upperLimit: 5 }, { midpoint: 5, upperLimit: 4 },
  ]) {
    assert.equal(valid({ ...scale, ...format }), false);
  }
});

test('report column orders accept unique keys and ignore removed columns', async () => {
  const { reportTableColumns } = await server.ssrLoadModule('/src/reportTableView.ts');
  const valid = columnOrder => isReportDefinition({ version: 1, data: { root: { props: {} },
    content: [{ type: 'Chart', props: { id: 'p', title: '', chart: 'pivot', view: { ...view, columnOrder } } }] } });
  assert.equal(valid(['value', 'old']), true);
  for (const invalid of ['value', [1], ['value', 'value'], null]) assert.equal(valid(invalid), false);
  assert.deepEqual(reportTableColumns(columns, { ...view, columnOrder: ['old', 'value'] }), [columns[1], columns[0]]);
  assert.equal(reportTableColumns(columns, view), columns);
});

test('report column labels accept nonblank strings and reject malformed labels', () => {
  for (const type of ['Table', 'Chart']) {
    const valid = columnLabels => isReportDefinition({ version: 1, data: { root: { props: {} },
      content: [{ type, props: { id: 'p', title: '', chart: 'pivot', table: 'Sales',
        view: { ...view, columnLabels } } }] } });
    assert.equal(valid({}), true);
    assert.equal(valid({ value: 'Revenue', '["_total","Total"]': 'All years' }), true);
    for (const invalid of [null, [], 'Revenue', { value: '' }, { value: '   ' },
      { value: null }, { value: 42 }, { value: ['Revenue'] }]) {
      assert.equal(valid(invalid), false, `${type} should reject ${JSON.stringify(invalid)}`);
    }
  }
});
