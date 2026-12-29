import { after, test } from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'vite';

const server = await createServer({
  configFile: false,
  server: { middlewareMode: true, hmr: false, watch: null },
  optimizeDeps: { noDiscovery: true },
  appType: 'custom',
});
after(() => server.close());
const { applyChartValueFormat, previewChartValueFormat } = await server.ssrLoadModule('/src/chartFormat.ts');
const { getColumnDisplayFormat } = await server.ssrLoadModule('/src/columnDisplayFormat.ts');

const format = (value, valueFormat) => applyChartValueFormat(value, { valueFormat });

test('calculations use expr-eval before applying a separate display template', () => {
  assert.equal(applyChartValueFormat(1234567, { valueCalc: 'value / 1000', valueFormat: '{value:,.2f} km' }), '1,234.57 km');
  assert.equal(applyChartValueFormat(12, { valueCalc: '({value} + 4) * 3 / 2', valueFormat: '{value:.1f}' }), '24.0');
  assert.equal(applyChartValueFormat(12, { valueCalc: 'sqrt(value) + round(2.4)', valueFormat: '{value:.2f}' }), '5.46');
  assert.equal(applyChartValueFormat(12, { valueCalc: 'value * 2' }), '24');
});

test('nonfinite calculations display an em dash', () => {
  assert.equal(applyChartValueFormat(12, { valueCalc: 'value / 0', valueFormat: '{value:.2f}' }), '—');
});

test('existing formats and literal suffixes remain supported', () => {
  assert.equal(format(1234.567, '{value:,.2f} km'), '1,234.57 km');
  assert.equal(format(12, '{value} / day'), '12 / day');
  assert.equal(format(0.125, '{value:.1%}'), '12.5%');
});

test('preview applies the calculation before formatting its sample', () => {
  assert.equal(previewChartValueFormat('{value:,.2f} km', 'value / 1000'), '1.23 km');
  assert.equal(previewChartValueFormat('{value:,.2f}'), '1,234.57');
  assert.equal(previewChartValueFormat('{value:.1%}'), '12.5%');
});

test('ordinary column formatting retains its existing template behavior', () => {
  const number = getColumnDisplayFormat('decimal', '{value:,.2f} USD');
  assert.equal(number('1234.567'), '1,234.57 USD');
  assert.equal(number('invalid'), 'invalid');
  const text = getColumnDisplayFormat('text', '{upper}');
  assert.equal(text('Hello'), 'HELLO');
  const bool = getColumnDisplayFormat('bool', '{yesNo}');
  assert.equal(bool('true'), 'Yes');
});
