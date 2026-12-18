const test = require('node:test');
const assert = require('node:assert/strict');
const path = require('path');
const { parseOrders, buildReportData, buildEmailHtml } = require('../src/report.gs');
const { makeEnvironment, loadCsv } = require('./fake-google');

const SAMPLE = loadCsv(path.join(__dirname, '..', 'sample', 'orders.csv'));
const HEADER = SAMPLE[0];

test('broken rows are reported, not counted', () => {
  const { orders, problems } = parseOrders(SAMPLE);
  assert.equal(orders.length + problems.length, SAMPLE.length - 1);
  const reasons = problems.map((p) => p.reason).join(' | ');
  assert.match(reasons, /duplicate order ID \(first on row 7\)/);
  assert.match(reasons, /date not recognised/);
  assert.match(reasons, /quantity is not a positive number/);
  assert.match(reasons, /unknown status "pending"/);
  assert.equal(problems.length, 4);
});

test('dates in several formats and money with symbols are understood', () => {
  const { orders, problems } = parseOrders([
    HEADER,
    ['2026-12-01', 'A1', 'X', 'Lamp', 2, '$39.50', 'Anna', 'Paid'],
    ['02.12.2026', 'A2', 'X', 'Lamp', 1, '39,5', 'Anna', 'paid'],
    [new Date(2026, 11, 3), 'A3', 'X', 'Lamp', 1, 10, 'Anna', ''],
  ]);
  assert.deepEqual(problems, []);
  assert.deepEqual(orders.map((o) => [o.date.toISOString().slice(0, 10), o.amount, o.status]), [
    ['2026-12-01', 79, 'paid'], ['2026-12-02', 39.5, 'paid'], ['2026-12-03', 10, 'paid'],
  ]);
});

test('missing columns give a clear error', () => {
  assert.throws(() => parseOrders([['Date', 'Order ID']]), /missing columns: Customer, Product/);
});

test('totals match an independent recount of the sample', () => {
  const { orders } = parseOrders(SAMPLE);
  const data = buildReportData(orders, { days: 7 });
  assert.deepEqual(data.period, { start: '2026-12-07', end: '2026-12-13', days: 7 });
  assert.deepEqual(data.previousPeriod, { start: '2026-11-30', end: '2026-12-06' });

  // Recount straight from the CSV, skipping the four broken rows by ID.
  const broken = new Set(['ORD-9001', 'ORD-9002', 'ORD-9003']);
  let dupSeen = false;
  const rows = SAMPLE.slice(1).filter((r) => {
    if (broken.has(r[1])) return false;
    if (r[1] === 'ORD-1005') { if (dupSeen) return false; dupSeen = true; }
    return true;
  });
  const inWeek = rows.filter((r) => r[0] >= '2026-12-07' && r[0] <= '2026-12-13' && r[7] === 'Paid');
  const revenue = Math.round(inWeek.reduce((s, r) => s + r[4] * r[5], 0) * 100) / 100;
  assert.equal(data.totals.revenue, revenue);
  assert.equal(data.totals.orders, inWeek.length);
  assert.equal(data.daily.length, 7);
  assert.equal(data.daily.reduce((s, d) => s + d.revenue, 0).toFixed(2), revenue.toFixed(2));
  assert.equal(data.managers.reduce((s, m) => s + m.revenue, 0).toFixed(2), revenue.toFixed(2));
  assert.ok(data.topProducts.length <= 5);
  for (let i = 1; i < data.topProducts.length; i++) assert.ok(data.topProducts[i - 1].revenue >= data.topProducts[i].revenue);
});

test('change is "new" when the previous period had nothing', () => {
  const { orders } = parseOrders([HEADER, ['2026-12-10', 'B1', 'X', 'Lamp', 1, 50, 'Anna', 'Paid']]);
  const data = buildReportData(orders, { days: 7 });
  assert.equal(data.changes.revenue, null);
  assert.match(buildEmailHtml(data, 0, ''), /new/);
});

test('end to end in a fake spreadsheet: Report, Problems, Settings, email, trigger', () => {
  const env = makeEnvironment(SAMPLE, [
    ['Setting', 'Value', 'Notes'],
    ['Report email', 'owner@example.com', ''],
    ['Period, days', 7, ''],
    ['Report end date', '', ''],
    ['Send hour', 9, ''],
  ]);
  env.context.buildAndSendReport();

  const report = env.sheets.Report;
  assert.match(report.get(1, 1), /^Sales report 2026-12-07 to 2026-12-13$/);
  const kpi = report.rowsAt(4, 1, 4);
  assert.deepEqual(kpi[0], ['Metric', 'This period', 'Previous', 'Change']);
  assert.equal(kpi[1][0], 'Revenue');
  assert.equal(report.formats['5,2'].numberFormat, '$#,##0.00');
  assert.ok(['#1d6b40', '#b42318', '#222222'].includes(report.formats['5,4'].fontColor));
  assert.equal(report.charts.length, 1);
  assert.equal(report.charts[0].type, 'COLUMN');
  // The chart sits below the daily table, clear of every table on the tab.
  const lastUsedRow = report.data.length;
  assert.ok(report.charts[0].position[0] > lastUsedRow, `chart at row ${report.charts[0].position[0]}, tables end at ${lastUsedRow}`);

  const problems = env.sheets.Problems.rowsAt(1, 1, 3);
  assert.equal(problems.length, 5); // header + 4 broken rows

  assert.equal(env.sent.length, 1);
  assert.equal(env.sent[0].to, 'owner@example.com');
  assert.match(env.sent[0].subject, /^Sales report 2026-12-07 to 2026-12-13: \$[\d,]+\.\d\d \([+-]?[\d.]+%|new\)/);
  assert.match(env.sent[0].htmlBody, /4 row\(s\) in the Orders sheet were left out/);

  // Running it again replaces the chart instead of stacking a second one.
  env.context.buildReport();
  assert.equal(env.sheets.Report.charts.length, 1);

  env.context.installDailyTrigger();
  env.context.installDailyTrigger();
  assert.equal(env.triggers().length, 1);
  assert.equal(env.triggers()[0].spec.hour, 9);
  env.context.removeDailyTrigger();
  assert.equal(env.triggers().length, 0);
});

test('first run creates the Settings tab and refuses to email without an address', () => {
  const env = makeEnvironment(SAMPLE, null);
  assert.throws(() => env.context.buildAndSendReport(), /Fill in "Report email"/);
  assert.equal(env.sheets.Settings.get(2, 1), 'Report email');
  assert.equal(env.sent.length, 0);
});
