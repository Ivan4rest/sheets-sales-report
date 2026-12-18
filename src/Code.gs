/**
 * Google Sheets glue: reads the Orders tab, writes the Report and Problems tabs,
 * emails the summary and installs a daily trigger. Logic lives in report.gs.
 */

var SHEET_ORDERS = 'Orders';
var SHEET_REPORT = 'Report';
var SHEET_PROBLEMS = 'Problems';
var SHEET_SETTINGS = 'Settings';
var DEFAULT_SETTINGS = [
  ['Setting', 'Value', 'Notes'],
  ['Report email', '', 'Who gets the report; several addresses separated by commas'],
  ['Period, days', 7, 'Length of the period; it is compared with the same number of days before it'],
  ['Report end date', '', 'Leave empty to use the latest order date'],
  ['Send hour', 8, 'Hour (0-23, spreadsheet time zone) for the daily run'],
];

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Reports')
    .addItem('Build report now', 'buildReport')
    .addItem('Build and email report', 'buildAndSendReport')
    .addSeparator()
    .addItem('Turn on daily report', 'installDailyTrigger')
    .addItem('Turn off daily report', 'removeDailyTrigger')
    .addToUi();
}

function getOrCreateSheet_(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function readSettings_(ss) {
  var sheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_SETTINGS);
    sheet.getRange(1, 1, DEFAULT_SETTINGS.length, 3).setValues(DEFAULT_SETTINGS);
    sheet.getRange(1, 1, 1, 3).setFontWeight('bold');
  }
  var values = sheet.getDataRange().getValues();
  var map = {};
  values.slice(1).forEach(function (r) { map[String(r[0]).trim()] = r[1]; });
  return {
    email: String(map['Report email'] || '').trim(),
    days: Number(map['Period, days']) || 7,
    endDay: map['Report end date'] || null,
    hour: map['Send hour'] === '' || map['Send hour'] === undefined ? 8 : Number(map['Send hour']),
  };
}

/** Builds the Report and Problems tabs. Returns what it built, for the email step. */
function buildReport() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var settings = readSettings_(ss);
  var orders = ss.getSheetByName(SHEET_ORDERS);
  if (!orders) throw new Error('No "' + SHEET_ORDERS + '" tab in this spreadsheet');

  var parsed = parseOrders(orders.getDataRange().getValues());
  var data = buildReportData(parsed.orders, { days: settings.days, endDay: settings.endDay });
  writeReport_(getOrCreateSheet_(ss, SHEET_REPORT), data);
  writeProblems_(getOrCreateSheet_(ss, SHEET_PROBLEMS), parsed.problems);
  return { data: data, problems: parsed.problems, settings: settings, url: ss.getUrl() };
}

function buildAndSendReport() {
  var result = buildReport();
  if (!result.settings.email) {
    throw new Error('Fill in "Report email" on the Settings tab first');
  }
  MailApp.sendEmail({
    to: result.settings.email,
    subject: 'Sales report ' + result.data.period.start + ' to ' + result.data.period.end +
      ': ' + formatMoney_(result.data.totals.revenue) + ' (' + formatChange_(result.data.changes.revenue) + ')',
    htmlBody: buildEmailHtml(result.data, result.problems.length, result.url),
  });
  return result;
}

function writeReport_(sheet, data) {
  sheet.clear();
  sheet.getCharts().forEach(function (c) { sheet.removeChart(c); });

  var t = data.totals;
  var p = data.previousTotals;
  var c = data.changes;
  sheet.getRange('A1').setValue('Sales report ' + data.period.start + ' to ' + data.period.end)
    .setFontSize(16).setFontWeight('bold');
  sheet.getRange('A2').setValue('Compared with ' + data.previousPeriod.start + ' to ' + data.previousPeriod.end)
    .setFontColor('#666666');

  var kpi = [
    ['Metric', 'This period', 'Previous', 'Change'],
    ['Revenue', t.revenue, p.revenue, formatChange_(c.revenue)],
    ['Paid orders', t.orders, p.orders, formatChange_(c.orders)],
    ['Average order', t.averageOrder, p.averageOrder, formatChange_(c.averageOrder)],
    ['Refunds', t.refunds, p.refunds, ''],
    ['Cancelled orders', t.cancelled, p.cancelled, ''],
  ];
  writeTable_(sheet, 4, 1, kpi);
  sheet.getRange(5, 2, 1, 2).setNumberFormat('$#,##0.00');
  sheet.getRange(7, 2, 2, 2).setNumberFormat('$#,##0.00');
  colourChanges_(sheet.getRange(5, 4, 3, 1));

  var dailyRow = 4 + kpi.length + 2;
  var daily = [['Day', 'Paid orders', 'Revenue']].concat(data.daily.map(function (d) { return [d.day, d.orders, d.revenue]; }));
  writeTable_(sheet, dailyRow, 1, daily);
  sheet.getRange(dailyRow + 1, 3, data.daily.length, 1).setNumberFormat('$#,##0.00');

  var products = [['Top product', 'Qty', 'Revenue']].concat(data.topProducts.map(function (x) { return [x.key, x.quantity, x.revenue]; }));
  writeTable_(sheet, 4, 6, products);
  sheet.getRange(5, 8, Math.max(data.topProducts.length, 1), 1).setNumberFormat('$#,##0.00');

  var mRow = 4 + products.length + 2;
  var managers = [['Manager', 'Orders', 'Revenue', 'Share']].concat(data.managers.map(function (m) { return [m.key, m.orders, m.revenue, m.share / 100]; }));
  writeTable_(sheet, mRow, 6, managers);
  sheet.getRange(mRow + 1, 8, Math.max(data.managers.length, 1), 1).setNumberFormat('$#,##0.00');
  sheet.getRange(mRow + 1, 9, Math.max(data.managers.length, 1), 1).setNumberFormat('0.0%');

  var chart = sheet.newChart()
    .setChartType(Charts.ChartType.COLUMN)
    .addRange(sheet.getRange(dailyRow, 1, daily.length, 1))
    .addRange(sheet.getRange(dailyRow, 3, daily.length, 1))
    .setPosition(dailyRow + daily.length + 2, 1, 0, 0)
    .setOption('title', 'Revenue by day')
    .setOption('legend', { position: 'none' })
    .setOption('colors', ['#2e9b5f'])
    .build();
  sheet.insertChart(chart);
  sheet.autoResizeColumns(1, 9);
}

function writeTable_(sheet, row, col, values) {
  var range = sheet.getRange(row, col, values.length, values[0].length);
  range.setValues(values);
  sheet.getRange(row, col, 1, values[0].length).setFontWeight('bold').setBackground('#e8f3ec');
  return range;
}

function colourChanges_(range) {
  var colours = range.getValues().map(function (r) {
    var v = String(r[0]);
    return [v.charAt(0) === '+' ? '#1d6b40' : v.charAt(0) === '-' ? '#b42318' : '#222222'];
  });
  range.setFontColors(colours);
}

function writeProblems_(sheet, problems) {
  sheet.clear();
  var values = [['Row in Orders', 'Order ID', 'Why it was left out']];
  if (!problems.length) values.push(['', '', 'No problems found']);
  problems.forEach(function (p) { values.push([p.row, p.orderId, p.reason]); });
  writeTable_(sheet, 1, 1, values);
  sheet.autoResizeColumns(1, 3);
}

/** One time-driven trigger at the hour from Settings; running it again replaces the old one. */
function installDailyTrigger() {
  removeDailyTrigger();
  var settings = readSettings_(SpreadsheetApp.getActiveSpreadsheet());
  ScriptApp.newTrigger('buildAndSendReport').timeBased().everyDays(1).atHour(settings.hour).create();
  return settings.hour;
}

function removeDailyTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'buildAndSendReport') ScriptApp.deleteTrigger(t);
  });
}
