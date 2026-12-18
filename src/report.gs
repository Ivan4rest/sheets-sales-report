/**
 * Pure report logic: no Google services here, so it runs the same in Apps Script and in Node tests.
 * Apps Script shares one global scope across files, so these functions are visible from Code.gs.
 */

var COLUMNS = ['Date', 'Order ID', 'Customer', 'Product', 'Quantity', 'Unit price', 'Manager', 'Status'];
var DAY_MS = 24 * 60 * 60 * 1000;

function toDay_(value) {
  if (value instanceof Date && !isNaN(value)) {
    return new Date(Date.UTC(value.getFullYear(), value.getMonth(), value.getDate()));
  }
  var s = String(value || '').trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3]));
  m = s.match(/^(\d{1,2})[./](\d{1,2})[./](\d{4})$/); // 31.12.2026 or 31/12/2026
  if (m) return new Date(Date.UTC(+m[3], +m[2] - 1, +m[1]));
  return null;
}

function toNumber_(value) {
  if (typeof value === 'number') return value;
  var s = String(value || '').replace(/[\s$€£]/g, '').replace(',', '.');
  if (s === '' || isNaN(Number(s))) return NaN;
  return Number(s);
}

function isoDay_(d) {
  return d.toISOString().slice(0, 10);
}

/**
 * Turns raw sheet rows (header first) into clean orders plus a list of problems.
 * Problem rows are left out of the totals and reported instead of silently skewing them.
 */
function parseOrders(values) {
  var header = values[0].map(function (h) { return String(h).trim(); });
  var idx = {};
  COLUMNS.forEach(function (c) { idx[c] = header.indexOf(c); });
  var missing = COLUMNS.filter(function (c) { return idx[c] === -1; });
  if (missing.length) throw new Error('Orders sheet is missing columns: ' + missing.join(', '));

  var orders = [];
  var problems = [];
  var seen = {};
  for (var i = 1; i < values.length; i++) {
    var r = values[i];
    var rowNo = i + 1;
    if (r.every(function (c) { return String(c).trim() === ''; })) continue;
    var id = String(r[idx['Order ID']]).trim();
    var date = toDay_(r[idx['Date']]);
    var qty = toNumber_(r[idx['Quantity']]);
    var price = toNumber_(r[idx['Unit price']]);
    var status = String(r[idx['Status']] || '').trim().toLowerCase() || 'paid';
    var reasons = [];
    if (!id) reasons.push('no order ID');
    else if (seen[id]) reasons.push('duplicate order ID (first on row ' + seen[id] + ')');
    if (!date) reasons.push('date not recognised');
    if (isNaN(qty) || qty <= 0) reasons.push('quantity is not a positive number');
    if (isNaN(price) || price < 0) reasons.push('unit price is not a number');
    if (['paid', 'refunded', 'cancelled'].indexOf(status) === -1) reasons.push('unknown status "' + status + '"');
    if (reasons.length) {
      problems.push({ row: rowNo, orderId: id, reason: reasons.join('; ') });
      continue;
    }
    seen[id] = rowNo;
    orders.push({
      date: date,
      id: id,
      customer: String(r[idx['Customer']]).trim(),
      product: String(r[idx['Product']]).trim() || '(no product)',
      quantity: qty,
      amount: Math.round(qty * price * 100) / 100,
      manager: String(r[idx['Manager']]).trim() || '(unassigned)',
      status: status,
    });
  }
  return { orders: orders, problems: problems };
}

function sumBy_(list, keyFn) {
  var map = {};
  list.forEach(function (o) {
    var k = keyFn(o);
    if (!map[k]) map[k] = { key: k, orders: 0, revenue: 0, quantity: 0 };
    map[k].orders += 1;
    map[k].revenue = Math.round((map[k].revenue + o.amount) * 100) / 100;
    map[k].quantity += o.quantity;
  });
  return Object.keys(map).map(function (k) { return map[k]; });
}

function totals_(list) {
  var paid = list.filter(function (o) { return o.status === 'paid'; });
  var refunded = list.filter(function (o) { return o.status === 'refunded'; });
  var revenue = paid.reduce(function (s, o) { return s + o.amount; }, 0);
  return {
    orders: paid.length,
    revenue: Math.round(revenue * 100) / 100,
    averageOrder: paid.length ? Math.round(revenue / paid.length * 100) / 100 : 0,
    refunds: Math.round(refunded.reduce(function (s, o) { return s + o.amount; }, 0) * 100) / 100,
    cancelled: list.filter(function (o) { return o.status === 'cancelled'; }).length,
  };
}

function change_(now, before) {
  if (!before) return now ? null : 0; // null = "new", no base to compare with
  return Math.round((now - before) / before * 1000) / 10;
}

/**
 * Builds the report for the `days` days ending on `endDay` (inclusive) and compares it
 * with the same number of days just before. endDay defaults to the latest order date.
 */
function buildReportData(orders, options) {
  options = options || {};
  var days = options.days || 7;
  var end = options.endDay ? toDay_(options.endDay) : null;
  if (!end) {
    end = orders.reduce(function (m, o) { return !m || o.date > m ? o.date : m; }, null);
  }
  if (!end) throw new Error('No valid orders to report on');
  var start = new Date(end.getTime() - (days - 1) * DAY_MS);
  var prevEnd = new Date(start.getTime() - DAY_MS);
  var prevStart = new Date(prevEnd.getTime() - (days - 1) * DAY_MS);
  var inRange = function (a, b) { return function (o) { return o.date >= a && o.date <= b; }; };

  var current = orders.filter(inRange(start, end));
  var previous = orders.filter(inRange(prevStart, prevEnd));
  var now = totals_(current);
  var before = totals_(previous);
  var paid = current.filter(function (o) { return o.status === 'paid'; });

  var daily = [];
  for (var t = start.getTime(); t <= end.getTime(); t += DAY_MS) {
    var day = isoDay_(new Date(t));
    var dayOrders = paid.filter(function (o) { return isoDay_(o.date) === day; });
    daily.push({
      day: day,
      orders: dayOrders.length,
      revenue: Math.round(dayOrders.reduce(function (s, o) { return s + o.amount; }, 0) * 100) / 100,
    });
  }

  var byRevenue = function (a, b) { return b.revenue - a.revenue || (a.key < b.key ? -1 : 1); };
  var products = sumBy_(paid, function (o) { return o.product; }).sort(byRevenue);
  var managers = sumBy_(paid, function (o) { return o.manager; }).sort(byRevenue);
  managers.forEach(function (m) {
    m.share = now.revenue ? Math.round(m.revenue / now.revenue * 1000) / 10 : 0;
  });

  return {
    period: { start: isoDay_(start), end: isoDay_(end), days: days },
    previousPeriod: { start: isoDay_(prevStart), end: isoDay_(prevEnd) },
    totals: now,
    previousTotals: before,
    changes: {
      revenue: change_(now.revenue, before.revenue),
      orders: change_(now.orders, before.orders),
      averageOrder: change_(now.averageOrder, before.averageOrder),
    },
    daily: daily,
    topProducts: products.slice(0, options.topN || 5),
    managers: managers,
  };
}

function formatChange_(pct) {
  if (pct === null) return 'new';
  if (pct === 0) return '0%';
  return (pct > 0 ? '+' : '') + pct + '%';
}

function formatMoney_(n) {
  var s = n.toFixed(2).split('.');
  return '$' + s[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '.' + s[1];
}

/** Plain HTML for the email; inline styles only, since mail clients drop <style>. */
function buildEmailHtml(data, problemsCount, sheetUrl) {
  var t = data.totals;
  var c = data.changes;
  var td = 'style="padding:4px 12px 4px 0;border-bottom:1px solid #eee"';
  var rows = function (list, cells) {
    return list.map(function (x) { return '<tr>' + cells(x).map(function (v) { return '<td ' + td + '>' + v + '</td>'; }).join('') + '</tr>'; }).join('');
  };
  var html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#222">' +
    '<h2 style="margin:0 0 4px">Sales report ' + data.period.start + ' to ' + data.period.end + '</h2>' +
    '<p style="margin:0 0 16px;color:#666">Compared with ' + data.previousPeriod.start + ' to ' + data.previousPeriod.end + '</p>' +
    '<table style="border-collapse:collapse;margin-bottom:16px">' +
    rows([
      ['Revenue', formatMoney_(t.revenue), formatChange_(c.revenue)],
      ['Paid orders', String(t.orders), formatChange_(c.orders)],
      ['Average order', formatMoney_(t.averageOrder), formatChange_(c.averageOrder)],
      ['Refunds', formatMoney_(t.refunds), ''],
    ], function (r) { return ['<b>' + r[0] + '</b>', r[1], r[2]]; }) +
    '</table><h3 style="margin:0 0 4px">Top products</h3><table style="border-collapse:collapse;margin-bottom:16px">' +
    rows(data.topProducts, function (p) { return [p.key, p.quantity + ' pcs', formatMoney_(p.revenue)]; }) +
    '</table><h3 style="margin:0 0 4px">Managers</h3><table style="border-collapse:collapse;margin-bottom:16px">' +
    rows(data.managers, function (m) { return [m.key, m.orders + ' orders', formatMoney_(m.revenue), m.share + '%']; }) +
    '</table>';
  if (problemsCount) {
    html += '<p style="color:#b45309">' + problemsCount + ' row(s) in the Orders sheet were left out because of errors. See the Problems tab.</p>';
  }
  if (sheetUrl) html += '<p><a href="' + sheetUrl + '">Open the spreadsheet</a></p>';
  return html + '</div>';
}

if (typeof module !== 'undefined') {
  module.exports = { parseOrders: parseOrders, buildReportData: buildReportData, buildEmailHtml: buildEmailHtml, COLUMNS: COLUMNS };
}
