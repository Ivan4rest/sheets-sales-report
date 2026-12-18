// Generates sample/orders.csv: 6 weeks of orders with a few deliberately broken rows.
// Deterministic (seeded), so the tests can rely on it.
const fs = require('fs');
const path = require('path');

let seed = 42;
const rnd = () => ((seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648);
const pick = (a) => a[Math.floor(rnd() * a.length)];

const products = [['Desk lamp', 39], ['Office chair', 189], ['Monitor stand', 49], ['Keyboard', 79], ['USB-C hub', 35], ['Webcam', 65]];
const managers = ['Anna', 'Mark', 'Sofia'];
const customers = ['Brightline LLC', 'Northwind', 'Kettle & Co', 'Pine Studio', 'Orbit Labs', 'Maple Dental', 'Harbor Cafe', 'Atlas Print'];

const rows = [['Date', 'Order ID', 'Customer', 'Product', 'Quantity', 'Unit price', 'Manager', 'Status']];
let n = 1000;
const start = Date.UTC(2026, 10, 2); // 2 Nov 2026
for (let d = 0; d < 42; d++) {
  const day = new Date(start + d * 86400000).toISOString().slice(0, 10);
  const weekend = [0, 6].includes(new Date(day).getUTCDay());
  const count = Math.floor(rnd() * (weekend ? 3 : 7)) + (d >= 35 ? 2 : 1); // last week a bit busier
  for (let i = 0; i < count; i++) {
    const [product, price] = pick(products);
    const r = rnd();
    const status = r < 0.06 ? 'Refunded' : r < 0.1 ? 'Cancelled' : 'Paid';
    rows.push([day, 'ORD-' + n++, pick(customers), product, 1 + Math.floor(rnd() * 4), price, pick(managers), status]);
  }
}
// Broken rows a real sheet tends to have.
rows.push(['2026-12-12', 'ORD-1005', 'Northwind', 'Keyboard', 1, 79, 'Mark', 'Paid']); // duplicate ID
rows.push(['12/13/2026x', 'ORD-9001', 'Orbit Labs', 'Webcam', 2, 65, 'Anna', 'Paid']); // bad date
rows.push(['2026-12-13', 'ORD-9002', 'Pine Studio', 'Desk lamp', 'two', 39, 'Sofia', 'Paid']); // text quantity
rows.push(['2026-12-13', 'ORD-9003', 'Atlas Print', 'USB-C hub', 1, 35, 'Mark', 'Pending']); // unknown status

const csv = rows.map((r) => r.map((v) => (/[",]/.test(String(v)) ? '"' + String(v).replace(/"/g, '""') + '"' : v)).join(',')).join('\n') + '\n';
fs.writeFileSync(path.join(__dirname, '..', 'sample', 'orders.csv'), csv);
console.log(`sample/orders.csv: ${rows.length - 1} rows`);
