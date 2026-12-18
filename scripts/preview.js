// Runs the script on sample/orders.csv in the fake spreadsheet and saves what it produced:
// docs/email-preview.html (the email body) and the Report tab as text.
const fs = require('fs');
const path = require('path');
const { makeEnvironment, loadCsv } = require('../test/fake-google');

const env = makeEnvironment(loadCsv(path.join(__dirname, '..', 'sample', 'orders.csv')), [
  ['Setting', 'Value', 'Notes'], ['Report email', 'owner@example.com', ''], ['Period, days', 7, ''], ['Report end date', '', ''], ['Send hour', 8, ''],
]);
env.context.buildAndSendReport();
const mail = env.sent[0];
fs.writeFileSync(path.join(__dirname, '..', 'docs', 'email-preview.html'),
  `<!DOCTYPE html><meta charset="utf-8"><title>${mail.subject}</title><body style="margin:24px">` +
  `<p style="font:13px Arial;color:#666">To: ${mail.to}<br>Subject: <b>${mail.subject}</b></p><hr>${mail.htmlBody}</body>`);
const r = env.sheets.Report;
const lines = [];
for (let row = 1; row <= r.data.length; row++) {
  const cells = (r.data[row - 1] || []).map((v) => (v === undefined ? '' : String(v)));
  if (cells.some(Boolean)) lines.push(String(row).padStart(2) + ' | ' + cells.join(' | '));
}
console.log(mail.subject + '\n\n' + lines.join('\n'));
