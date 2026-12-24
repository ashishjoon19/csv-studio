const X = require('../src/xlsx.js'); const fs = require('fs');
const headers = ['ID', 'Name', 'Salary', 'Note', 'Big', 'Formula'];
const rows = [
  ['05255072', 'Prateek G', '5000', 'line1\nline2', '1234567890123456789', '=SUM(A1)'],
  ['26096512', 'Café ₹500', '-12.5', '', '01-02-2026', '+cmd|calc'],
  ['3', 'A & B <c> "q"', '(1,200)', 'x', '0.5', '@x'],
];
const parts = X.buildWorkbook([{ name: 'Report.csv', headers, rows }, { name: 'Report', headers: ['a'], rows: [['1']] }, { name: 'x/y:z*?', headers: ['a'], rows: [] }], {});
fs.writeFileSync(require('os').tmpdir() + '/test.xlsx', Buffer.concat(parts.map((p) => Buffer.from(p))));
console.log('written');
