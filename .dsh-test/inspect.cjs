const XLSX = require('xlsx');
const p = process.argv[2];
const wb = XLSX.readFile(p);
console.log('SHEETS:', wb.SheetNames.map(n => JSON.stringify(n)).join(', '));
for (const name of wb.SheetNames) {
  const ws = wb.Sheets[name];
  const a = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });
  console.log('\n=== ' + name + ' (' + a.length + ' rows x ' + (ws['!ref'] || '?') + ')');
  const limit = Math.min(a.length, Number(process.argv[3] || 12));
  for (let i = 0; i < limit; i++) {
    const cells = a[i].map(c => (c == null ? '' : String(c).replace(/\s+/g, ' ').slice(0, 26)));
    console.log(String(i).padStart(3) + ' | ' + cells.join(' | '));
  }
}
