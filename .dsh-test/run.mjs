import * as XLSX from 'xlsx';
import * as H from './helpers.mjs';

const file = process.argv[2];
const wb = XLSX.readFile(file);

// --- mimic handleFile() from the tool ---
const D = {};
const s = H.sheetArr(wb, /single/i);
const r = H.sheetArr(wb, /ratio/i);
const b = H.sheetArr(wb, /blister/i);

console.log('sheetArr: single=%s ratio=%s blister=%s', !!s, !!r, !!b);

if (s) {
  const p = H.parseSingle(s);
  if (p.blocks.length) D.single = p;
  console.log('\nSINGLE parsed: dept=%j meas=%j price=%j blocks=%d',
    p.dept, p.meas, p.price, p.blocks.length);
  console.log('  single sheet colA/colB of style rows:',
    s.filter(row => /style/i.test(String(row[0] ?? '')) || /style/i.test(String(row[1] ?? ''))).length);
  if (!p.blocks.length) {
    console.log('  RAW row 5:', JSON.stringify(s[5]));
    console.log('  RAW row 6:', JSON.stringify(s[6]));
  }
  for (const blk of p.blocks.slice(0, 3)) {
    console.log('  block style=%j ial=%j sizes=%j tot=%j tr=%j',
      blk.style, blk.ial, blk.sizes, blk.tot, blk.tr);
  }
}
if (r) {
  const p2 = H.parseGroup(r, 'ratio');
  D.ratio = p2;
  console.log('\nRATIO items=%d price=%j', p2 ? p2.items.length : 0, p2 && p2.price);
  (p2?.items || []).slice(0, 4).forEach(it => console.log('  ', it.ial, '|', it.desc, '| q=', it.q, '| price=', it.price, '| po=', it.po.join(',')));
}
if (b) {
  const p3 = H.parseGroup(b, 'blister');
  D.blister = p3;
  console.log('\nBLISTER items=%d price=%j', p3 ? p3.items.length : 0, p3 && p3.price);
  (p3?.items || []).slice(0, 3).forEach(it => console.log('  ', it.ial, '|', it.desc, '| q=', it.q, '| price=', it.price));
}

// --- quantities: old behaviour vs new behaviour ---
const round = (x) => Math.round(Math.round(x * 1e6) / 1e6);
function totals(pct) {
  const out = { single: 0, ratio: 0, blister: 0, rows: { single: 0, ratio: 0, blister: 0 } };
  const exVal = pct;
  if (D.single) {
    const by = {};
    D.single.blocks.forEach(blk => {
      const k = blk.ial.trim();
      if (!by[k]) by[k] = { sizes: [], base: {}, raw: {}, tr: {} };
      const m = by[k];
      blk.sizes.forEach(z => {
        if (m.sizes.indexOf(z) < 0) m.sizes.push(z);
        const raw = blk.tot[z] || 0;
        m.raw[z] = (m.raw[z] || 0) + raw;
        m.base[z] = (m.base[z] || 0) + (blk.tr[z] != null ? blk.tr[z] : raw);
      });
    });
    Object.values(by).forEach(m => m.sizes.forEach(z => {
      out.single += round((m.base[z] || 0) * (1 + exVal / 100));
      out.rows.single++;
    }));
  }
  for (const k of ['ratio', 'blister']) {
    if (!D[k]) continue;
    D[k].items.forEach(it => {
      out[k] += round(it.q * (1 + exVal / 100));
      out.rows[k]++;
    });
  }
  return out;
}

for (const pct of [0, 5]) {
  const t = totals(pct);
  console.log('\n--- Extra % = %d ---', pct);
  console.log('  single : %d rows, %d pcs', t.rows.single, t.single);
  console.log('  ratio  : %d rows, %d pcs', t.rows.ratio, t.ratio);
  console.log('  blister: %d rows, %d pcs', t.rows.blister, t.blister);
  console.log('  TOTAL  : %d pcs', t.single + t.ratio + t.blister);
}
