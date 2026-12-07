import * as XLSX from 'xlsx';
function defaultsForDescription(description) {
  const normalized = txt(description).replace(/\s+/g, ' ').trim().toUpperCase();

  if (/^PE SINGLE POLY \(30 CM X 28 CM X 5 CM\)$/.test(normalized)) {
    return { sampleNo: 'POLY004723', price: 0.33 };
  }
  if (/^PE GARMENT RATIO POLY \(L-48 X W-38\) CM$/.test(normalized)) {
    return { sampleNo: 'POLY004724', price: 0.42 };
  }
  if (/^PE CARTON MASTER BLISTER POLY \(L-30 X W-24 \+ G-5\+5\) INCH$/.test(normalized)) {
    return { sampleNo: 'POLY004725', price: 1.46 };
  }
  return { sampleNo: '', price: null };
}

/* ---------- PURE PARSING & CALCULATION HELPERS ---------- */
const txt = (v) => (v == null ? '' : String(v));
const num = (v) => (typeof v === 'number' ? v : null);

function sheetArr(wb, re) {
  const n = wb.SheetNames.filter((x) => re.test(x))[0];
  return n
    ? XLSX.utils.sheet_to_json(wb.Sheets[n], {
        header: 1,
        raw: true,
        defval: null,
      })
    : null;
}

function priceOf(s) {
  const p = txt(s).match(/\$\s*([\d.]+)\s*\/\s*dz/i);
  return p ? parseFloat(p[1]) : null;
}

function parseSingle(a) {
  let dept = '';
  let meas = '';
  let price = null;

  a.forEach((r, i) => {
    r.forEach((c, j) => {
      const s = txt(c);
      const m = s.match(/DEPT-\s*([^\n]+)/i);
      if (m && !dept) dept = m[1].trim();
      if (price == null) price = priceOf(s);
      if (/single poly measurement/i.test(s) && !meas) {
        meas = txt((a[i + 1] || [])[j])
          .replace(/\s+/g, ' ')
          .trim();
      }
    });
  });

  const blocks = [];
  for (let i = 0; i < a.length; i++) {
    if (txt(a[i][0]).trim().toLowerCase() !== 'style') continue;
    const sizes = [];
    for (let j = 2; j < a[i].length; j++) {
      const h = txt(a[i][j]).trim();
      if (/total/i.test(h)) break;
      if (/^(x{0,4}s|m|l|x{1,4}l)$/i.test(h)) {
        sizes.push({ c: j, n: h.toUpperCase() });
      }
    }
    const tot = {};
    const tr = {};
    let ial = '';
    let style = null;
    sizes.forEach((s) => {
      tot[s.n] = 0;
    });

    for (let r = i + 1; r < a.length; r++) {
      const row = a[r];
      if (txt(row[1]).trim().toLowerCase() === 'total') {
        sizes.forEach((s) => {
          const v = num(row[s.c]);
          if (v != null) tr[s.n] = v;
        });
        break;
      }
      if (txt(row[0]).trim().toLowerCase() === 'style') break;
      if (row[0] == null) continue;
      if (style == null) {
        style = row[0];
        ial = txt(row[1]);
      }
      sizes.forEach((s) => {
        tot[s.n] += Number(row[s.c]) || 0;
      });
    }
    if (style != null) {
      blocks.push({
        style,
        ial,
        sizes: sizes.map((s) => s.n),
        tot,
        tr,
      });
    }
  }

  return { dept, meas, price, blocks };
}

function parseTable(a) {
  let hi = -1;
  for (let i = 0; i < a.length; i++) {
    if (txt(a[i][0]).trim().toLowerCase() === 'buyer') {
      hi = i;
      break;
    }
  }
  if (hi < 0) return null;
  const h = a[hi].map((x) =>
    txt(x).replace(/\s+/g, ' ').trim().toLowerCase()
  );
  const data = [];
  for (let r = hi + 1; r < a.length; r++) {
    const w = a[r];
    if (txt(w[0]).trim().toLowerCase() === 'total') break;
    if (w[0] == null && w[3] == null) continue;
    data.push(w);
  }
  return { h, raw: a[hi], data };
}

function findCol(h, re) {
  for (let i = 0; i < h.length; i++) {
    if (re.test(h[i])) return i;
  }
  return -1;
}

function parseGroup(a, kind) {
  const T = parseTable(a);
  if (!T) return null;
  const h = T.h;
  const cS = findCol(h, /^style$/);
  const cP = findCol(h, /^po$/);
  const cIal = findCol(h, /^ial$/);
  const cDept = findCol(h, /^dept$/);
  const cPr = findCol(h, /^price$/);
  const cM = findCol(h, /^measurement$/);

  let cQ;
  let cA;
  let cB;
  if (kind === 'ratio') {
    cQ = findCol(h, /qtys/);
    cA = findCol(h, /^ratio?n?$/);
  } else {
    cQ = findCol(h, /blister/);
    cA = findCol(h, /gmt qty/);
    cB = findCol(h, /qty in a poly/);
  }

  let price = null;
  let desc = '';
  const g = {};
  const order = [];

  if (kind === 'blister') {
    const m = txt(T.raw[cQ]).match(
      /(\d+)\s*["â€]?\s*x\s*(\d+)[\s\S]*?G-?\s*([\d+]+)/i
    );
    desc = m
      ? `PE CARTON MASTER BLISTER POLY (L-${m[1]} X W-${m[2]} + G-${m[3]}) inch`
      : 'PE CARTON MASTER BLISTER POLY';
  }

  T.data.forEach((w) => {
    const pp = cPr >= 0 ? priceOf(w[cPr]) : null;
    if (price == null) price = pp;
    const ial = txt(w[cIal]);
    if (!ial.trim()) return;

    let d = '';
    if (kind === 'ratio') {
      const ms = txt(w[cM]).match(
        /L\s*-?\s*(\d+)\s*CM\s*X\s*W\s*-?\s*(\d+)/i
      );
      d = ms
        ? `PE GARMENT RATIO POLY (L-${ms[1]} X W-${ms[2]}) cm`
        : `PE GARMENT RATIO POLY (${txt(w[cM]).trim()})`;
    } else {
      d = desc;
    }

    const key = `${ial.trim()}|${d}`;
    let q = num(w[cQ]);
    if (q == null) {
      q =
        kind === 'ratio'
          ? Number(w[cA]) || 0
          : (Number(w[cA]) || 0) / (Number(w[cB]) || 1);
    }

    if (!g[key]) {
      g[key] = {
        ial,
        dept: txt(w[cDept]),
        desc: d,
        q: 0,
        price: null,
        st: [],
        po: [],
      };
      order.push(key);
    }

    const sv = cS >= 0 ? txt(w[cS]).match(/\d{4,}/) : null;
    if (sv && g[key].st.indexOf(sv[0]) < 0) g[key].st.push(sv[0]);

    const pv = cP >= 0 && w[cP] != null ? txt(w[cP]).trim() : '';
    if (pv && g[key].po.indexOf(pv) < 0) g[key].po.push(pv);

    if (g[key].price == null && pp != null) g[key].price = pp;
    g[key].q += q;
  });

  return {
    price,
    items: order.map((k) => g[k]),
  };
}

function incrementSampleNo(sn, offset) {
  const m = sn.match(/^(.*?)(\d+)$/);
  if (!m) return sn;
  let v = String(parseInt(m[2], 10) + offset);
  while (v.length < m[2].length) v = '0' + v;
  return m[1] + v;
}


export { defaultsForDescription, parseSingle, parseTable, parseGroup, sheetArr, findCol, priceOf, num, txt, incrementSampleNo };

