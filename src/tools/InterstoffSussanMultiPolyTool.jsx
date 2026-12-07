import React, { useState, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Download,
  Wand2,
  CheckCircle2,
  AlertTriangle,
  SlidersHorizontal,
} from 'lucide-react';

/* ---------- CONSTANTS ---------- */
const H1 = [
  'CompanyName',
  'CustomerName',
  'Production',
  'BuyerName',
  'BrandName',
  'ProductCategoryName',
  'ProductSubCategoryName',
  'CustomerReferenceNo',
  'SampleName',
  'SampleNo',
  'KeyEntry1',
  'KeyEntry2',
  'KeyEntry3',
  'KeyEntry4',
  'KeyEntry5',
  'KeyEntry6',
  'KeyEntry7',
  'KeyEntry8',
  'KeyEntry9',
  'BreakDownQTY',
  'Base',
  'Price',
  'Price',
];

const H2 = [
  'CompanyName',
  'CustomerName',
  'BuyerName',
  'BrandName',
  'ProductCategoryName',
  'ProductSubCategoryName',
  'CustomerReferenceNo',
  'SampleName',
  'Length',
  'Height',
  'Width',
  'MesurmentUnit',
  'KeyEntryName1',
  'KeyEntryName2',
  'KeyEntryName3',
  'KeyEntryName4',
  'KeyEntryName5',
  'KeyEntryName6',
  'KeyEntryName7',
  'KeyEntryName8',
  'KeyEntryName9',
];

const TYPES = [
  { k: 'single', t: 'Single Poly', file: 'G-Single_Poly', ph: 'POLY004632' },
  { k: 'ratio', t: 'Ratio Poly', file: 'G-Ratio_Poly', ph: 'POLY004505' },
  { k: 'blister', t: 'Blister Poly', file: 'G-Blister_Poly', ph: 'POLY004506' },
];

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
      /(\d+)\s*["”]?\s*x\s*(\d+)[\s\S]*?G-?\s*([\d+]+)/i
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
    let extraEligibleQ = 0;
    if (q == null) {
      q =
        kind === 'ratio'
          ? Number(w[cA]) || 0
          : (Number(w[cA]) || 0) / (Number(w[cB]) || 1);
      extraEligibleQ = q;
    }

    if (!g[key]) {
      g[key] = {
        ial,
        dept: txt(w[cDept]),
        desc: d,
        q: 0,
        extraEligibleQ: 0,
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
    g[key].extraEligibleQ += extraEligibleQ;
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

/* ---------- COMPONENT ---------- */
export default function InterstoffSussanMultiPolyTool() {
  const [parsedData, setParsedData] = useState(null);
  const [groups, setGroups] = useState([]);
  const [fileName, setFileName] = useState('');
  const [statusMsg, setStatusMsg] = useState({ type: '', text: '' });
  const [isDragging, setIsDragging] = useState(false);

  // Configuration controls
  const [roundMode, setRoundMode] = useState('near');
  const [baseUnit, setBaseUnit] = useState('PC');
  const [extraPct, setExtraPct] = useState(0);
  const [joinSep, setJoinSep] = useState(', ');
  const [poColIdx, setPoColIdx] = useState(12);
  const [skipZeroSizes, setSkipZeroSizes] = useState(true);

  const fileInputRef = useRef(null);

  /* ---------- FILE INGESTION ---------- */
  const handleFile = async (file) => {
    if (!file) return;
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const D = {};

      const s = sheetArr(wb, /single/i);
      const r = sheetArr(wb, /ratio/i);
      const b = sheetArr(wb, /blister/i);

      if (s) {
        const p = parseSingle(s);
        if (p.blocks.length) D.single = p;
      }
      if (r) {
        const p2 = parseGroup(r, 'ratio');
        if (p2 && p2.items.length) D.ratio = p2;
      }
      if (b) {
        const p3 = parseGroup(b, 'blister');
        if (p3 && p3.items.length) D.blister = p3;
      }

      if (!Object.keys(D).length) {
        throw new Error(
          'No Single, Ratio or Blister data found in this file.'
        );
      }

      const nextGroups = [];
      if (D.single) {
        const defaults = defaultsForDescription(
          `PE Single Poly (${D.single.meas})`
        );
        nextGroups.push({
          id: 'single-0',
          k: 'single',
          label: D.single.meas,
          sn: defaults.sampleNo,
          pr: defaults.price ?? D.single.price ?? 0,
        });
      }

      ['ratio', 'blister'].forEach((k) => {
        if (!D[k]) return;
        const by = {};
        let n = 0;
        let prev = D[k].price || 0;
        D[k].items.forEach((item) => {
          if (!by[item.desc]) {
            const defaults = defaultsForDescription(item.desc);
            by[item.desc] = {
              id: `${k}-${n++}`,
              k,
              label: item.desc,
              sn: defaults.sampleNo,
              pr: defaults.price,
              items: [],
            };
            nextGroups.push(by[item.desc]);
          }
          by[item.desc].items.push(item);
          if (by[item.desc].pr == null && item.price != null) {
            by[item.desc].pr = item.price;
          }
        });
        nextGroups.forEach((g) => {
          if (g.k !== k) return;
          if (g.pr == null) g.pr = prev;
          prev = g.pr;
        });
      });

      const info = TYPES.map((T) => {
        const n = nextGroups.filter((g) => g.k === T.k).length;
        return n ? `${T.t}: ${n} measurement${n > 1 ? 's' : ''}` : '';
      })
        .filter(Boolean)
        .join(' · ');

      setParsedData(D);
      setGroups(nextGroups);
      setFileName(file.name);
      setStatusMsg({
        type: 'ok',
        text: `Loaded: ${file.name} — ${info}`,
      });
    } catch (err) {
      setParsedData(null);
      setGroups([]);
      setFileName('');
      setStatusMsg({
        type: 'warn',
        text: err.message || 'Could not read Excel file.',
      });
    }
  };

  /* ---------- COMPUTED ROWS PER MEASUREMENT GROUP ---------- */
  const computedGroups = useMemo(() => {
    if (!parsedData) return [];
    const exVal = parseFloat(extraPct) || 0;
    const bs = baseUnit || 'PC';
    const pc = Number(poColIdx);

    const rnd = (x) => {
      const clean = Math.round(x * 1e6) / 1e6;
      return roundMode === 'up' ? Math.ceil(clean) : Math.round(clean);
    };

    const makeRow = (sn, pr, o) => {
      const r = new Array(23).fill('');
      r[9] = sn;
      r[10] = o.style == null ? '' : o.style;
      if (o.po) r[pc] = o.po;
      r[14] = o.ial;
      r[15] = o.size || '';
      r[16] = o.dept;
      r[18] = o.desc;
      r[19] = o.qty;
      r[20] = bs;
      r[21] = pr;
      r[22] = '/DZ';
      return r;
    };

    return groups.map((g) => {
      const out = [];
      const d = parsedData[g.k];
      if (!d) return { ...g, rows: [], totalQty: 0 };

      if (g.k === 'single') {
        const by = {};
        const ord = [];
        d.blocks.forEach((b) => {
          const k = b.ial.trim();
          if (!by[k]) {
            by[k] = { ial: b.ial, styles: [], sizes: [], x: {}, raw: {} };
            ord.push(k);
          }
          const m = by[k];
          const st = String(b.style).trim();
          if (m.styles.indexOf(st) < 0) m.styles.push(st);
          b.sizes.forEach((z) => {
            if (m.sizes.indexOf(z) < 0) m.sizes.push(z);
            const raw = b.tot[z] || 0;
            m.raw[z] = (m.raw[z] || 0) + raw;
            m.x[z] =
              (m.x[z] || 0) +
              (b.tr[z] != null ? b.tr[z] : raw * (1 + exVal / 100));
          });
        });

        ord.forEach((k) => {
          const m = by[k];
          m.sizes.forEach((z) => {
            if (skipZeroSizes && !m.raw[z]) return;
            out.push(
              makeRow(g.sn, g.pr, {
                style: m.styles.join(joinSep),
                ial: m.ial,
                size: z,
                dept: d.dept,
                desc: `PE Single Poly (${d.meas})`,
                qty: rnd(m.x[z]),
              })
            );
          });
        });
      } else {
        g.items.forEach((item) => {
          out.push(
            makeRow(g.sn, g.pr, {
              style: item.st.join(joinSep),
              po: item.po.join(joinSep),
              ial: item.ial,
              dept: item.dept,
              desc: item.desc,
              qty: rnd(item.q + item.extraEligibleQ * (exVal / 100)),
            })
          );
        });
      }

      const totalQty = out.reduce((acc, r) => acc + (Number(r[19]) || 0), 0);
      return { ...g, rows: out, totalQty };
    });
  }, [
    parsedData,
    groups,
    roundMode,
    baseUnit,
    extraPct,
    joinSep,
    poColIdx,
    skipZeroSizes,
  ]);

  /* ---------- GROUP MUTATIONS ---------- */
  const updateGroupField = (id, field, val) => {
    setGroups((prev) =>
      prev.map((g) => (g.id === id ? { ...g, [field]: val } : g))
    );
  };

  const autoNumberSamples = (kind) => {
    const kindGroups = groups.filter((g) => g.k === kind);
    if (!kindGroups.length) return;
    const firstSn = kindGroups[0].sn.trim();
    if (!firstSn) return;

    let idx = 0;
    setGroups((prev) =>
      prev.map((g) => {
        if (g.k !== kind) return g;
        const nextSn = incrementSampleNo(firstSn, idx++);
        return { ...g, sn: nextSn };
      })
    );
  };

  /* ---------- XLSX EXPORT ---------- */
  const exportRowsToExcel = (rows, outName) => {
    if (!rows || !rows.length) return;

    const wb = XLSX.utils.book_new();
    const s1 = XLSX.utils.aoa_to_sheet([H1, new Array(23).fill('')].concat(rows));

    for (let c = 0; c < 23; c++) {
      s1[XLSX.utils.encode_cell({ r: 1, c })] = {
        t: 's',
        v: '',
        s: { fill: { patternType: 'solid', fgColor: { rgb: 'FFFF0000' } } },
      };
    }

    s1['!rows'] = [{}, { hpt: 19.5 }];
    s1['!cols'] = [
      31, 20, 38, 10, 14, 20, 23, 4, 9, 16, 10, 12, 7, 15, 22, 15, 14, 7, 55,
      9, 5, 7, 8,
    ].map((w) => ({ wch: w }));

    XLSX.utils.book_append_sheet(wb, s1, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([H2]), 'Sheet2');

    XLSX.writeFile(wb, `${outName}.xlsx`, { cellStyles: true });
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased pb-16">
      <div className="max-w-6xl mx-auto px-4 sm:px-6 pt-6 space-y-6">
        {/* HERO HEADER */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/interstorff"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-200 hover:text-white transition"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Interstoff Workspace
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center text-indigo-200">
                  <FileSpreadsheet className="w-5 h-5" />
                </div>
                <div>
                  <h1 className="text-xl sm:text-2xl font-bold tracking-tight">
                    Sussan Multi-Measurement Poly &rarr; G-Poly
                  </h1>
                  <p className="text-xs sm:text-sm text-slate-300">
                    Single, Ratio &amp; Blister Poly Converter &middot; Separate Sample No &amp; Price per Measurement
                  </p>
                </div>
              </div>
            </div>

            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-indigo-600 hover:bg-indigo-700 text-white shadow-sm transition cursor-pointer"
            >
              <Upload className="w-4 h-4" />
              {fileName ? 'Replace Booking (.xlsx)' : 'Upload Booking (.xlsx)'}
            </button>
          </div>
        </div>

        {/* DROPZONE */}
        <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls"
            className="hidden"
            onChange={(e) => {
              if (e.target.files?.[0]) handleFile(e.target.files[0]);
              e.target.value = '';
            }}
          />
          <div
            role="button"
            tabIndex={0}
            onClick={() => fileInputRef.current?.click()}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                fileInputRef.current?.click();
              }
            }}
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDragging(false);
              if (e.dataTransfer?.files?.[0]) handleFile(e.dataTransfer.files[0]);
            }}
            className={`rounded-2xl border-2 border-dashed p-8 text-center transition cursor-pointer ${
              isDragging
                ? 'border-indigo-500 bg-indigo-50/50'
                : 'border-slate-300 hover:border-indigo-500 hover:bg-slate-50/60'
            }`}
          >
            <div className="w-11 h-11 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center mx-auto mb-3">
              <Upload className="w-5 h-5" />
            </div>
            <p className="text-sm font-semibold text-slate-900">
              Click or drop the buyer <span className="font-mono">.xlsx</span> booking file here
            </p>
            <p className="text-xs text-slate-500 mt-1">
              Reads Single, Ratio, and Blister sheets locally in your browser — nothing is uploaded
            </p>
          </div>

          {statusMsg.text && (
            <div
              className={`mt-4 inline-flex items-center gap-2 text-xs sm:text-sm font-medium px-3.5 py-2 rounded-xl border ${
                statusMsg.type === 'ok'
                  ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                  : 'bg-amber-50 border-amber-200 text-amber-800'
              }`}
            >
              {statusMsg.type === 'ok' ? (
                <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
              ) : (
                <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />
              )}
              <span>{statusMsg.text}</span>
            </div>
          )}
        </section>

        {/* SETTINGS PANEL */}
        <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
          <div className="flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-slate-500">
            <SlidersHorizontal className="w-3.5 h-3.5 text-indigo-600" />
            Conversion &amp; Output Rules
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
            <label className="block text-xs font-medium text-slate-600">
              Rounding to whole pieces
              <select
                value={roundMode}
                onChange={(e) => setRoundMode(e.target.value)}
                className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs sm:text-sm text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              >
                <option value="up">Round up</option>
                <option value="near">Nearest</option>
              </select>
            </label>

            <label className="block text-xs font-medium text-slate-600">
              Base
              <input
                type="text"
                value={baseUnit}
                onChange={(e) => setBaseUnit(e.target.value)}
                className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs sm:text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>

            <label className="block text-xs font-medium text-slate-600">
              Extra % (if Total empty)
              <input
                type="number"
                step="0.5"
                value={extraPct}
                onChange={(e) =>
                  setExtraPct(e.target.value === '' ? '' : e.target.value)
                }
                onBlur={() => {
                  if (extraPct === '') setExtraPct(0);
                }}
                className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs sm:text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>

            <label className="block text-xs font-medium text-slate-600">
              Ratio/Blister join separator
              <input
                type="text"
                value={joinSep}
                onChange={(e) => setJoinSep(e.target.value)}
                className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs sm:text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>

            <label className="block text-xs font-medium text-slate-600">
              Ratio/Blister PO column
              <select
                value={poColIdx}
                onChange={(e) => setPoColIdx(Number(e.target.value))}
                className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs sm:text-sm text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              >
                <option value={11}>KeyEntry2 (L)</option>
                <option value={12}>KeyEntry3 (M)</option>
                <option value={13}>KeyEntry4 (N)</option>
                <option value={17}>KeyEntry8 (R)</option>
              </select>
            </label>
          </div>

          <label className="inline-flex items-center gap-2 text-xs sm:text-sm text-slate-700 cursor-pointer select-none pt-1">
            <input
              type="checkbox"
              checked={skipZeroSizes}
              onChange={(e) => setSkipZeroSizes(e.target.checked)}
              className="rounded accent-indigo-600"
            />
            <span>Single Poly: skip sizes with 0 quantity</span>
          </label>
        </section>

        {/* OUTPUT SECTIONS BY POLY TYPE */}
        {TYPES.map((T) => {
          const kindGroups = computedGroups.filter((g) => g.k === T.k);
          if (!kindGroups.length) return null;
          const isMulti = kindGroups.length > 1;

          return (
            <section
              key={T.k}
              className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-5"
            >
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200/80 pb-4">
                <div>
                  <h2 className="text-base sm:text-lg font-bold text-slate-900">
                    {T.t}
                    {isMulti && (
                      <span className="ml-2 text-xs font-semibold px-2.5 py-0.5 rounded-full bg-indigo-50 text-indigo-700 border border-indigo-200">
                        {kindGroups.length} measurements
                      </span>
                    )}
                  </h2>
                </div>

                {isMulti && (
                  <div className="flex flex-wrap items-center gap-2.5">
                    <button
                      type="button"
                      onClick={() => autoNumberSamples(T.k)}
                      className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-white border border-indigo-200 text-indigo-700 hover:bg-indigo-50 transition cursor-pointer"
                    >
                      <Wand2 className="w-3.5 h-3.5" />
                      Auto-number Sample No from the first
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        const allRows = kindGroups.flatMap((g) => g.rows);
                        exportRowsToExcel(allRows, `${T.file}-all`);
                      }}
                      className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white shadow-2xs transition cursor-pointer"
                    >
                      <Download className="w-3.5 h-3.5" />
                      Download all {kindGroups.length} in one file
                    </button>
                  </div>
                )}
              </div>

              <div className="divide-y divide-slate-200/80 space-y-6">
                {kindGroups.map((g, ix) => {
                  const isSingle = g.k === 'single';
                  return (
                    <div
                      key={g.id}
                      className={ix > 0 ? 'pt-6 space-y-4' : 'space-y-4'}
                    >
                      <div className="flex flex-wrap items-center justify-between gap-3">
                        <h3 className="text-sm font-bold text-slate-900">
                          {isMulti ? `${ix + 1}. ` : ''}
                          {g.label}
                        </h3>

                        <button
                          type="button"
                          onClick={() =>
                            exportRowsToExcel(
                              g.rows,
                              `${T.file}${g.sn ? `-${g.sn}` : ''}`
                            )
                          }
                          className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-2xs transition cursor-pointer"
                        >
                          <Download className="w-3.5 h-3.5" />
                          Download this one
                        </button>
                      </div>

                      <div className="grid grid-cols-1 sm:grid-cols-2 gap-4">
                        <label className="block text-xs font-medium text-slate-600">
                          Sample No
                          <input
                            type="text"
                            value={g.sn}
                            placeholder={T.ph}
                            onChange={(e) =>
                              updateGroupField(
                                g.id,
                                'sn',
                                e.target.value.trim()
                              )
                            }
                            className={`mt-1.5 w-full rounded-xl border px-3 py-2 text-xs sm:text-sm font-mono focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                              g.sn
                                ? 'bg-slate-50 border-slate-200 text-slate-900'
                                : 'bg-amber-50/70 border-amber-300 text-slate-900'
                            }`}
                          />
                        </label>

                        <label className="block text-xs font-medium text-slate-600">
                          Price / dz
                          <input
                            type="number"
                            step="0.01"
                            value={g.pr}
                            onChange={(e) =>
                              updateGroupField(
                                g.id,
                                'pr',
                                parseFloat(e.target.value) || 0
                              )
                            }
                            className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs sm:text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </label>
                      </div>

                      <div className="flex flex-wrap items-center gap-2 text-xs">
                        <span className="font-semibold text-emerald-700">
                          {g.rows.length} rows, {g.totalQty.toLocaleString()} pcs.
                        </span>
                        {!g.sn && (
                          <span className="font-semibold text-amber-700 bg-amber-50 border border-amber-200 px-2 py-0.5 rounded-full">
                            Sample No is empty
                          </span>
                        )}
                      </div>

                      <div className="overflow-x-auto max-h-80 rounded-xl border border-slate-200/80">
                        <table className="w-full border-collapse text-left text-xs">
                          <thead>
                            <tr className="sticky top-0 z-10 bg-slate-50/95 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                              <th className="py-2.5 px-3">Style</th>
                              <th className="py-2.5 px-3">
                                {isSingle ? 'Size' : 'PO'}
                              </th>
                              <th className="py-2.5 px-3">IAL</th>
                              <th className="py-2.5 px-3">Dept</th>
                              <th className="py-2.5 px-3">Description</th>
                              <th className="py-2.5 px-3 text-right">Qty</th>
                              <th className="py-2.5 px-3 text-right">Price</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {g.rows.map((r, rIdx) => (
                              <tr
                                key={rIdx}
                                className="hover:bg-slate-50/70 transition-colors"
                              >
                                <td className="py-2 px-3 font-mono text-slate-800 whitespace-nowrap">
                                  {r[10]}
                                </td>
                                <td className="py-2 px-3 font-mono text-slate-800 whitespace-nowrap">
                                  {isSingle ? r[15] : r[Number(poColIdx)]}
                                </td>
                                <td className="py-2 px-3 font-mono text-slate-800 whitespace-nowrap">
                                  {String(r[14] || '').trim()}
                                </td>
                                <td className="py-2 px-3 text-slate-700 whitespace-nowrap">
                                  {r[16]}
                                </td>
                                <td className="py-2 px-3 text-slate-700 whitespace-nowrap">
                                  {r[18]}
                                </td>
                                <td className="py-2 px-3 font-mono font-semibold text-right text-slate-900 whitespace-nowrap">
                                  {r[19]}
                                </td>
                                <td className="py-2 px-3 font-mono text-right text-slate-700 whitespace-nowrap">
                                  {r[21]}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  );
                })}
              </div>
            </section>
          );
        })}
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/interstoff-sussan-multi-poly'],
};