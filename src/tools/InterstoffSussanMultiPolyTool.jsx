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
  Hash,
  Copy,
  Check,
  Search,
  Layers,
} from 'lucide-react';

/* ============================================================================
   EDITABLE MEASUREMENT -> SAMPLE NO & PRICE MAPPING OBJECT
   Parser detects measurements dynamically from any buyer file, then looks up
   matching dimensions here to auto-fill Sample No, Price, and Description.
   ============================================================================ */
export const MEASUREMENT_PRESETS = [
  {
    type: 'single',
    measurement: '30 CM X 28 CM X 5 CM',
    description: 'PE SINGLE POLY (30 CM X 28 CM X 5 CM)',
    sampleNo: 'POLY004723',
    price: 0.33,
  },
  {
    type: 'ratio',
    measurement: 'L-48 X W-38 CM',
    description: 'PE GARMENT RATIO POLY (L-48 X W-38) CM',
    sampleNo: 'POLY004724',
    price: 0.42,
  },
  {
    type: 'blister',
    measurement: 'L-30 X W-24 + G-5+5 INCH',
    description: 'PE CARTON MASTER BLISTER POLY (L-30 X W-24 + G-5+5) INCH',
    sampleNo: 'POLY004725',
    price: 1.46,
  },
];

/* ---------- EXCEL TEMPLATE HEADERS ---------- */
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
  'KeyEntry4', // Col N -> Auto TPO
  'KeyEntry5', // Col O -> IAL No.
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
  { k: 'single', t: 'Single Poly', slug: 'Single_Poly', ph: 'POLY004723' },
  { k: 'ratio', t: 'Ratio Poly', slug: 'Ratio_Poly', ph: 'POLY004724' },
  { k: 'blister', t: 'Blister Poly', slug: 'Blister_Poly', ph: 'POLY004725' },
];

/* ---------- PURE HELPERS & FULLY DYNAMIC PARSERS ---------- */
const txt = (v) => (v == null ? '' : String(v));
const cleanToken = (v) => txt(v).replace(/[\s\u00A0\u200B]+/g, '').trim();
const dimSignature = (s) => (txt(s).match(/\d+(?:\.\d+)?/g) || []).join('x');

function findPresetByMeasurement(detectedMeas, kind) {
  const sig = dimSignature(detectedMeas);
  if (!sig) return null;

  const byTypeAndDim = MEASUREMENT_PRESETS.find(
    (p) =>
      (!kind || p.type === kind) &&
      dimSignature(p.measurement || p.description) === sig
  );
  if (byTypeAndDim) return byTypeAndDim;

  return (
    MEASUREMENT_PRESETS.find(
      (p) => dimSignature(p.measurement || p.description) === sig
    ) || null
  );
}

/**
 * Dynamically extracts measurement dimensions from any header cell, banner cell, or row cell.
 */
function extractMeasurementFromText(raw) {
  const s = txt(raw).replace(/\r?\n/g, ' ').replace(/\s+/g, ' ').trim();
  if (!s) return '';

  // 1. Blister / Gusset style: 30" x 24" G-5+5" or L-30 X W-24 + G-5+5 INCH
  const mGusset = s.match(
    /(?:L\s*-?\s*)?(\d+(?:\.\d+)?)\s*(CM|INCH|IN|MM|["”])?\s*[X×*]\s*(?:W\s*-?\s*)?(\d+(?:\.\d+)?)\s*(CM|INCH|IN|MM|["”])?\s*(?:\+?\s*G\s*-?\s*|\+\s*)([\d.+]+)\s*(CM|INCH|IN|MM|["”])?/i
  );
  if (mGusset) {
    const rawUnit = (
      mGusset[2] ||
      mGusset[4] ||
      mGusset[6] ||
      (/cm/i.test(s) ? 'CM' : 'INCH')
    ).toUpperCase();
    const unit =
      rawUnit === '"' || rawUnit === '”' || rawUnit === 'IN' ? 'INCH' : rawUnit;
    return `L-${mGusset[1]} X W-${mGusset[3]} + G-${mGusset[5]} ${unit}`;
  }

  // 2. 3D measurement: 30 CM X 28 CM X 5 CM
  const m3d = s.match(
    /(\d+(?:\.\d+)?)\s*(CM|INCH|IN|MM|["”])?\s*[X×*]\s*(\d+(?:\.\d+)?)\s*(CM|INCH|IN|MM|["”])?\s*[X×*]\s*(\d+(?:\.\d+)?)\s*(CM|INCH|IN|MM|["”])?/i
  );
  if (m3d) {
    const rawUnit = (m3d[2] || m3d[4] || m3d[6] || 'CM').toUpperCase();
    const unit =
      rawUnit === '"' || rawUnit === '”' || rawUnit === 'IN' ? 'INCH' : rawUnit;
    return `${m3d[1]} ${unit} X ${m3d[3]} ${unit} X ${m3d[5]} ${unit}`;
  }

  // 3. 2D measurement: 48 CM X 38 CM or L-48 X W-38 CM or 30" x 24"
  const m2d = s.match(
    /(?:L\s*-?\s*)?(\d+(?:\.\d+)?)\s*(CM|INCH|IN|MM|["”])?\s*[X×*]\s*(?:W\s*-?\s*)?(\d+(?:\.\d+)?)\s*(CM|INCH|IN|MM|["”])?/i
  );
  if (m2d) {
    const rawUnit = (m2d[2] || m2d[4] || 'CM').toUpperCase();
    const unit =
      rawUnit === '"' || rawUnit === '”' || rawUnit === 'IN' ? 'INCH' : rawUnit;
    return `L-${m2d[1]} X W-${m2d[3]} ${unit}`;
  }

  return '';
}

function buildDynamicDescription(kind, rawMeas) {
  const extracted = extractMeasurementFromText(rawMeas);
  const fallback = txt(rawMeas)
    .replace(/\r?\n/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const label = extracted || fallback;

  if (!label) {
    if (kind === 'single') return 'PE SINGLE POLY';
    if (kind === 'ratio') return 'PE GARMENT RATIO POLY';
    return 'PE CARTON MASTER BLISTER POLY';
  }

  if (kind === 'single') {
    return `PE SINGLE POLY (${label.toUpperCase()})`;
  }
  if (kind === 'ratio') {
    const m = label.match(/^(L-[\d.]+\s*X\s*W-[\d.]+)\s+(CM|INCH|MM)$/i);
    return m
      ? `PE GARMENT RATIO POLY (${m[1].toUpperCase()}) ${m[2].toUpperCase()}`
      : `PE GARMENT RATIO POLY (${label.toUpperCase()})`;
  }
  const mb = label.match(
    /^(L-[\d.]+\s*X\s*W-[\d.]+(?:\s*\+\s*G-[\d.+]+)?)\s+(CM|INCH|MM)$/i
  );
  return mb
    ? `PE CARTON MASTER BLISTER POLY (${mb[1].toUpperCase()}) ${mb[2].toUpperCase()}`
    : `PE CARTON MASTER BLISTER POLY (${label.toUpperCase()})`;
}

function priceOf(s) {
  const p = txt(s).match(/\$\s*([\d.]+)\s*\/\s*dz/i);
  return p ? parseFloat(p[1]) : null;
}

/**
 * Evaluates SheetJS cells including formulas (=ROUNDUP, =SUM, cell refs, arithmetic)
 */
function sheetToEvaluatedGrid(ws) {
  if (!ws || !ws['!ref']) return [];
  const range = XLSX.utils.decode_range(ws['!ref']);
  const grid = Array.from({ length: range.e.r + 1 }, () =>
    Array(range.e.c + 1).fill(null)
  );

  const cellVal = (r, c, depth = 0) => {
    if (depth > 10 || r < 0 || c < 0 || r > range.e.r || c > range.e.c) {
      return null;
    }
    const addr = XLSX.utils.encode_cell({ r, c });
    const cell = ws[addr];
    if (!cell) return null;
    if (typeof cell.v === 'number' || typeof cell.v === 'string') return cell.v;

    if (cell.f) {
      const f = cell.f.replace(/\$/g, '').trim();

      // SUM(A1:B2)
      const mSum = f.match(/^SUM\(\s*([A-Z]+\d+)\s*:\s*([A-Z]+\d+)\s*\)$/i);
      if (mSum) {
        const start = XLSX.utils.decode_cell(mSum[1].toUpperCase());
        const end = XLSX.utils.decode_cell(mSum[2].toUpperCase());
        let total = 0;
        for (let rr = start.r; rr <= end.r; rr++) {
          for (let cc = start.c; cc <= end.c; cc++) {
            const v = Number(cellVal(rr, cc, depth + 1));
            if (Number.isFinite(v)) total += v;
          }
        }
        return total;
      }

      // ROUNDUP(expr, digits)
      const mRound = f.match(
        /^ROUNDUP\(\s*([A-Z]+\d+)\s*(?:([*/+-])\s*([A-Z]+\d+|\d+(?:\.\d+)?))?\s*,\s*(\d+)\s*\)$/i
      );
      if (mRound) {
        const ref1 = XLSX.utils.decode_cell(mRound[1].toUpperCase());
        const base = Number(cellVal(ref1.r, ref1.c, depth + 1));
        if (!Number.isFinite(base)) return cell.w ?? null;

        let val = base;
        if (mRound[2] && mRound[3]) {
          const op = mRound[2];
          const rhsRaw = mRound[3].toUpperCase();
          const rhs = /^[A-Z]+\d+$/.test(rhsRaw)
            ? Number(
                cellVal(
                  XLSX.utils.decode_cell(rhsRaw).r,
                  XLSX.utils.decode_cell(rhsRaw).c,
                  depth + 1
                )
              )
            : Number(rhsRaw);
          if (!Number.isFinite(rhs) || (op === '/' && rhs === 0)) {
            return cell.w ?? null;
          }
          if (op === '*') val = base * rhs;
          else if (op === '/') val = base / rhs;
          else if (op === '+') val = base + rhs;
          else if (op === '-') val = base - rhs;
        }
        const digits = parseInt(mRound[4], 10) || 0;
        const factor = Math.pow(10, digits);
        return Math.ceil((Math.round(val * 1e9) / 1e9) * factor) / factor;
      }

      // Direct cell reference =C7
      if (/^[A-Z]+\d+$/i.test(f)) {
        const ref = XLSX.utils.decode_cell(f.toUpperCase());
        return cellVal(ref.r, ref.c, depth + 1);
      }
    }

    return cell.v ?? cell.w ?? null;
  };

  for (let r = 0; r <= range.e.r; r++) {
    for (let c = 0; c <= range.e.c; c++) {
      grid[r][c] = cellVal(r, c);
    }
  }
  return grid;
}

function sheetArr(wb, re) {
  const n = wb.SheetNames.find((x) => re.test(x.trim()));
  return n ? sheetToEvaluatedGrid(wb.Sheets[n]) : null;
}

/**
 * Checks whether a header token represents a garment size (3XS, 2XS, XXS, XS, S, M, L, XL, XXL, 2XL, 3XL, 4XL, 5XL, OS, FREE, 8, 10Y, etc.)
 */
function isGarmentSizeHeader(rawHeader) {
  const h = cleanToken(rawHeader).toUpperCase();
  if (!h) return false;
  if (/^(TOTAL|QTY|STYLE|IAL|SIZE|PANTONE|COLOR|COLOUR|REMARKS|MEASUREMENT)/i.test(h)) {
    return false;
  }
  return /^(?:\d*X{0,5}S|M|\d*X{0,5}L|OS|ONE\s*SIZE|FREE|\d{1,2}Y?)$/.test(h);
}

/**
 * Dynamically parses ALL Style + IAL rows and ALL size columns (3XS..XXL)
 * Reads quantities from the "Total (+3%)" row directly below each IAL row (e.g. 108, 135, 242, 482...)
 * with fallback to the IAL row itself if no "Total" sub-row exists.
 */
function parseSingle(a) {
  let dept = '';
  let defaultMeas = '';
  let price = null;

  a.forEach((r, i) => {
    r.forEach((c, j) => {
      const s = txt(c);
      const m = s.match(/DEPT-\s*([^\n]+)/i);
      if (m && !dept) dept = m[1].trim();
      if (price == null) price = priceOf(s);
      if (/measurement/i.test(s) && !defaultMeas) {
        const below = txt((a[i + 1] || [])[j]).replace(/\s+/g, ' ').trim();
        const inline = s.replace(/.*measurement\s*[:\-]?\s*/i, '').trim();
        defaultMeas = below || inline;
      }
    });
  });

  if (!defaultMeas) {
    for (let i = 0; i < Math.min(8, a.length); i++) {
      for (let j = 0; j < (a[i] || []).length; j++) {
        const found = extractMeasurementFromText(a[i][j]);
        if (found) {
          defaultMeas = found;
          break;
        }
      }
      if (defaultMeas) break;
    }
  }

  const blocks = [];
  let sizes = [];
  let measCol = -1;
  let lastStyle = '';

  const numAt = (row, col) => {
    if (!row) return 0;
    const rawVal = row[col];
    return typeof rawVal === 'number'
      ? rawVal
      : parseFloat(txt(rawVal).replace(/,/g, '')) || 0;
  };

  for (let i = 0; i < a.length; i++) {
    const row = a[i];
    const col0 = txt(row[0]).trim();
    const col1 = txt(row[1]).trim();
    const col0Low = col0.toLowerCase();
    const col1Low = col1.toLowerCase();

    if (col0Low === 'style') {
      sizes = [];
      measCol = -1;
      lastStyle = '';
      for (let j = 2; j < row.length; j++) {
        const rawCell = txt(row[j]).trim();
        if (/total/i.test(rawCell)) break;
        if (/measurement/i.test(rawCell)) {
          measCol = j;
          continue;
        }
        if (isGarmentSizeHeader(rawCell)) {
          sizes.push({ c: j, n: cleanToken(rawCell).toUpperCase() });
        }
      }
      continue;
    }

    if (!sizes.length) continue;

    if (
      col0Low.startsWith('grand total') ||
      col1Low.startsWith('grand total') ||
      (!col0 && col1Low.startsWith('total'))
    ) {
      continue;
    }

    if (col1 && !/^(size|pantone|total)/i.test(col1Low)) {
      if (col0) lastStyle = col0;
      const rowMeas =
        measCol >= 0 && txt(row[measCol]).trim()
          ? txt(row[measCol]).replace(/\s+/g, ' ').trim()
          : defaultMeas;

      // Check the row immediately below for "Total (+3%)" (e.g., 108, 135, 242, 482...)
      const nextRow = a[i + 1];
      const nextCol0Low = txt(nextRow?.[0]).trim().toLowerCase();
      const nextCol1Low = txt(nextRow?.[1]).trim().toLowerCase();
      const hasTotalSubRow =
        nextRow && !nextCol0Low && /^total/i.test(nextCol1Low);
      const qtySourceRow = hasTotalSubRow ? nextRow : row;

      const tot = {};
      sizes.forEach((s) => {
        tot[s.n] = numAt(qtySourceRow, s.c);
      });

      blocks.push({
        style: lastStyle,
        ial: col1,
        meas: rowMeas,
        sizes: sizes.map((s) => s.n),
        tot,
      });

      if (hasTotalSubRow) i++; // Advance past the consumed Total (+3%) row
    }
  }

  return { dept, meas: defaultMeas, price, blocks };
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
    if (txt(w[0]).trim().toLowerCase().startsWith('total')) break;
    if (w[0] == null && w[3] == null) continue;
    data.push(w);
  }
  return { hi, h, raw: a[hi], data };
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
  const cM = findCol(h, /measurement|size|dimension/);

  let cQ;
  let cA;
  let cB;
  if (kind === 'ratio') {
    cQ = findCol(h, /qtys|ratio poly|\d+\s*(?:cm|inch|in|mm)?\s*[x×*]\s*\d+/);
    cA = findCol(h, /^ratio?n?$/);
  } else {
    cQ = findCol(h, /blister|\d+\s*["”]?\s*[x×*]\s*\d+/);
    cA = findCol(h, /gmt qty/);
    cB = findCol(h, /qty in a poly/);
  }

  let headerDetectedMeas = '';
  if (cQ >= 0) {
    headerDetectedMeas = extractMeasurementFromText(T.raw[cQ]);
  }
  if (!headerDetectedMeas) {
    for (let c = 0; c < T.raw.length; c++) {
      const found = extractMeasurementFromText(T.raw[c]);
      if (found) {
        headerDetectedMeas = found;
        break;
      }
    }
  }
  if (!headerDetectedMeas) {
    for (let r = 0; r < T.hi; r++) {
      for (let c = 0; c < (a[r] || []).length; c++) {
        const found = extractMeasurementFromText(a[r][c]);
        if (found) {
          headerDetectedMeas = found;
          break;
        }
      }
      if (headerDetectedMeas) break;
    }
  }

  let price = null;
  let fallbackDept = '';
  const g = {};
  const order = [];

  T.data.forEach((w) => {
    const pp = cPr >= 0 ? priceOf(w[cPr]) : null;
    if (price == null) price = pp;
    const ial = txt(w[cIal]).trim();
    if (!ial) return;

    const rawDept = cDept >= 0 ? txt(w[cDept]).trim() : '';
    const cleanDept = /^total/i.test(rawDept) ? '' : rawDept;
    if (cleanDept && !fallbackDept) fallbackDept = cleanDept;
    const rowDept = cleanDept || fallbackDept;

    const rowCellMeas = cM >= 0 ? txt(w[cM]).replace(/\s+/g, ' ').trim() : '';
    const parsedRowMeas = extractMeasurementFromText(rowCellMeas) || rowCellMeas;
    const effectiveMeas = parsedRowMeas || headerDetectedMeas;
    const preset = findPresetByMeasurement(effectiveMeas, kind);
    const desc =
      preset?.description || buildDynamicDescription(kind, effectiveMeas);

    const key = `${ial}|${desc}`;
    let q = cQ >= 0 && typeof w[cQ] === 'number' ? w[cQ] : null;
    if (q == null) {
      if (kind === 'ratio') {
        q = Math.ceil((Number(w[cA]) || 0) * 1.03);
      } else {
        const gmt = Number(w[cA]) || 0;
        const perPoly = Number(w[cB]) || 1;
        q = Math.ceil(gmt / perPoly);
      }
    }

    if (!g[key]) {
      g[key] = {
        ial,
        dept: rowDept,
        meas: effectiveMeas,
        desc,
        q: 0,
        price: preset?.price ?? null,
        st: [],
        po: [],
      };
      order.push(key);
    }

    const sv = cS >= 0 ? txt(w[cS]).trim() : '';
    if (sv && g[key].st.indexOf(sv) < 0) g[key].st.push(sv);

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

/* ---------- COMPONENT ---------- */
export default function InterstoffSussanMultiPolyTool() {
  const [parsedData, setParsedData] = useState(null);
  const [groups, setGroups] = useState([]);
  const [ialEdits, setIalEdits] = useState({}); // { [ial]: { tpo, styles, dept } }
  const [fileName, setFileName] = useState('');
  const [statusMsg, setStatusMsg] = useState({ type: '', text: '' });
  const [isDragging, setIsDragging] = useState(false);

  // Top Global File Name Prefix
  const [filePrefix, setFilePrefix] = useState('G-');

  // IAL Summary Filter & Copy State
  const [ialSearch, setIalSearch] = useState('');
  const [copiedIals, setCopiedIals] = useState(false);

  // Output Parameters
  const [roundMode, setRoundMode] = useState('up');
  const [baseUnit, setBaseUnit] = useState('PC');
  const [extraPct, setExtraPct] = useState(0);
  const [joinSep, setJoinSep] = useState(', ');
  const [poColIdx, setPoColIdx] = useState(12);
  const [skipZeroSizes, setSkipZeroSizes] = useState(true);

  // Optional Column Inclusion Toggles (Default Unchecked)
  const [includeStyleNo, setIncludeStyleNo] = useState(false);
  const [includePoNo, setIncludePoNo] = useState(false);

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
        const byMeas = {};
        let n = 0;
        D.single.blocks.forEach((blk) => {
          const rawMeas = blk.meas || D.single.meas || '';
          const normMeas =
            extractMeasurementFromText(rawMeas) || rawMeas || 'Auto-detected';
          if (!byMeas[normMeas]) {
            const preset = findPresetByMeasurement(normMeas, 'single');
            byMeas[normMeas] = {
              id: `single-${n++}`,
              k: 'single',
              label: normMeas,
              desc:
                preset?.description ||
                buildDynamicDescription('single', normMeas),
              sn: preset?.sampleNo || '',
              pr: preset?.price ?? D.single.price ?? 0,
              blocks: [],
            };
            nextGroups.push(byMeas[normMeas]);
          }
          byMeas[normMeas].blocks.push(blk);
        });
      }

      ['ratio', 'blister'].forEach((k) => {
        if (!D[k]) return;
        const by = {};
        let n = 0;
        let prev = D[k].price ?? null;
        D[k].items.forEach((item) => {
          if (!by[item.desc]) {
            const preset = findPresetByMeasurement(
              item.meas || item.desc,
              k
            );
            by[item.desc] = {
              id: `${k}-${n++}`,
              k,
              label: item.meas || 'Auto-detected',
              desc: preset?.description || item.desc,
              sn: preset?.sampleNo || '',
              pr: preset?.price ?? item.price ?? null,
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
          if (g.pr == null) g.pr = prev ?? 0;
          prev = g.pr;
        });
      });

      const initialIals = {};
      const ensureIal = (ial, style, dept) => {
        const clean = txt(ial).trim();
        if (!clean) return;
        if (!initialIals[clean]) {
          initialIals[clean] = {
            ial: clean,
            tpo: '',
            styles: style ? [style] : [],
            dept: dept || '',
          };
        } else {
          if (style && !initialIals[clean].styles.includes(style)) {
            initialIals[clean].styles.push(style);
          }
          if (!initialIals[clean].dept && dept) {
            initialIals[clean].dept = dept;
          }
        }
      };

      if (D.single) {
        D.single.blocks.forEach((blk) =>
          ensureIal(blk.ial, blk.style, D.single.dept)
        );
      }
      ['ratio', 'blister'].forEach((k) => {
        if (!D[k]) return;
        D[k].items.forEach((item) => {
          item.st.forEach((st) => ensureIal(item.ial, st, item.dept));
          if (!item.st.length) ensureIal(item.ial, '', item.dept);
        });
      });

      const formattedIalEdits = {};
      Object.values(initialIals).forEach((entry) => {
        formattedIalEdits[entry.ial] = {
          tpo: '',
          styles: entry.styles.join(joinSep),
          dept: entry.dept,
        };
      });

      const detectedSizesInfo = D.single?.blocks?.[0]?.sizes?.length
        ? ` · Sizes: ${D.single.blocks[0].sizes.join(', ')}`
        : '';
      const uniqueIalCount = Object.keys(formattedIalEdits).length;
      const info = TYPES.map((T) => {
        const n = nextGroups.filter((g) => g.k === T.k).length;
        return n ? `${T.t}: ${n} measurement${n > 1 ? 's' : ''}` : '';
      })
        .filter(Boolean)
        .join(' · ');

      setParsedData(D);
      setGroups(nextGroups);
      setIalEdits(formattedIalEdits);
      setFileName(file.name);
      setStatusMsg({
        type: 'ok',
        text: `Loaded: ${file.name} — ${uniqueIalCount} Unique IALs · ${info}${detectedSizesInfo}`,
      });
    } catch (err) {
      setParsedData(null);
      setGroups([]);
      setIalEdits({});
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
      const ialClean = txt(o.ial).trim();
      const edit = ialEdits[ialClean] || {};
      const finalStyle = includeStyleNo
        ? edit.styles !== undefined
          ? edit.styles
          : o.style == null
            ? ''
            : o.style
        : '';
      const finalPo = includePoNo && o.po ? o.po : '';
      const finalDept = edit.dept !== undefined ? edit.dept : o.dept || '';
      const autoTpo = edit.tpo || '';

      const r = new Array(23).fill('');
      r[9] = sn || '';
      r[10] = finalStyle; // Col K: KeyEntry1 (Style No — blank when unchecked)
      if (finalPo) r[pc] = finalPo; // Col L/M/R: PO No. — blank when unchecked
      r[13] = autoTpo; // Col N: Auto TPO
      r[14] = ialClean; // Col O: IAL No.
      r[15] = o.size || '';
      r[16] = finalDept;
      r[18] = o.desc;
      r[19] = o.qty;
      r[20] = bs;
      r[21] = pr ?? 0;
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
        const sourceBlocks = g.blocks || d.blocks;

        sourceBlocks.forEach((b) => {
          const k = b.ial.trim();
          if (!by[k]) {
            by[k] = { ial: b.ial, styles: [], sizes: [], base: {} };
            ord.push(k);
          }
          const m = by[k];
          const st = String(b.style).trim();
          if (st && m.styles.indexOf(st) < 0) m.styles.push(st);
          b.sizes.forEach((z) => {
            if (m.sizes.indexOf(z) < 0) m.sizes.push(z);
            const raw = b.tot[z] || 0;
            m.base[z] = (m.base[z] || 0) + raw;
          });
        });

        ord.forEach((k) => {
          const m = by[k];
          m.sizes.forEach((z) => {
            const baseQty = m.base[z] || 0;
            if (skipZeroSizes && baseQty === 0) return;
            out.push(
              makeRow(g.sn, g.pr, {
                style: m.styles.join(joinSep),
                ial: m.ial,
                size: z,
                dept: d.dept,
                desc: g.desc,
                qty: rnd(baseQty * (1 + exVal / 100)),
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
              desc: g.desc,
              qty: rnd(item.q * (1 + exVal / 100)),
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
    ialEdits,
    roundMode,
    baseUnit,
    extraPct,
    joinSep,
    poColIdx,
    skipZeroSizes,
    includeStyleNo,
    includePoNo,
  ]);

  /* ---------- UNIQUE IAL SUMMARY AGGREGATION ---------- */
  const ialSummary = useMemo(() => {
    const map = new Map();

    Object.keys(ialEdits).forEach((ial) => {
      map.set(ial, {
        ial,
        tpo: ialEdits[ial]?.tpo ?? '',
        styles: ialEdits[ial]?.styles ?? '',
        dept: ialEdits[ial]?.dept ?? '',
        singleQty: 0,
        ratioQty: 0,
        blisterQty: 0,
        totalQty: 0,
        rowCount: 0,
      });
    });

    computedGroups.forEach((g) => {
      g.rows.forEach((r) => {
        const ial = txt(r[14]).trim();
        if (!ial) return;
        if (!map.has(ial)) {
          map.set(ial, {
            ial,
            tpo: txt(r[13]),
            styles: ialEdits[ial]?.styles ?? txt(r[10]),
            dept: txt(r[16]),
            singleQty: 0,
            ratioQty: 0,
            blisterQty: 0,
            totalQty: 0,
            rowCount: 0,
          });
        }
        const entry = map.get(ial);
        const qty = Number(r[19]) || 0;
        if (g.k === 'single') entry.singleQty += qty;
        else if (g.k === 'ratio') entry.ratioQty += qty;
        else if (g.k === 'blister') entry.blisterQty += qty;

        entry.totalQty += qty;
        entry.rowCount += 1;
      });
    });

    const list = Array.from(map.values());
    const totals = list.reduce(
      (acc, item) => ({
        single: acc.single + item.singleQty,
        ratio: acc.ratio + item.ratioQty,
        blister: acc.blister + item.blisterQty,
        grand: acc.grand + item.totalQty,
        rows: acc.rows + item.rowCount,
      }),
      { single: 0, ratio: 0, blister: 0, grand: 0, rows: 0 }
    );

    return { list, totals };
  }, [computedGroups, ialEdits]);

  const filteredIals = useMemo(() => {
    const q = ialSearch.trim().toLowerCase();
    if (!q) return ialSummary.list;
    return ialSummary.list.filter(
      (item) =>
        item.ial.toLowerCase().includes(q) ||
        item.styles.toLowerCase().includes(q) ||
        item.tpo.toLowerCase().includes(q)
    );
  }, [ialSummary.list, ialSearch]);

  const handleCopyAllIals = () => {
    if (!ialSummary.list.length) return;
    const text = ialSummary.list.map((i) => i.ial).join('\n');
    navigator.clipboard.writeText(text);
    setCopiedIals(true);
    setTimeout(() => setCopiedIals(false), 2000);
  };

  /* ---------- MUTATIONS ---------- */
  const updateIalField = (ial, field, value) => {
    setIalEdits((prev) => ({
      ...prev,
      [ial]: {
        ...(prev[ial] || { tpo: '', styles: '', dept: '' }),
        [field]: value,
      },
    }));
  };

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

  /* ---------- XLSX EXPORT WITH PREFIX & ROW 2 RED FILL ---------- */
  const formatOutputFilename = (baseSlug) => {
    const cleanPrefix = filePrefix.trim();
    return `${cleanPrefix}${baseSlug}`;
  };

  const exportRowsToExcel = (rows, baseSlug) => {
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
      31, 20, 38, 10, 14, 20, 23, 4, 9, 16, 12, 12, 14, 18, 24, 10, 16, 7, 55,
      11, 6, 8, 8,
    ].map((w) => ({ wch: w }));

    XLSX.utils.book_append_sheet(wb, s1, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([H2]), 'Sheet2');

    const finalName = formatOutputFilename(baseSlug);
    XLSX.writeFile(wb, `${finalName}.xlsx`, { cellStyles: true });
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
                    Sussan Multi-Measurement Poly → G-Poly
                  </h1>
                  <p className="text-xs sm:text-sm text-slate-300">
                    Dynamic Measurement Detection · Auto Sample No & Price Lookup · Editable Unique IAL & Auto TPO
                  </p>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              {computedGroups.length > 0 && (
                <button
                  type="button"
                  onClick={() => {
                    const allRows = computedGroups.flatMap((g) => g.rows);
                    exportRowsToExcel(allRows, 'All_Poly_Combined');
                  }}
                  className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-emerald-600 hover:bg-emerald-500 text-white shadow-sm transition cursor-pointer"
                >
                  <Download className="w-4 h-4" />
                  Export All Combined ({ialSummary.totals.rows} rows)
                </button>
              )}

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

          {/* TOP FILE NAME PREFIX BAR */}
          <div className="mt-6 pt-5 border-t border-white/10 max-w-md">
            <label className="block text-xs font-medium text-indigo-200">
              File Name Prefix (applies to all downloaded files)
              <input
                type="text"
                value={filePrefix}
                placeholder="e.g. G- or MAY27-"
                onChange={(e) => setFilePrefix(e.target.value)}
                className="mt-1.5 w-full rounded-xl bg-white/10 border border-white/20 px-3.5 py-2 text-xs sm:text-sm font-mono text-white placeholder-slate-400 focus:bg-white/15 focus:outline-none focus:ring-2 focus:ring-indigo-400"
              />
              <span className="block text-[11px] text-slate-400 mt-1 font-mono">
                Output Preview: {formatOutputFilename('Single_Poly')}.xlsx
              </span>
            </label>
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
            className={`rounded-2xl border-2 border-dashed p-7 text-center transition cursor-pointer ${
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
              Reads Total (+3%) size quantities (including 3XS) & measurements from Single, Ratio, and Blister sheets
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

        {/* TOP UNIQUE IAL SUMMARY (FULLY EDITABLE + PER-IAL AUTO TPO) */}
        {ialSummary.list.length > 0 && (
          <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-5">
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200/80 pb-4">
              <div className="flex items-center gap-2.5">
                <div className="w-9 h-9 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center">
                  <Hash className="w-4 h-4" />
                </div>
                <div>
                  <h2 className="text-base sm:text-lg font-bold text-slate-900">
                    Unique IAL Summary & Auto TPO Mapping
                  </h2>
                  <p className="text-xs text-slate-500">
                    Edit Auto TPO (Col N), Style, or Dept per IAL — changes sync to all output tables & Excel files
                  </p>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2.5">
                <div className="relative">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={ialSearch}
                    onChange={(e) => setIalSearch(e.target.value)}
                    placeholder="Filter IAL, TPO, or Style..."
                    className="pl-8 pr-3 py-1.5 rounded-xl bg-slate-50 border border-slate-200 text-xs text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </div>

                <button
                  type="button"
                  onClick={handleCopyAllIals}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-indigo-50 text-indigo-700 border border-indigo-200 hover:bg-indigo-100 transition cursor-pointer"
                >
                  {copiedIals ? (
                    <>
                      <Check className="w-3.5 h-3.5 text-emerald-600" />
                      Copied {ialSummary.list.length} IALs
                    </>
                  ) : (
                    <>
                      <Copy className="w-3.5 h-3.5" />
                      Copy Unique IALs ({ialSummary.list.length})
                    </>
                  )}
                </button>
              </div>
            </div>

            {/* KPI STAT CARDS */}
            <div className="grid grid-cols-2 sm:grid-cols-5 gap-3">
              <div className="rounded-xl bg-indigo-50/70 border border-indigo-100 p-3.5">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-indigo-600">
                  Unique IALs
                </div>
                <div className="text-xl font-bold font-mono text-slate-900 mt-1">
                  {ialSummary.list.length}
                </div>
              </div>

              <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-3.5">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                  Single Poly Pcs
                </div>
                <div className="text-xl font-bold font-mono text-slate-900 mt-1">
                  {ialSummary.totals.single.toLocaleString()}
                </div>
              </div>

              <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-3.5">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                  Ratio Poly Pcs
                </div>
                <div className="text-xl font-bold font-mono text-slate-900 mt-1">
                  {ialSummary.totals.ratio.toLocaleString()}
                </div>
              </div>

              <div className="rounded-xl bg-slate-50 border border-slate-200/80 p-3.5">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                  Blister Poly Pcs
                </div>
                <div className="text-xl font-bold font-mono text-slate-900 mt-1">
                  {ialSummary.totals.blister.toLocaleString()}
                </div>
              </div>

              <div className="rounded-xl bg-emerald-50/70 border border-emerald-200/80 p-3.5 col-span-2 sm:col-span-1">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-emerald-700">
                  Grand Total Pcs
                </div>
                <div className="text-xl font-bold font-mono text-emerald-900 mt-1">
                  {ialSummary.totals.grand.toLocaleString()}
                </div>
              </div>
            </div>

            {/* EDITABLE UNIQUE IAL TABLE */}
            <div className="overflow-x-auto max-h-96 rounded-xl border border-slate-200/80">
              <table className="w-full border-collapse text-left text-xs">
                <thead>
                  <tr className="sticky top-0 z-10 bg-slate-50 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                    <th className="py-2.5 px-3">#</th>
                    <th className="py-2.5 px-3">IAL No. (Col O)</th>
                    <th className="py-2.5 px-3 min-w-[160px]">Auto TPO (Col N)</th>
                    <th className="py-2.5 px-3 min-w-[120px]">Style(s)</th>
                    <th className="py-2.5 px-3 min-w-[130px]">Dept</th>
                    <th className="py-2.5 px-3 text-right">Single</th>
                    <th className="py-2.5 px-3 text-right">Ratio</th>
                    <th className="py-2.5 px-3 text-right">Blister</th>
                    <th className="py-2.5 px-3 text-right">Total Pcs</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {filteredIals.map((item, idx) => (
                    <tr key={item.ial} className="hover:bg-slate-50/80">
                      <td className="py-2 px-3 font-mono text-slate-400">
                        {idx + 1}
                      </td>
                      <td className="py-2 px-3 font-mono font-semibold text-indigo-950 whitespace-nowrap">
                        {item.ial}
                      </td>
                      <td className="py-1.5 px-2">
                        <input
                          type="text"
                          value={item.tpo}
                          placeholder="Enter TPO..."
                          onChange={(e) =>
                            updateIalField(item.ial, 'tpo', e.target.value)
                          }
                          className="w-full rounded-lg bg-indigo-50/40 border border-indigo-200/80 px-2.5 py-1 text-xs font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </td>
                      <td className="py-1.5 px-2">
                        <input
                          type="text"
                          value={item.styles}
                          onChange={(e) =>
                            updateIalField(item.ial, 'styles', e.target.value)
                          }
                          className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2.5 py-1 text-xs font-mono text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </td>
                      <td className="py-1.5 px-2">
                        <input
                          type="text"
                          value={item.dept}
                          onChange={(e) =>
                            updateIalField(item.ial, 'dept', e.target.value)
                          }
                          className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2.5 py-1 text-xs text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </td>
                      <td className="py-2 px-3 font-mono text-right text-slate-700 whitespace-nowrap">
                        {item.singleQty ? item.singleQty.toLocaleString() : '—'}
                      </td>
                      <td className="py-2 px-3 font-mono text-right text-slate-700 whitespace-nowrap">
                        {item.ratioQty ? item.ratioQty.toLocaleString() : '—'}
                      </td>
                      <td className="py-2 px-3 font-mono text-right text-slate-700 whitespace-nowrap">
                        {item.blisterQty ? item.blisterQty.toLocaleString() : '—'}
                      </td>
                      <td className="py-2 px-3 font-mono font-bold text-right text-slate-900 whitespace-nowrap">
                        {item.totalQty.toLocaleString()}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {/* OUTPUT PARAMETERS PANEL */}
        <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-slate-500">
              <SlidersHorizontal className="w-3.5 h-3.5 text-indigo-600" />
              Output Parameters
            </div>

            <div className="flex flex-wrap items-center gap-2 text-[11px] font-mono">
              <span className="px-2.5 py-1 rounded-lg bg-red-50 text-red-700 border border-red-200 font-semibold">
                Sheet1 Row 2: Blank + Red Fill
              </span>
              <span className="px-2.5 py-1 rounded-lg bg-indigo-50 text-indigo-700 border border-indigo-200 font-semibold">
                Col N: Auto TPO
              </span>
              <span className="px-2.5 py-1 rounded-lg bg-slate-100 text-slate-700 border border-slate-200 font-semibold">
                Col O: IAL No.
              </span>
            </div>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
            <label className="block text-xs font-medium text-slate-600">
              Quantity Rounding
              <select
                value={roundMode}
                onChange={(e) => setRoundMode(e.target.value)}
                className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs sm:text-sm text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              >
                <option value="up">Round Up (Ceil)</option>
                <option value="near">Nearest</option>
              </select>
            </label>

            <label className="block text-xs font-medium text-slate-600">
              Base Unit
              <input
                type="text"
                value={baseUnit}
                onChange={(e) => setBaseUnit(e.target.value)}
                className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs sm:text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>

            <label className="block text-xs font-medium text-slate-600">
              Fallback Extra %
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
                disabled={!includePoNo}
                className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs sm:text-sm text-slate-900 disabled:opacity-50 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              >
                <option value={11}>KeyEntry2 (L)</option>
                <option value={12}>KeyEntry3 (M)</option>
                <option value={17}>KeyEntry8 (R)</option>
              </select>
            </label>
          </div>

          <div className="pt-2 flex flex-wrap gap-6">
            <label className="inline-flex items-start gap-2 text-xs sm:text-sm text-slate-700 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={includeStyleNo}
                onChange={(e) => setIncludeStyleNo(e.target.checked)}
                className="rounded accent-indigo-600 mt-0.5"
              />
              <span>
                <span className="font-medium text-slate-900">Include Style No (KeyEntry1)</span>
                <span className="block text-xs text-slate-500">
                  Unchecked leaves Style column blank
                </span>
              </span>
            </label>

            <label className="inline-flex items-start gap-2 text-xs sm:text-sm text-slate-700 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={includePoNo}
                onChange={(e) => setIncludePoNo(e.target.checked)}
                className="rounded accent-indigo-600 mt-0.5"
              />
              <span>
                <span className="font-medium text-slate-900">Include PO No.</span>
                <span className="block text-xs text-slate-500">
                  Unchecked leaves PO column blank
                </span>
              </span>
            </label>

            <label className="inline-flex items-start gap-2 text-xs sm:text-sm text-slate-700 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={skipZeroSizes}
                onChange={(e) => setSkipZeroSizes(e.target.checked)}
                className="rounded accent-indigo-600 mt-0.5"
              />
              <span>
                <span className="font-medium text-slate-900">Skip zero-quantity sizes</span>
                <span className="block text-xs text-slate-500">
                  Omit size rows with 0 pcs in size-matrix sheets
                </span>
              </span>
            </label>
          </div>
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
                <div className="flex items-center gap-2">
                  <Layers className="w-4 h-4 text-indigo-600" />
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
                        exportRowsToExcel(allRows, `${T.slug}-all`);
                      }}
                      className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white shadow-2xs transition cursor-pointer"
                    >
                      <Download className="w-3.5 h-3.5" />
                      Download all {kindGroups.length} ({formatOutputFilename(`${T.slug}-all`)}.xlsx)
                    </button>
                  </div>
                )}
              </div>

              <div className="divide-y divide-slate-200/80 space-y-6">
                {kindGroups.map((g, ix) => {
                  const isSingle = g.k === 'single';
                  const outBaseSlug = `${T.slug}${g.sn ? `-${g.sn}` : ''}`;
                  return (
                    <div
                      key={g.id}
                      className={ix > 0 ? 'pt-6 space-y-4' : 'space-y-4'}
                    >
                      <div className="flex flex-wrap items-center justify-between gap-3">
                        <div>
                          <h3 className="text-sm font-bold text-slate-900">
                            {isMulti ? `${ix + 1}. ` : ''}
                            {g.desc}
                          </h3>
                          <p className="text-[11px] text-slate-500 font-mono">
                            Detected measurement: {g.label}
                          </p>
                        </div>

                        <button
                          type="button"
                          onClick={() => exportRowsToExcel(g.rows, outBaseSlug)}
                          className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-2xs transition cursor-pointer"
                        >
                          <Download className="w-3.5 h-3.5" />
                          Download {formatOutputFilename(outBaseSlug)}.xlsx
                        </button>
                      </div>

                      <div className="grid grid-cols-1 sm:grid-cols-4 gap-4">
                        <label className="block text-xs font-medium text-slate-600 sm:col-span-2">
                          Description (KeyEntry9)
                          <input
                            type="text"
                            value={g.desc}
                            onChange={(e) =>
                              updateGroupField(g.id, 'desc', e.target.value)
                            }
                            className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs sm:text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </label>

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
                              <th className="py-2.5 px-3">Sample No</th>
                              <th className="py-2.5 px-3">Auto TPO (Col N)</th>
                              <th className="py-2.5 px-3">Style</th>
                              <th className="py-2.5 px-3">
                                {isSingle ? 'Size' : 'PO'}
                              </th>
                              <th className="py-2.5 px-3">IAL No. (Col O)</th>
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
                                <td className="py-2 px-3 font-mono font-semibold text-slate-800 whitespace-nowrap">
                                  {r[9] || '—'}
                                </td>
                                <td className="py-2 px-3 font-mono text-indigo-700 whitespace-nowrap">
                                  {r[13] || '—'}
                                </td>
                                <td className="py-2 px-3 font-mono text-slate-800 whitespace-nowrap">
                                  {r[10] || '—'}
                                </td>
                                <td className="py-2 px-3 font-mono text-slate-800 whitespace-nowrap">
                                  {(isSingle ? r[15] : r[Number(poColIdx)]) || '—'}
                                </td>
                                <td className="py-2 px-3 font-mono font-medium text-slate-900 whitespace-nowrap">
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
