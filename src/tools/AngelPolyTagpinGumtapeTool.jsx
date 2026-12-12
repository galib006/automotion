import React, { useState, useRef, useMemo, useCallback } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  Package,
  UploadCloud,
  FileSpreadsheet,
  Download,
  Hash,
  Plus,
  Trash2,
  Settings,
  ChevronDown,
  ChevronUp,
  CheckCircle2,
  AlertCircle,
  Copy,
  Check,
  RotateCcw,
} from 'lucide-react';

// =========================================================================
// 1. CONSTANTS & DEFAULT SETTINGS
// =========================================================================
const DEFAULT_SETTINGS = {
  thick: 10,
  lbs: 75000,
  perLb: 0.98,
  adh: 0.00028,
  print: 0.0033,
  rate: 120,
  div: 100,
};

const DEFAULT_SAMPLES = [
  { kind: 'single', label: 'Single Poly', sampleNo: 'POLY004705' },
  { kind: 'gusset', label: 'Gusset Poly', sampleNo: 'POLY004706' },
];

const SETTING_LABELS = [
  { key: 'thick', label: 'Thickness', step: 'any' },
  { key: 'lbs', label: 'Constant (per lb)', step: 'any' },
  { key: 'perLb', label: 'Price per lb', step: 'any' },
  { key: 'adh', label: 'Adhesive per inch', step: 'any' },
  { key: 'print', label: 'Print per color', step: 'any' },
  { key: 'rate', label: 'Taka rate', step: 'any' },
  { key: 'div', label: 'G price divisor', step: 'any' },
];

const GROUP_META = {
  poly: {
    name: 'Poly',
    filePrefix: 'G-Poly_',
    placeholder: 'POLY004705',
    badgeClass: 'bg-indigo-50 text-indigo-700 border-indigo-200',
  },
  tag: {
    name: 'Tag pin',
    filePrefix: 'G-TagPin_',
    placeholder: 'OFF002857',
    badgeClass: 'bg-amber-50 text-amber-700 border-amber-200',
  },
  gum: {
    name: 'Gum tape',
    filePrefix: 'G-GumTape_',
    placeholder: 'GT000400',
    badgeClass: 'bg-emerald-50 text-emerald-700 border-emerald-200',
  },
};

const SHEET1_HEADERS = [
  'CompanyName', 'CustomerName', 'Production', 'BuyerName', 'BrandName',
  'ProductCategoryName', 'ProductSubCategoryName', 'CustomerReferenceNo', 'SampleName', 'SampleNo',
  'KeyEntry1', 'KeyEntry2', 'KeyEntry3', 'KeyEntry4', 'KeyEntry5',
  'KeyEntry6', 'KeyEntry7', 'KeyEntry8', 'KeyEntry9',
  'BreakDownQTY', 'Base', 'Price', 'Price',
];

const SHEET2_HEADERS = [
  'CompanyName', 'CustomerName', 'BuyerName', 'BrandName', 'ProductCategoryName',
  'ProductSubCategoryName', 'CustomerReferenceNo', 'SampleName', 'Length', 'Height',
  'Width', 'MesurmentUnit', 'KeyEntryName1', 'KeyEntryName2', 'KeyEntryName3',
  'KeyEntryName4', 'KeyEntryName5', 'KeyEntryName6', 'KeyEntryName7', 'KeyEntryName8',
  'KeyEntryName9',
];

// =========================================================================
// 2. PURE PRICING, DESCRIPTION & PARSING HELPERS
// =========================================================================
function toNum(val) {
  const n = parseFloat(val);
  return Number.isFinite(n) ? n : 0;
}

function getRowGroup(row) {
  return row.kind === 'tag' || row.kind === 'gum' ? row.kind : 'poly';
}

function nextSampleNo(seed, offset) {
  const m = String(seed || '').match(/^(.*?)(\d+)$/);
  if (!m) return seed;
  return m[1] + String(Number(m[2]) + offset).padStart(m[2].length, '0');
}

function getPolyDefaultSample(rowKind, polySamples) {
  const found = (polySamples || DEFAULT_SAMPLES).find((item) => item.kind === rowKind);
  return found ? found.sampleNo : '';
}

function computeTakaPrice(row, settings) {
  if (row.kind === 'gum') return toNum(row.G);
  if (row.kind === 'tag') return row.L ? (toNum(row.G) / toNum(row.L)) * 12 : 0;

  const toInch = (cm) => toNum(cm) / 2.54;
  let A;
  let D;
  if (row.kind === 'gusset') {
    A = toInch(row.L);
    D = toInch(row.W) + 2 * toInch(row.G);
  } else {
    A = toInch(row.L) + toInch(row.G) / 2;
    D = toInch(row.W);
  }

  if (!A || !D || !settings.thick) return 0;
  const pcs = settings.lbs / A / D / settings.thick;
  if (!pcs) return 0;

  const each =
    settings.perLb / pcs +
    (row.kind === 'gusset' ? 0 : settings.adh * D) +
    toNum(row.colors) * settings.print;
  return each * 12 * settings.rate;
}

// Truncates to 4 decimal places without rounding up (e.g. 0.194567 -> 0.1945)
function computeGPrice(row, settings) {
  if (!settings.div) return 0;
  const rawPrice = computeTakaPrice(row, settings) / settings.div;
  return Math.floor(rawPrice * 1e4 + 1e-9) / 1e4;
}

function buildDescription(row) {
  if (row.kind === 'gum') {
    const label = /gum\s*tape/i.test(row.type) ? 'GUM TAPE' : String(row.type || '').toUpperCase();
    return `${label} ${row.W}'' ( ${row.L} YDS${row.quality ? `-${row.quality}` : ''} )`;
  }
  if (row.kind === 'tag') {
    return `${row.type}${row.size ? ` ${row.size}` : ''} (${row.L} Pcs per box)`;
  }
  const cleanType = String(row.type || '').replace(/^\s+/, '');
  if (row.kind === 'gusset') {
    return `PE ${cleanType} (L-${row.L} × W-${row.W}${row.gtxt ? ` (${row.gtxt})` : ''}) cm`;
  }
  return `PP ${cleanType} (L-${row.L}${row.G ? ` + ${row.G}` : ''} × W-${row.W}) cm`;
}

function parseGumSheet(data, headerIdx, headers) {
  const T = {};
  const out = [];
  let style = '';
  const pr = [];
  let ttl = 0;

  headers.forEach((c, i) => {
    if (/^style/.test(c)) T.s = i;
    else if (/^item/.test(c)) T.i = i;
    else if (/quality/.test(c)) T.q = i;
    else if (/length per roll/.test(c)) T.l = i;
    else if (/^gum.*width|^width/.test(c)) T.w = i;
    else if (/^booking qty/.test(c)) T.b = i;
    else if (/^po\b/.test(c)) T.po = i;
  });

  for (let r = headerIdx + 1; r < data.length; r++) {
    const row = data[r];
    const a = String(row[T.s] || '').trim();
    if (/^ttl|^total/i.test(a)) {
      ttl = toNum(row[T.b]);
      break;
    }
    if (a) style = a;
    const it = String(row[T.i] || '').trim();
    if (!it) continue;
    const wm = String(row[T.w] || '').match(/[\d.]+/);
    out.push({
      kind: 'gum',
      style,
      po: T.po != null ? String(row[T.po] || '').trim() : '',
      dest: '',
      type: it,
      quality: String(row[T.q] || '').trim(),
      L: toNum(row[T.l]),
      W: wm ? +wm[0] : 0,
      G: 0,
      colors: 0,
      qty: Math.round(toNum(row[T.b])),
      sample: '',
    });
  }

  if (!out.length) {
    throw new Error('No gum tape lines found under the header.');
  }
  if (out.length === 1 && ttl > 0) {
    out[0].qty = Math.round(ttl);
  }

  data.forEach((row, ri) => {
    const pc = row.findIndex((c) => /price in taka.*roll/i.test(String(c)));
    if (pc < 0) return;
    const dc = row.findIndex((c) => /^\s*description/i.test(String(c)));
    for (let k = ri + 1; k < data.length; k++) {
      const d = String(data[k][dc] || '').trim();
      const p = toNum(data[k][pc]);
      if (!d || !p) break;
      pr.push([d, p]);
    }
  });

  out.forEach((o) => {
    const z = o.type.replace(/\s/g, '').toLowerCase();
    const m =
      pr.filter((x) => x[0].replace(/\s/g, '').toLowerCase().indexOf(z) >= 0)[0] ||
      (pr.length === 1 ? pr[0] : null);
    o.G = m ? m[1] : 0;
    o.desc = buildDescription(o);
  });

  return out;
}

function parseTagSheet(data, headerIdx, headers) {
  const T = {};
  let pct = 0.03;
  const out = [];
  let style = '';
  const pr = [];

  headers.forEach((c, i) => {
    if (/^style/.test(c)) T.s = i;
    else if (/^item/.test(c)) T.i = i;
    else if (/^size/.test(c)) T.z = i;
    else if (/^booking qty/.test(c)) T.b = i;
    else if (/total required|^required/.test(c)) T.r = i;
    else if (/^extra/.test(c)) {
      T.e = i;
      const m = c.match(/(\d+)\s*%/);
      if (m) pct = Number(m[1]) / 100;
    } else if (/per box/.test(c)) T.p = i;
    else if (/^po\b/.test(c)) T.po = i;
  });

  for (let r = headerIdx + 1; r < data.length; r++) {
    const row = data[r];
    const a = String(row[T.s] || '').trim();
    if (/^ttl|^total/i.test(a)) break;
    if (a) style = a;
    const it = String(row[T.i] || '').trim();
    if (!it) continue;
    const req = toNum(row[T.r]);
    const b = toNum(row[T.b]) || req + (toNum(row[T.e]) || req * pct);
    out.push({
      kind: 'tag',
      style,
      po: T.po != null ? String(row[T.po] || '').trim() : '',
      dest: '',
      type: it,
      size: String(row[T.z] || '')
        .trim()
        .replace(/(\d)\s*(mm|cm|inch)/i, '$1 $2'),
      L: toNum(row[T.p]) || 1,
      G: 0,
      W: 0,
      colors: 0,
      qty: Math.round(b),
      sample: '',
    });
  }

  data.forEach((row, ri) => {
    const pc = row.findIndex((c) => /price in taka.*box/i.test(String(c)));
    if (pc < 0) return;
    const dc = row.findIndex((c) => /^\s*description/i.test(String(c)));
    for (let k = ri + 1; k < data.length; k++) {
      const d = String(data[k][dc] || '').trim();
      const p = toNum(data[k][pc]);
      if (!d || !p) break;
      pr.push([d, p]);
    }
  });

  if (!out.length) {
    throw new Error('No tag pin lines found under the header.');
  }

  out.forEach((o) => {
    const z = o.size.replace(/\s/g, '').toLowerCase();
    const m =
      pr.filter((x) => z && x[0].replace(/\s/g, '').toLowerCase().indexOf(z) >= 0)[0] ||
      (pr.length === 1 ? pr[0] : null);
    o.G = m ? m[1] : 0;
    o.desc = buildDescription(o);
  });

  return out;
}

function parseWorkbook(wb) {
  let h = -1;
  let data = [];
  for (let n = 0; n < wb.SheetNames.length && h < 0; n++) {
    data = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[n]], {
      header: 1,
      raw: true,
      defval: '',
    });
    for (let i = 0; i < data.length; i++) {
      if (data[i].some((c) => /style\s*no/i.test(String(c)))) {
        h = i;
        break;
      }
    }
  }
  if (h < 0) {
    throw new Error('No “Style No.” header row found. Is this the poly booking sheet?');
  }

  const hd = data[h].map((c) => String(c).replace(/\s+/g, ' ').trim().toLowerCase());
  if (hd.some((c) => /length per roll/.test(c))) return parseGumSheet(data, h, hd);
  if (hd.some((c) => /per box/.test(c))) return parseTagSheet(data, h, hd);

  const find = (re) => hd.findIndex((c) => re.test(c));
  const col = {
    style: find(/style/),
    po: find(/^(po\b|p\.o\.?|purchase)/),
    dest: find(/destination/),
    type: find(/poly type/),
    mmt: find(/poly mmt|mmt/),
    qty: find(/item qty/),
    per: find(/qty\s*\/\s*blister|per blister/),
    extra: find(/extra/),
  };

  if (col.type < 0 || col.qty < 0 || col.mmt < 0) {
    throw new Error('Missing columns: need Poly type, Poly MMT and Item Qty.');
  }

  let out = [];
  let cur = null;
  let style = '';
  let po = '';

  for (let r = h + 1; r < data.length; r++) {
    const row = data[r];
    const a = String(row[col.style] || '').trim();
    if (/^ttl|^total/i.test(a)) break;
    if (a) style = a;
    const pv = col.po >= 0 ? String(row[col.po] || '').trim() : '';
    if (pv) po = pv;

    const ty = String(row[col.type] || '');
    const mm = String(row[col.mmt] || '');
    const hasQ = row[col.qty] !== '' && toNum(row[col.qty]) > 0;
    const LRE = /^\s*(length|l\s*[-:=])/i;
    const newLen = cur && !ty.trim() && LRE.test(mm) && /length|\bl\s*[-:=]/i.test(cur.mmt);

    if (ty.trim() || newLen || (cur && hasQ)) {
      const item = toNum(row[col.qty]);
      const per = toNum(row[col.per]) || 1;
      const poly = item / per;
      const ex =
        col.extra < 0 || row[col.extra] === '' ? Math.ceil(poly * 0.01) : toNum(row[col.extra]);
      cur = {
        style,
        po,
        dest: String(row[col.dest] || '').trim() || (cur ? cur.dest : ''),
        type: ty.trim() ? ty : cur.type,
        mmt: mm,
        qty: Math.round(poly + ex),
        colors: 1,
        sample: '',
      };
      out.push(cur);
    } else if (cur && mm) {
      cur.mmt += ` ${mm}`;
    }
  }

  if (!out.length) {
    throw new Error('No poly lines found under the header.');
  }

  const expanded = [];
  out.forEach((o) => {
    const b = o.mmt.split(/(?=length|\bl\s*[-:=]\s*\d)/i).filter((x) => x.trim());
    if (b.length < 2) {
      expanded.push(o);
      return;
    }
    b.forEach((x, j) => {
      const copy = { ...o, mmt: x };
      if (j) copy.split = 1;
      expanded.push(copy);
    });
  });
  out = expanded;

  out.forEach((o) => {
    const m = o.mmt.replace(/\s+/g, ' ');
    const G = m.match(/\(\s*([\d.]+(?:\s*\+\s*[\d.]+)+)\s*\)/);
    const GS = m.match(/gusset\s*[-:=]\s*([\d.]+)/i);
    o.kind = /gusset|blister|bellow/i.test(o.type) || G || GS ? 'gusset' : 'single';

    const L = m.match(/(?:length|\bl)\s*[-:=]\s*([\d.]+)/i);
    const F = m.match(/(?:length|\bl)\s*[-:=]\s*[\d.]+\s*(?:cm)?\s*\(\s*\+\s*([\d.]+)\s*\)/i);
    const W = m.match(/(?:width|\bw)\s*[-:=]\s*([\d.]+)/i);
    const X = m.match(/([\d.]+)\s*(?:cm)?\s*[x×*]\s*([\d.]+)/i);

    o.L = L ? +L[1] : X ? +X[1] : 0;
    o.W = W ? +W[1] : X ? +X[2] : 0;
    o.G = 0;
    o.gtxt = '';

    if (o.kind === 'gusset') {
      if (G) {
        const p = G[1].split('+').map((x) => x.trim());
        o.G = +p[0] || 0;
        o.gtxt = p.join(' + ');
      } else if (GS) {
        o.G = +GS[1];
      }
    } else if (F) {
      o.G = +F[1];
    }

    o.desc = buildDescription(o);
  });

  return out;
}

// =========================================================================
// 3. MAIN REACT COMPONENT
// =========================================================================
export default function AngelPolyTagpinGumtapeTool() {
  const [settings, setSettings] = useState(() => {
    try {
      const saved = JSON.parse(localStorage.getItem('gpoly-set') || 'null');
      return saved ? { ...DEFAULT_SETTINGS, ...saved } : { ...DEFAULT_SETTINGS };
    } catch {
      return { ...DEFAULT_SETTINGS };
    }
  });

  const [polySamples, setPolySamples] = useState(() => {
    try {
      const saved = JSON.parse(localStorage.getItem('gpoly-default-samples') || 'null');
      return Array.isArray(saved) && saved.length ? saved : DEFAULT_SAMPLES.map((s) => ({ ...s }));
    } catch {
      return DEFAULT_SAMPLES.map((s) => ({ ...s }));
    }
  });

  const [rows, setRows] = useState([]);
  const [starts, setStarts] = useState({ poly: '', tag: '', gum: '' });
  const [status, setStatus] = useState({ text: '', type: 'neutral' });
  const [tsvText, setTsvText] = useState('');
  const [tsvCopied, setTsvCopied] = useState(false);
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [dragOver, setDragOver] = useState(false);

  const fileInputRef = useRef(null);

  const activeGroups = useMemo(() => {
    const g = [];
    rows.forEach((r) => {
      const k = getRowGroup(r);
      if (!g.includes(k)) g.push(k);
    });
    return g;
  }, [rows]);

  const applySampleNumbering = useCallback((targetRows, startMap, currentPolySamples) => {
    const counters = {};
    return targetRows.map((r) => {
      const k = getRowGroup(r);
      if (k === 'poly') {
        const seed = startMap.poly;
        if (seed) {
          counters.poly = counters.poly || 0;
          const sample = nextSampleNo(seed, counters.poly);
          counters.poly++;
          return { ...r, sample };
        }
        return {
          ...r,
          sample: getPolyDefaultSample(r.kind, currentPolySamples) || r.sample,
        };
      }
      counters[k] = counters[k] || 0;
      const seed = startMap[k];
      const sample = seed ? nextSampleNo(seed, counters[k]) : r.sample;
      counters[k]++;
      return { ...r, sample };
    });
  }, []);

  const handleFilesLoad = async (fileList) => {
    const files = Array.from(fileList || []);
    if (!files.length) return;

    setStatus({ text: `Reading ${files.length} file(s)…`, type: 'neutral' });
    setTsvText('');

    const added = [];
    const errors = [];

    for (const file of files) {
      try {
        const buf = await file.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array' });
        const parsed = parseWorkbook(wb);
        parsed.forEach((item) => {
          added.push({ ...item, file: file.name });
        });
      } catch (err) {
        errors.push(`${file.name}: ${err.message}`);
      }
    }

    const groupsFound = [];
    added.forEach((r) => {
      const k = getRowGroup(r);
      if (!groupsFound.includes(k)) groupsFound.push(k);
    });

    const nextStarts = { poly: '', tag: '', gum: '' };
    groupsFound.forEach((k) => {
      if (k === 'poly') {
        nextStarts.poly = '';
        return;
      }
      try {
        const saved = localStorage.getItem(`gpoly-next-${k}`) || '';
        nextStarts[k] = saved;
      } catch {}
    });

    const numberedRows = applySampleNumbering(added, nextStarts, polySamples);
    setStarts(nextStarts);
    setRows(numberedRows);

    const okCount = files.length - errors.length;
    const summaryMsg = numberedRows.length
      ? `Read ${numberedRows.length} line(s) from ${okCount} file(s). Default sample numbers applied — adjust if needed, then download.`
      : '';
    setStatus({
      text: [summaryMsg, errors.join(' | ')].filter(Boolean).join(' '),
      type: errors.length ? 'error' : 'success',
    });
  };

  const handleSettingChange = (key, rawVal) => {
    const parsed = parseFloat(rawVal);
    const nextVal = Number.isFinite(parsed) ? parsed : DEFAULT_SETTINGS[key];
    setSettings((prev) => {
      const updated = { ...prev, [key]: nextVal };
      try {
        localStorage.setItem('gpoly-set', JSON.stringify(updated));
      } catch {}
      return updated;
    });
  };

  const handleResetSettings = () => {
    setSettings({ ...DEFAULT_SETTINGS });
    try {
      localStorage.setItem('gpoly-set', JSON.stringify(DEFAULT_SETTINGS));
    } catch {}
  };

  const handleDefaultPolySampleChange = (kind, value) => {
    const trimmed = value.trim();
    const updatedSamples = polySamples.map((item) =>
      item.kind === kind ? { ...item, sampleNo: trimmed } : item
    );
    setPolySamples(updatedSamples);
    try {
      localStorage.setItem('gpoly-default-samples', JSON.stringify(updatedSamples));
    } catch {}

    const updatedStarts = { ...starts, poly: '' };
    setStarts(updatedStarts);
    setRows((prev) => applySampleNumbering(prev, updatedStarts, updatedSamples));
  };

  const handleResetDefaultSamples = () => {
    const resetList = DEFAULT_SAMPLES.map((s) => ({ ...s }));
    setPolySamples(resetList);
    try {
      localStorage.setItem('gpoly-default-samples', JSON.stringify(resetList));
    } catch {}

    const updatedStarts = { ...starts, poly: '' };
    setStarts(updatedStarts);
    setRows((prev) => applySampleNumbering(prev, updatedStarts, resetList));
  };

  const handleStartSeedChange = (groupKey, value) => {
    const trimmed = value.trim();
    const updatedStarts = { ...starts, [groupKey]: trimmed };
    setStarts(updatedStarts);
    setRows((prev) => applySampleNumbering(prev, updatedStarts, polySamples));
  };

  const handleApplyNumbering = () => {
    setRows((prev) => applySampleNumbering(prev, starts, polySamples));
  };

  const handleRowFieldChange = (index, field, rawVal) => {
    setRows((prev) =>
      prev.map((r, i) => {
        if (i !== index) return r;
        const copy = { ...r };
        if (['L', 'G', 'W', 'colors', 'qty'].includes(field)) {
          copy[field] = toNum(rawVal);
          if (field !== 'qty' && field !== 'colors') {
            copy.desc = buildDescription(copy);
          }
        } else {
          copy[field] = rawVal;
          if (field === 'kind') {
            copy.desc = buildDescription(copy);
            if (!starts.poly && (rawVal === 'single' || rawVal === 'gusset')) {
              copy.sample = getPolyDefaultSample(rawVal, polySamples);
            }
          }
        }
        return copy;
      })
    );
  };

  const handleDuplicateRow = (index) => {
    setRows((prev) => {
      const next = [...prev];
      const clone = { ...prev[index], split: 1, qty: 0 };
      next.splice(index + 1, 0, clone);
      return applySampleNumbering(next, starts, polySamples);
    });
  };

  const handleDeleteRow = (index) => {
    setRows((prev) => {
      const next = prev.filter((_, i) => i !== index);
      return applySampleNumbering(next, starts, polySamples);
    });
  };

  const handleDownloadGroup = (groupKey) => {
    const sub = rows.filter((r) => getRowGroup(r) === groupKey);
    if (!sub.length) return;
    setTsvText('');

    const aoa = [SHEET1_HEADERS, []];
    sub.forEach((r) => {
      const x = new Array(23).fill('');
      x[9] = r.sample;
      x[10] = r.style;
      x[12] = r.po || '';
      x[16] = r.dest;
      x[18] = r.desc;
      x[19] = r.qty;
      x[20] = r.kind === 'gum' ? 'Roll' : 'PC';
      x[21] = computeGPrice(r, settings);
      x[22] = r.kind === 'gum' ? '/Roll' : '/DZ';
      aoa.push(x);
    });

    const wb = XLSX.utils.book_new();
    const w1 = XLSX.utils.aoa_to_sheet(aoa);
    w1['!cols'] = [
      32, 21, 39, 11, 15, 21, 24, 8, 6, 13, 27, 15, 13, 14, 9, 11, 16, 9, 39, 10, 6, 11, 9,
    ].map((wch) => ({ wch }));
    XLSX.utils.book_append_sheet(wb, w1, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([SHEET2_HEADERS]), 'Sheet2');

    const styles = [];
    sub.forEach((r) => {
      if (r.style && !styles.includes(r.style)) styles.push(r.style);
    });
    const fileName = `${GROUP_META[groupKey].filePrefix}${styles[0] || 'order'}${
      styles.length > 1 ? `_plus${styles.length - 1}` : ''
    }.xlsx`;

    try {
      XLSX.writeFile(wb, fileName);
      if (groupKey !== 'poly') {
        const lastSample = sub[sub.length - 1]?.sample;
        if (lastSample) {
          try {
            localStorage.setItem(`gpoly-next-${groupKey}`, nextSampleNo(lastSample, 1));
          } catch {}
        }
      }
      setStatus({
        text: `${GROUP_META[groupKey].name} file (${fileName}) downloaded.`,
        type: 'success',
      });
    } catch {
      setTsvText(aoa.map((r) => r.join('\t')).join('\n'));
      setStatus({
        text: `Could not trigger direct file download for ${fileName}. Copy the rows below and paste into Excel at cell A1.`,
        type: 'error',
      });
    }
  };

  const handleCopyTsv = () => {
    if (!tsvText) return;
    navigator.clipboard?.writeText(tsvText);
    setTsvCopied(true);
    setTimeout(() => setTsvCopied(false), 2000);
  };

  const columnHeaders = useMemo(() => {
    if (activeGroups.length > 1) {
      return [
        'L / pcs per box / yds per roll',
        'Flap-gusset / taka per box / taka per roll',
        'W / width (in)',
        'Taka',
      ];
    }
    const uniformKind =
      rows.length && rows.every((r) => r.kind === rows[0].kind) ? rows[0].kind : '';
    if (uniformKind === 'tag') {
      return ['Pcs / box', 'Taka / box', 'W', 'Taka / dz'];
    }
    if (uniformKind === 'gum') {
      return ['Yds / roll', 'Taka / roll', 'Width (in)', 'Taka / roll'];
    }
    return ['L', 'Flap / gusset', 'W', 'Taka / dz'];
  }, [rows, activeGroups]);

  const hasSplitOrZeroQty = useMemo(
    () => rows.some((r) => r.split || !r.qty),
    [rows]
  );

  const totalQty = useMemo(
    () => rows.reduce((sum, r) => sum + (Number(r.qty) || 0), 0),
    [rows]
  );

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased">
      <div className="max-w-[1600px] mx-auto px-4 sm:px-6 py-6 space-y-6">
        {/* Hero Header Card */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-cyan-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/angel"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-cyan-200 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Angel Automations
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-11 h-11 rounded-2xl bg-white/10 border border-white/15 flex items-center justify-center">
                  <Package className="w-6 h-6 text-cyan-300" />
                </div>
                <div>
                  <div className="flex items-center gap-2.5">
                    <h1 className="text-xl sm:text-2xl font-extrabold tracking-tight">
                      Angel — Poly, Tag Pin & Gum Tape to G-Format
                    </h1>
                    <span className="hidden sm:inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-cyan-500/20 text-cyan-200 border border-cyan-400/30">
                      <span className="w-1.5 h-1.5 rounded-full bg-emerald-400" />
                      Multi-Sheet Auto-Pricing
                    </span>
                  </div>
                  <p className="text-xs sm:text-sm text-slate-300 mt-0.5">
                    Upload buyer work orders (.xlsx/.xls) — auto-detects Poly Bag, Tag Pin & Gum Tape lines, computes Taka & G prices, and exports 2-sheet G-Format workbooks
                  </p>
                </div>
              </div>
            </div>

            {rows.length > 0 && (
              <div className="flex items-center gap-3 bg-white/10 border border-white/15 rounded-2xl px-4 py-2.5 text-xs">
                <div>
                  <span className="block text-[10px] uppercase tracking-wider text-cyan-200">
                    Total Lines
                  </span>
                  <span className="font-mono font-extrabold text-base">{rows.length}</span>
                </div>
                <div className="h-7 w-px bg-white/15" />
                <div>
                  <span className="block text-[10px] uppercase tracking-wider text-cyan-200">
                    Total Qty
                  </span>
                  <span className="font-mono font-extrabold text-base">
                    {totalQty.toLocaleString()}
                  </span>
                </div>
              </div>
            )}
          </div>
        </div>

        {/* 1. FILE DROPZONE */}
        <section className="bg-white rounded-2xl border border-slate-200/90 border-t-4 border-t-cyan-600 p-5 sm:p-6 shadow-xs space-y-4">
          <div
            role="button"
            tabIndex={0}
            aria-label="Choose work order file"
            onClick={() => fileInputRef.current?.click()}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') {
                e.preventDefault();
                fileInputRef.current?.click();
              }
            }}
            onDragOver={(e) => {
              e.preventDefault();
              setDragOver(true);
            }}
            onDragLeave={() => setDragOver(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragOver(false);
              if (e.dataTransfer?.files?.length) {
                handleFilesLoad(e.dataTransfer.files);
              }
            }}
            className={`border-2 border-dashed rounded-2xl p-8 text-center cursor-pointer transition-all ${
              dragOver
                ? 'border-cyan-600 bg-cyan-50/70'
                : 'border-slate-300 hover:border-cyan-600 bg-slate-50/60'
            }`}
          >
            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls"
              multiple
              hidden
              onChange={(e) => {
                if (e.target.files?.length) {
                  handleFilesLoad(e.target.files);
                }
                e.target.value = '';
              }}
            />
            <div className="w-12 h-12 rounded-2xl bg-white border border-cyan-100 shadow-xs mx-auto mb-3 flex items-center justify-center text-cyan-700">
              <UploadCloud className="w-6 h-6" />
            </div>
            <p className="text-sm font-semibold text-slate-800">
              Drop work order files (<span className="text-cyan-700">.xlsx / .xls</span>) here, or click to choose
            </p>
            <p className="text-xs text-slate-500 mt-1">
              Supports multi-file upload across Poly Bag, Tag Pin, and Gum Tape booking sheets simultaneously
            </p>
          </div>

          {status.text && (
            <div
              role="status"
              aria-live="polite"
              className={`flex items-start gap-2.5 px-4 py-3 rounded-xl text-xs font-medium border ${
                status.type === 'error'
                  ? 'bg-rose-50 text-rose-800 border-rose-200'
                  : status.type === 'success'
                  ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                  : 'bg-slate-100 text-slate-700 border-slate-200'
              }`}
            >
              {status.type === 'error' ? (
                <AlertCircle className="w-4 h-4 text-rose-600 shrink-0 mt-0.5" />
              ) : (
                <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
              )}
              <span>{status.text}</span>
            </div>
          )}

          {tsvText && (
            <div className="space-y-2">
              <div className="flex items-center justify-between">
                <span className="text-xs font-semibold text-slate-600">
                  Fallback TSV Rows (Paste into Excel at cell A1):
                </span>
                <button
                  type="button"
                  onClick={handleCopyTsv}
                  className="inline-flex items-center gap-1.5 px-3 py-1 rounded-lg text-xs font-semibold bg-slate-900 text-white hover:bg-slate-800 transition cursor-pointer"
                >
                  {tsvCopied ? <Check className="w-3.5 h-3.5" /> : <Copy className="w-3.5 h-3.5" />}
                  <span>{tsvCopied ? 'Copied!' : 'Copy TSV'}</span>
                </button>
              </div>
              <textarea
                readOnly
                rows={6}
                value={tsvText}
                className="w-full p-3 rounded-xl font-mono text-xs bg-slate-50 border border-slate-200 focus:outline-none"
              />
            </div>
          )}
        </section>

        {/* 2. CHECK & EXPORT LINES */}
        {rows.length > 0 && (
          <section className="bg-white rounded-2xl border border-slate-200/90 border-t-4 border-t-emerald-600 p-5 sm:p-6 shadow-xs space-y-5">
            <div className="flex flex-wrap items-end justify-between gap-4 pb-4 border-b border-slate-200/80">
              <div className="flex flex-wrap items-end gap-3">
                {activeGroups.includes('poly') && (
                  <>
                    {polySamples.map((item) => (
                      <label
                        key={item.kind}
                        className="flex flex-col gap-1 text-xs font-medium text-slate-600"
                      >
                        <span className="flex items-center gap-1.5">
                          <span
                            className={`px-2 py-0.5 rounded-full text-[10px] font-bold border ${GROUP_META.poly.badgeClass}`}
                          >
                            {item.label}
                          </span>
                          <span>Default sample</span>
                        </span>
                        <input
                          type="text"
                          value={item.sampleNo}
                          placeholder={item.kind === 'gusset' ? 'POLY004706' : 'POLY004705'}
                          onChange={(e) => handleDefaultPolySampleChange(item.kind, e.target.value)}
                          className="w-36 px-3 py-1.5 rounded-xl font-mono text-xs bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-cyan-500/30"
                        />
                      </label>
                    ))}
                    <button
                      type="button"
                      onClick={handleResetDefaultSamples}
                      title="Reset Single & Gusset default sample numbers"
                      className="inline-flex items-center gap-1 px-2.5 py-2 rounded-xl text-xs font-medium text-slate-600 hover:bg-slate-100 border border-slate-200 transition cursor-pointer"
                    >
                      <RotateCcw className="w-3.5 h-3.5" />
                      <span>Reset defaults</span>
                    </button>
                  </>
                )}

                {activeGroups.map((gKey) => {
                  const meta = GROUP_META[gKey];
                  return (
                    <label key={gKey} className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                      <span className="flex items-center gap-1.5">
                        <span className={`px-2 py-0.5 rounded-full text-[10px] font-bold border ${meta.badgeClass}`}>
                          {meta.name}
                        </span>
                        <span>{gKey === 'poly' ? 'Auto-sequence override' : 'First sample no'}</span>
                      </span>
                      <input
                        type="text"
                        value={starts[gKey] || ''}
                        placeholder={gKey === 'poly' ? 'Optional start seed' : meta.placeholder}
                        onChange={(e) => handleStartSeedChange(gKey, e.target.value)}
                        className="w-40 px-3 py-1.5 rounded-xl font-mono text-xs bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-cyan-500/30"
                      />
                    </label>
                  );
                })}

                <button
                  type="button"
                  onClick={handleApplyNumbering}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-slate-100 hover:bg-slate-200/80 text-slate-800 border border-slate-200 transition cursor-pointer"
                >
                  <Hash className="w-3.5 h-3.5 text-cyan-700" />
                  <span>Apply numbering</span>
                </button>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                {activeGroups.map((gKey) => {
                  const meta = GROUP_META[gKey];
                  const count = rows.filter((r) => getRowGroup(r) === gKey).length;
                  return (
                    <button
                      key={gKey}
                      type="button"
                      onClick={() => handleDownloadGroup(gKey)}
                      className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-cyan-700 hover:bg-cyan-800 text-white shadow-xs transition cursor-pointer"
                    >
                      <FileSpreadsheet className="w-3.5 h-3.5" />
                      <span>
                        Download {meta.name} file ({count})
                      </span>
                      <Download className="w-3.5 h-3.5 opacity-80" />
                    </button>
                  );
                })}
              </div>
            </div>

            <div className="overflow-x-auto rounded-xl border border-slate-200">
              <table className="w-full text-left border-collapse text-xs">
                <thead className="bg-slate-50 text-slate-600 uppercase text-[10px] font-bold tracking-wider border-b border-slate-200">
                  <tr>
                    <th className="py-3 px-2.5">Sample no</th>
                    <th className="py-3 px-2.5">Style</th>
                    <th className="py-3 px-2.5">PO (KeyEntry3)</th>
                    <th className="py-3 px-2.5">Destination</th>
                    <th className="py-3 px-2.5">Description</th>
                    <th className="py-3 px-2.5">Type</th>
                    <th className="py-3 px-2.5 text-right">{columnHeaders[0]}</th>
                    <th className="py-3 px-2.5 text-right">{columnHeaders[1]}</th>
                    <th className="py-3 px-2.5 text-right">{columnHeaders[2]}</th>
                    <th className="py-3 px-2.5 text-right">Colors</th>
                    <th className="py-3 px-2.5 text-right">Qty (pc)</th>
                    <th className="py-3 px-2.5 text-right">{columnHeaders[3]}</th>
                    <th className="py-3 px-2.5 text-right">G price</th>
                    <th className="py-3 px-2.5 text-right">Actions</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {rows.map((r, i) => {
                    const taka = computeTakaPrice(r, settings);
                    const gPrice = computeGPrice(r, settings);
                    const hideW = r.kind === 'tag';
                    const hideColors = r.kind === 'tag' || r.kind === 'gum';
                    return (
                      <tr key={i} className="hover:bg-slate-50/80 transition-colors">
                        <td className="py-2 px-2">
                          <input
                            type="text"
                            value={r.sample}
                            onChange={(e) => handleRowFieldChange(i, 'sample', e.target.value)}
                            className="w-28 px-2 py-1 rounded-lg font-mono font-semibold text-cyan-800 bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-cyan-500/30"
                          />
                        </td>
                        <td className="py-2 px-2">
                          <input
                            type="text"
                            value={r.style}
                            onChange={(e) => handleRowFieldChange(i, 'style', e.target.value)}
                            className="w-28 px-2 py-1 rounded-lg font-mono bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-cyan-500/30"
                          />
                        </td>
                        <td className="py-2 px-2">
                          <input
                            type="text"
                            value={r.po}
                            onChange={(e) => handleRowFieldChange(i, 'po', e.target.value)}
                            className="w-28 px-2 py-1 rounded-lg font-mono bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-cyan-500/30"
                          />
                        </td>
                        <td className="py-2 px-2">
                          <input
                            type="text"
                            value={r.dest}
                            onChange={(e) => handleRowFieldChange(i, 'dest', e.target.value)}
                            className="w-28 px-2 py-1 rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-cyan-500/30"
                          />
                        </td>
                        <td className="py-2 px-2">
                          <input
                            type="text"
                            value={r.desc}
                            onChange={(e) => handleRowFieldChange(i, 'desc', e.target.value)}
                            className="w-80 px-2 py-1 rounded-lg font-medium bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-cyan-500/30"
                          />
                        </td>
                        <td className="py-2 px-2">
                          <select
                            value={r.kind}
                            onChange={(e) => handleRowFieldChange(i, 'kind', e.target.value)}
                            className="px-2 py-1 rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none"
                          >
                            <option value="single">Single</option>
                            <option value="gusset">Gusset</option>
                            {r.kind === 'tag' && <option value="tag">Tag pin</option>}
                            {r.kind === 'gum' && <option value="gum">Gum tape</option>}
                          </select>
                        </td>
                        <td className="py-2 px-2 text-right">
                          <input
                            type="number"
                            step="any"
                            value={r.L}
                            onChange={(e) => handleRowFieldChange(i, 'L', e.target.value)}
                            className="w-16 px-2 py-1 rounded-lg text-right font-mono bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none"
                          />
                        </td>
                        <td className="py-2 px-2 text-right">
                          <input
                            type="number"
                            step="any"
                            value={r.G}
                            onChange={(e) => handleRowFieldChange(i, 'G', e.target.value)}
                            className="w-16 px-2 py-1 rounded-lg text-right font-mono bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none"
                          />
                        </td>
                        <td className="py-2 px-2 text-right">
                          {!hideW && (
                            <input
                              type="number"
                              step="any"
                              value={r.W}
                              onChange={(e) => handleRowFieldChange(i, 'W', e.target.value)}
                              className="w-16 px-2 py-1 rounded-lg text-right font-mono bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none"
                            />
                          )}
                        </td>
                        <td className="py-2 px-2 text-right">
                          {!hideColors && (
                            <input
                              type="number"
                              step="1"
                              value={r.colors}
                              onChange={(e) => handleRowFieldChange(i, 'colors', e.target.value)}
                              className="w-14 px-2 py-1 rounded-lg text-right font-mono bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none"
                            />
                          )}
                        </td>
                        <td className="py-2 px-2 text-right">
                          <input
                            type="number"
                            step="1"
                            value={r.qty}
                            onChange={(e) => handleRowFieldChange(i, 'qty', e.target.value)}
                            className={`w-20 px-2 py-1 rounded-lg text-right font-mono border focus:bg-white focus:outline-none ${
                              r.split || !r.qty
                                ? 'bg-amber-50 border-amber-300 text-amber-900 font-bold'
                                : 'bg-slate-50 border-slate-200'
                            }`}
                          />
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono text-slate-700 whitespace-nowrap">
                          {taka.toFixed(2)}
                        </td>
                        <td className="py-2 px-2.5 text-right font-mono font-bold text-emerald-700 whitespace-nowrap">
                          {gPrice.toFixed(4)}
                        </td>
                        <td className="py-2 px-2.5 text-right whitespace-nowrap">
                          <div className="inline-flex items-center gap-1">
                            <button
                              type="button"
                              onClick={() => handleDuplicateRow(i)}
                              className="inline-flex items-center gap-0.5 px-2 py-1 rounded-lg text-[11px] font-semibold bg-slate-100 hover:bg-slate-200 text-cyan-800 transition cursor-pointer"
                              title="Duplicate row for additional size"
                            >
                              <Plus className="w-3 h-3" />
                              <span>size</span>
                            </button>
                            <button
                              type="button"
                              onClick={() => handleDeleteRow(i)}
                              aria-label="Delete line"
                              className="p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>

            <p className="text-xs text-slate-500">
              {hasSplitOrZeroQty && (
                <span className="font-semibold text-amber-700">
                  Some lines come from one cell with several sizes, or have no qty: check the Qty column.{' '}
                </span>
              )}
              <span>
                {rows.length} lines. G price = taka ÷ {settings.div} truncated to 4 decimals (per dozen for poly and tag pin, per roll for gum tape).
              </span>
            </p>
          </section>
        )}

        {/* 3. COLLAPSIBLE PRICE SETTINGS */}
        <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
          <button
            type="button"
            onClick={() => setSettingsOpen((o) => !o)}
            className="w-full px-6 py-4 flex items-center justify-between text-left hover:bg-slate-50/70 transition cursor-pointer"
          >
            <div className="flex items-center gap-2.5">
              <span className="w-8 h-8 rounded-xl bg-slate-100 text-slate-700 flex items-center justify-center">
                <Settings className="w-4 h-4" />
              </span>
              <div>
                <h2 className="text-sm font-bold text-slate-900">
                  Price settings (from your PRICE sheet)
                </h2>
                <p className="text-[11px] text-slate-500">
                  Thickness: {settings.thick} • Rate: {settings.rate} • Divisor: {settings.div}
                </p>
              </div>
            </div>
            {settingsOpen ? (
              <ChevronUp className="w-4 h-4 text-slate-500" />
            ) : (
              <ChevronDown className="w-4 h-4 text-slate-500" />
            )}
          </button>

          {settingsOpen && (
            <div className="px-6 pb-6 pt-2 border-t border-slate-100 space-y-4">
              <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-3">
                {SETTING_LABELS.map((item) => (
                  <label key={item.key} className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                    <span>{item.label}</span>
                    <input
                      type="number"
                      step={item.step}
                      value={settings[item.key]}
                      onChange={(e) => handleSettingChange(item.key, e.target.value)}
                      className="px-3 py-1.5 rounded-xl font-mono text-xs bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-cyan-500/30"
                    />
                  </label>
                ))}
              </div>
              <div className="flex justify-end">
                <button
                  type="button"
                  onClick={handleResetSettings}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium text-slate-600 hover:bg-slate-100 transition cursor-pointer"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Reset to Default Formula Constants</span>
                </button>
              </div>
            </div>
          )}
        </section>
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/angel-poly-tagpin-gumtape'],
};
