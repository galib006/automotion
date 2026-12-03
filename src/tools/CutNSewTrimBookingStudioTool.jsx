import React, { useState, useEffect, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import {
  ArrowLeft,
  Layers,
  Search,
  FilePlus2,
  PlusCircle,
  Sparkles,
  SlidersHorizontal,
  TableProperties,
  Download,
  ChevronDown,
  RotateCcw,
  UploadCloud,
  FolderOpen,
  FileText,
  X,
  Files,
  Tag,
  PackageCheck,
  BadgeDollarSign,
  Calculator,
  Wallet,
  ListOrdered,
  Hash,
  AlertTriangle,
} from 'lucide-react';

// Configure PDF.js worker matching installed pdfjs-dist version
if (typeof window !== 'undefined' && pdfjsLib?.GlobalWorkerOptions) {
  const ver = pdfjsLib.version || '3.11.174';
  const isV4Plus = parseInt(ver.split('.')[0], 10) >= 4;
  pdfjsLib.GlobalWorkerOptions.workerSrc = isV4Plus
    ? `https://unpkg.com/pdfjs-dist@${ver}/build/pdf.worker.min.mjs`
    : `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/${ver}/pdf.worker.min.js`;
}

// =========================================================================
// CONSTANTS, ERP HEADERS & STORAGE HELPERS
// =========================================================================
const HEAD = [
  'CompanyName', 'CustomerName', 'Production', 'BuyerName', 'BrandName',
  'ProductCategoryName', 'ProductSubCategoryName', 'CustomerReferenceNo',
  'SampleName', 'SampleNo',
  ...[1, 2, 3, 4, 5, 6, 7, 8, 9].map((i) => 'KeyEntry' + i),
  'BreakDownQTY', 'Base', 'Price', 'Price',
];

const HEAD2 = [
  'CompanyName', 'CustomerName', 'BuyerName', 'BrandName',
  'ProductCategoryName', 'ProductSubCategoryName', 'CustomerReferenceNo',
  'SampleName', 'Length', 'Height', 'Width', 'MesurmentUnit',
  ...[1, 2, 3, 4, 5, 6, 7, 8, 9].map((i) => 'KeyEntryName' + i),
];

const DEFAULT_CFG = {
  meta: {
    company: '',
    customer: '',
    production: '',
    buyer: '',
    brand: '',
    category: '',
    sub: '',
    refMode: 'blank',
  },
  base: 'PC',
  unit: '/DZ',
  spacer: true,
  wastage: 3,
  roundMode: 'actual', // 'actual' | 'nearest' | 'ceil'
  pfx: { Label: 'PFL', Offset: 'OFF' },
  next: { Label: 1466, Offset: 3109 },
  rules: [
    'swinger | Offset | PAPER SWINGER',
    'swing ticket | Offset | HANGTAG',
    'tissue | Offset | TISSUE PAPER',
    'string | Offset | STRING',
    'sticker | Offset',
    'hangtag | Offset',
    'hang tag | Offset',
    'cord | Offset',
    'label | Label',
  ].join('\n'),
};

const DEFAULT_RATES = {
  'main & size label': 0.095,
  'main label': 0.125,
  'size label': 0.05,
  'care label': 0.10,
  'hang tag t-laundry': 0.14,
  'hangtag': 0.22,
  'hang tag': 0.22,
  'additional tag': 0.10,
  'paper swinger': 0.09,
  'hang tag string': 0.06,
  'string': 0.15,
  'price sticker': 0.03,
  'tissue paper': 0.19,
};

const SIZE_HEADER_RE = /^(xxxs|xxs|xs|s|m|l|xl|xxl|xxxl|2xl|3xl|4xl|5xl|one\s*size|free\s*size|all|\d{2,3}(\/\d{2,3})?)$/i;

const r2 = (n) => Math.round((+n || 0) * 100) / 100;
const fmt = (n) => (+n || 0).toLocaleString(undefined, { minimumFractionDigits: 0, maximumFractionDigits: 2 });

const ld = (k, d) => {
  try {
    const raw = localStorage.getItem(k);
    return raw ? JSON.parse(raw) : d;
  } catch {
    return d;
  }
};

const sv = (k, v) => {
  try {
    localStorage.setItem(k, JSON.stringify(v));
  } catch {
    // ignore storage quota issues
  }
};

const calcRoundedQty = (val, mode = 'actual') => {
  const n = +val || 0;
  if (mode === 'nearest') return Math.round(n);
  if (mode === 'ceil') return Math.ceil(n - 1e-9);
  return r2(n);
};

const parseRules = (rulesStr) =>
  String(rulesStr || '')
    .split('\n')
    .map((l) => l.split('|').map((s) => s.trim()))
    .filter((p) => p[0])
    .map((p) => ({ kw: p[0].toLowerCase(), cat: p[1] || 'Other', disp: p[2] || '' }));

const getPfx = (cfg, c) =>
  cfg.pfx[c] || c.replace(/[^a-z]/gi, '').slice(0, 3).toUpperCase() || 'SMP';

const mkDesc = (name, lines, cat) =>
  lines.length ? `${name} (${lines.join(/label/i.test(cat) ? '\n' : ' ')})` : name;

const groupQty = (g) => g.rows.reduce((s, r) => s + (+r.qty || 0), 0);
const groupAmt = (g, unit) => {
  const p = +g.price || 0;
  return String(unit || '').includes('DZ') ? (groupQty(g) / 12) * p : groupQty(g) * p;
};

// =========================================================================
// MAIN COMPONENT
// =========================================================================
export default function CutNSewTrimBookingStudioTool() {
  const idCounterRef = useRef(0);
  const uid = (p) => `${p}${++idCounterRef.current}`;

  const [cfg, setCfg] = useState(() => {
    const saved = ld('tbs.cfg', {});
    return {
      ...DEFAULT_CFG,
      ...saved,
      meta: { ...DEFAULT_CFG.meta, ...(saved.meta || {}) },
      pfx: { ...DEFAULT_CFG.pfx, ...(saved.pfx || {}) },
      next: { ...DEFAULT_CFG.next, ...(saved.next || {}) },
    };
  });

  const [rates, setRates] = useState(() => ({ ...DEFAULT_RATES, ...ld('tbs.rates', {}) }));
  const [sampleMaster, setSampleMaster] = useState(() => ld('tbs.sampleMaster', {}));

  const [sheets, setSheets] = useState([]);
  const [groups, setGroups] = useState([]);
  const [unmapped, setUnmapped] = useState([]);
  const [edited, setEdited] = useState(() => new Set());
  const [activeSheetId, setActiveSheetId] = useState(null);
  const [colWidths, setColWidths] = useState({});

  const [searchQuery, setSearchQuery] = useState('');
  const [showDemo, setShowDemo] = useState(false);
  const [exportOpen, setExportOpen] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [toastMsg, setToastMsg] = useState('');

  // Modals
  const [settingsOpen, setSettingsOpen] = useState(false);
  const [settingsDraft, setSettingsDraft] = useState(null);

  const [addOpen, setAddOpen] = useState(false);
  const [addDraft, setAddDraft] = useState(null);

  const [confirmState, setConfirmState] = useState({ open: false, title: '', msg: '', onConfirm: null });

  const [mapperOpen, setMapperOpen] = useState(false);
  const [mapperState, setMapperState] = useState({
    sheetIdx: 0,
    headerRow: 0,
    mode: 'vertical',
    colItem: 0,
    colQty: 1,
    colSize: -1,
    colBook: -1,
    colStyle: -1,
    colCombo: -1,
  });

  const fileInputRef = useRef(null);
  const masterInputRef = useRef(null);
  const exportWrapRef = useRef(null);
  const toastTimerRef = useRef(null);

  const toast = (msg) => {
    setToastMsg(msg);
    if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
    toastTimerRef.current = setTimeout(() => setToastMsg(''), 3200);
  };

  useEffect(() => {
    const handleOutsideClick = (e) => {
      if (exportWrapRef.current && !exportWrapRef.current.contains(e.target)) {
        setExportOpen(false);
      }
    };
    document.addEventListener('click', handleOutsideClick);
    return () => document.removeEventListener('click', handleOutsideClick);
  }, []);

  // Derived categories
  const allCats = useMemo(() => {
    const rCats = parseRules(cfg.rules).map((r) => r.cat);
    const gCats = groups.map((g) => g.cat);
    return [...new Set([...rCats, ...gCats, 'Other'])];
  }, [cfg.rules, groups]);

  const activeSheet = useMemo(
    () => sheets.find((s) => s.id === activeSheetId) || sheets[0] || null,
    [sheets, activeSheetId]
  );

  // Rate lookup helper
  const lookupDefaultRate = (name, desc = '', style = '', currentRates = rates) => {
    const n = String(name || '').toLowerCase().trim();
    const d = String(desc || '').toLowerCase();
    const st = String(style || '').toUpperCase();
    const isTL = /\bTL\d/.test(st) || /\bTL\d/.test(String(desc || '').toUpperCase());

    if (currentRates[n] !== undefined && currentRates[n] !== '') return currentRates[n];
    if (/main/.test(n) && /size/.test(n)) return currentRates['main & size label'] ?? 0.095;
    if (/main/.test(n)) return currentRates['main label'] ?? 0.125;
    if (/size/.test(n)) return currentRates['size label'] ?? 0.05;
    if (/care/.test(n)) return currentRates['care label'] ?? 0.10;
    if (/hang\s*tag|swing\s*ticket/.test(n)) {
      return isTL ? (currentRates['hang tag t-laundry'] ?? 0.14) : (currentRates['hangtag'] ?? 0.22);
    }
    if (/swinger|additional/.test(n)) {
      return /swinger/.test(n) ? (currentRates['paper swinger'] ?? 0.09) : (currentRates['additional tag'] ?? 0.10);
    }
    if (/string|cord/.test(n)) {
      return /hang/.test(`${n} ${d}`) ? (currentRates['hang tag string'] ?? 0.06) : (currentRates['string'] ?? 0.15);
    }
    if (/sticker/.test(n)) {
      return isTL ? 0.10 : (currentRates['price sticker'] ?? 0.03);
    }
    if (/tissue/.test(n)) return currentRates['tissue paper'] ?? 0.19;
    return '';
  };

  const allocateNextNo = (cat, workingCfg) => {
    const defaults = { Label: 1466, Offset: 3109 };
    const n = workingCfg.next[cat] || defaults[cat] || 1;
    workingCfg.next[cat] = n + 1;
    return getPfx(workingCfg, cat) + String(n).padStart(6, '0');
  };

  const markEditedKey = (k) => {
    setEdited((prev) => {
      const next = new Set(prev);
      next.add(k);
      return next;
    });
  };

  // =========================================================================
  // 1. UNIVERSAL SMART FILE AUTO-DETECTOR (EXCEL, CSV, TSV, JSON, PDF)
  // =========================================================================
  const detectColumnsSmart = (a, W) => {
    let hr = -1;
    let bestScore = 0;

    for (let r = 0; r < Math.min(a.length, 80); r++) {
      const rowCells = Array.from({ length: W }, (_, c) =>
        String((a[r] || [])[c] ?? '').replace(/\s+/g, ' ').trim().toLowerCase()
      );
      const nonEmpty = rowCells.filter(Boolean);
      if (nonEmpty.length < 3) continue;
      if (nonEmpty.some((x) => /^item\s*name\s*:/.test(x))) continue;

      let score = 0;
      if (
        rowCells.some(
          (x) =>
            /^(items?\s*code|item|description|trim|accessory|material|particulars)$/.test(x) ||
            /items?\s*code|description/.test(x)
        )
      )
        score += 4;
      if (rowCells.some((x) => /^size$/.test(x))) score += 4;
      if (rowCells.some((x) => /qty|quantity|pcs|order|booking|garments/.test(x))) score += 3;
      if (rowCells.some((x) => /style|combo|colou?r|remark/.test(x))) score += 2;
      if (score > bestScore) {
        bestScore = score;
        hr = r;
      }
    }

    const col = {};
    const sizeCols = [];

    if (hr >= 0 && bestScore >= 5) {
      for (let c = 0; c < W; c++) {
        const h = String((a[hr] || [])[c] ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
        const h2 = String((a[hr + 1] || [])[c] ?? '').replace(/\s+/g, ' ').trim().toLowerCase();
        const combined = `${h} ${h2}`.trim();

        if (/^style/.test(h) && col.style == null) col.style = c;
        else if (/combo|colou?r|shade|variant/.test(h) && col.combo == null) col.combo = c;
        else if (
          /item|code|descr|particular|trim|material|product|name/.test(h) &&
          !/style\s*name|item\s*name\s*:/.test(h) &&
          col.item == null
        )
          col.item = c;
        else if (/^size$/.test(h) && col.size == null) col.size = c;
        else if (/remark|note|comment|spec/.test(combined) && col.rem == null) col.rem = c;
        else if (/booking|req|order\s*qty/.test(combined) && col.book == null) col.book = c;
        else if (/qty|quantity|pcs|gmts|garment|count|amount/.test(combined) && col.qty == null) col.qty = c;

        const rawHdr = String((a[hr] || [])[c] ?? '').trim();
        if (rawHdr && SIZE_HEADER_RE.test(rawHdr) && !/^all$/i.test(rawHdr)) {
          sizeCols.push({ c, label: rawHdr });
        }
      }
      if (col.qty == null && col.book != null) {
        col.qty = col.book;
        delete col.book;
      }
    }

    if (sizeCols.length >= 2 && col.item != null) {
      return { hr, col, mode: 'matrix', sizeCols };
    }
    if (col.item != null && col.qty != null) {
      return { hr, col, mode: col.size != null ? 'vertical' : 'nosize', sizeCols: [] };
    }

    for (let r = 0; r < Math.min(a.length, 60); r++) {
      const row = a[r] || [];
      let textCol = -1;
      let numCol = -1;
      let sizeCol = -1;
      for (let c = 0; c < W; c++) {
        const val = String(row[c] ?? '').trim();
        if (!val) continue;
        if (/^(xxs|xs|s|m|l|xl|xxl|2xl|3xl|all)$/i.test(val) && sizeCol < 0) sizeCol = c;
        else if (!isNaN(parseFloat(val)) && isFinite(val) && parseFloat(val) > 0 && numCol < 0) numCol = c;
        else if (
          val.length >= 3 &&
          isNaN(Number(val)) &&
          textCol < 0 &&
          !/^(work order|total|date|po-|style no)/i.test(val)
        )
          textCol = c;
      }
      if (textCol >= 0 && numCol >= 0) {
        const guessedHr = Math.max(0, r - 1);
        return {
          hr: guessedHr,
          col: {
            item: textCol,
            qty: numCol,
            size: sizeCol >= 0 ? sizeCol : null,
            style: textCol > 0 ? 0 : null,
            combo: textCol > 1 ? 1 : null,
          },
          mode: sizeCol >= 0 ? 'vertical' : 'nosize',
          sizeCols: [],
        };
      }
    }
    return null;
  };

  const buildParsedGroupsFromMatrix = (a, raw, fname, sname, col, hr, mode, sizeCols, currentCfg = cfg, currentMaster = sampleMaster, currentRates = rates) => {
    const T = (r, c) => (c == null || c < 0 ? '' : String((a[r] || [])[c] ?? '').replace(/\s+/g, ' ').trim());

    [col.size, col.qty, col.book].forEach((c) => {
      if (c != null && c >= 0) {
        for (let r = 0; r < a.length; r++) {
          if (a[r]) a[r][c] = (raw[r] || [])[c];
        }
      }
    });

    const metaTexts = [];
    for (let r = 0; r <= Math.max(0, hr); r++) {
      (a[r] || []).forEach((v) => {
        if (v !== '' && v != null) metaTexts.push(String(v).trim());
      });
    }
    const extractMeta = (re) => {
      const hit = metaTexts.find((t) => re.test(t));
      return hit ? hit.replace(re, '').trim() : '';
    };

    const sh = {
      id: uid('s'),
      file: fname,
      name: sname,
      po: metaTexts.find((t) => /^PO[\s-]?\d+/i.test(t)) || sname,
      style: extractMeta(/^style\s*no\s*:?/i),
      styleName: extractMeta(/^style\s*name\s*:?/i),
      date: extractMeta(/^date\s*:?\s*-?/i),
      wastage: currentCfg.wastage,
      roundMode: currentCfg.roundMode,
    };

    const activeRules = parseRules(currentCfg.rules);
    let detectedWastage = null;
    let currentGroup = null;
    const parsedGroups = [];
    const startRow = hr >= 0 ? hr + 1 : 0;

    for (let r = startRow; r < a.length; r++) {
      const firstCell = T(r, 0).toLowerCase();
      const itemCellRaw = col.item != null && col.item >= 0 ? String((a[r] || [])[col.item] ?? '').trim() : '';
      if (/^(grand\s*)?total\b/.test(firstCell) || /^(grand\s*)?total\b/i.test(itemCellRaw)) continue;
      if (/^(style|garments\s*qty|booking\s*qty|items?\s*code)$/i.test(itemCellRaw)) continue;

      if (mode === 'matrix') {
        if (!itemCellRaw) continue;
        const rowSizes = [];
        sizeCols.forEach((sc) => {
          const q = parseFloat((a[r] || [])[sc.c]);
          if (q > 0) rowSizes.push({ id: uid('r'), size: sc.label, base: q, qty: 0 });
        });
        if (!rowSizes.length) continue;

        const lines = itemCellRaw.split('\n').map((s) => s.trim()).filter(Boolean);
        const rem = col.rem != null && col.rem >= 0 ? String((a[r] || [])[col.rem] ?? '').trim() : '';
        const joined = lines.join(' ');
        const remFirstLine = (rem.split('\n')[0] || '').trim();
        const matchedRule = activeRules.find((x) => `${joined} ${rem}`.toLowerCase().includes(x.kw));

        let name;
        let descLines = lines;
        if (lines.length === 1 && joined.length <= 32 && !/\d/.test(joined)) {
          name = joined;
          descLines = [];
        } else {
          name =
            remFirstLine && remFirstLine.length <= 26
              ? remFirstLine
              : (matchedRule && matchedRule.disp) || lines[0] || 'Item';
        }

        const cat = matchedRule ? matchedRule.cat : 'Other';
        const styleVal = col.style != null && col.style >= 0 ? String((a[r] || [])[col.style] ?? '').trim() : sh.style;
        const comboVal = col.combo != null && col.combo >= 0 ? T(r, col.combo) : 'All';
        const descVal = mkDesc(name, descLines, cat);
        const masterMatch =
          currentMaster[`${name.toLowerCase()}|${comboVal.toLowerCase()}`] || currentMaster[name.toLowerCase()];

        parsedGroups.push({
          id: uid('g'),
          sid: sh.id,
          cat,
          name,
          style: styleVal,
          combo: comboVal || 'All',
          desc: descVal,
          sample: masterMatch?.sample || '',
          price:
            masterMatch?.price !== undefined && masterMatch?.price !== ''
              ? masterMatch.price
              : lookupDefaultRate(name, descVal, styleVal, currentRates),
          rows: rowSizes,
        });
        continue;
      }

      const size = mode === 'nosize' ? 'All' : T(r, col.size) || 'All';
      const q = parseFloat((a[r] || [])[col.qty]);
      const b = col.book != null && col.book >= 0 ? parseFloat((a[r] || [])[col.book]) : NaN;
      const effectiveBase = q > 0 ? q : b > 0 ? b : NaN;
      if (!(effectiveBase > 0)) continue;

      if (detectedWastage === null && b > 0 && q > 0) {
        detectedWastage = r2((b / q - 1) * 100);
      }

      const rawItem = col.item != null && col.item >= 0 ? String((raw[r] || [])[col.item] ?? '').trim() : '';
      const rawCombo = col.combo != null && col.combo >= 0 ? String((raw[r] || [])[col.combo] ?? '').trim() : '';

      if (!currentGroup || rawItem || rawCombo) {
        const lines = itemCellRaw.split('\n').map((s) => s.trim()).filter(Boolean);
        const rem = col.rem != null && col.rem >= 0 ? String((a[r] || [])[col.rem] ?? '').trim() : '';
        const joined = lines.join(' ');
        const remFirstLine = (rem.split('\n')[0] || '').trim();
        const matchedRule = activeRules.find((x) => `${joined} ${rem}`.toLowerCase().includes(x.kw));

        let name;
        let descLines = lines;
        if (lines.length === 1 && joined.length <= 32 && !/\d/.test(joined)) {
          name = joined;
          descLines = [];
        } else {
          name =
            remFirstLine && remFirstLine.length <= 26
              ? remFirstLine
              : (matchedRule && matchedRule.disp) || lines[0] || 'Item';
        }

        const cat = matchedRule ? matchedRule.cat : 'Other';
        const styleVal = col.style != null && col.style >= 0 ? String((a[r] || [])[col.style] ?? '').trim() : sh.style;
        const comboVal = col.combo != null && col.combo >= 0 ? T(r, col.combo) : 'All';
        const descVal = mkDesc(name, descLines, cat);
        const masterMatch =
          currentMaster[`${name.toLowerCase()}|${comboVal.toLowerCase()}`] || currentMaster[name.toLowerCase()];

        currentGroup = {
          id: uid('g'),
          sid: sh.id,
          cat,
          name: name || 'Item',
          style: styleVal,
          combo: comboVal || 'All',
          desc: descVal,
          sample: masterMatch?.sample || '',
          price:
            masterMatch?.price !== undefined && masterMatch?.price !== ''
              ? masterMatch.price
              : lookupDefaultRate(name, descVal, styleVal, currentRates),
          rows: [],
        };
        parsedGroups.push(currentGroup);
      }

      currentGroup.rows.push({
        id: uid('r'),
        size,
        base: effectiveBase,
        qty: 0,
      });
    }

    if (detectedWastage !== null && detectedWastage >= 0 && detectedWastage <= 100) {
      sh.wastage = detectedWastage;
    }
    parsedGroups.forEach((g) =>
      g.rows.forEach((x) => {
        x.qty = calcRoundedQty(x.base * (1 + sh.wastage / 100), sh.roundMode);
      })
    );
    return { sh, groups: parsedGroups };
  };

  const parseMatrixSheet = (merged, raw, fname, sname) => {
    const W = Math.max(0, ...merged.map((r) => r.length));
    if (!W || !merged.length) return null;
    const detected = detectColumnsSmart(merged, W);
    if (!detected) return null;
    return buildParsedGroupsFromMatrix(merged, raw, fname, sname, detected.col, detected.hr, detected.mode, detected.sizeCols);
  };

  const parseExcelWorksheet = (ws, fname, sname) => {
    const a = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', raw: true, blankrows: true });
    const raw = a.map((r) => r.slice());
    (ws['!merges'] || []).forEach((m) => {
      const v = (a[m.s.r] || [])[m.s.c];
      for (let r = m.s.r; r <= m.e.r; r++) {
        a[r] = a[r] || [];
        for (let c = m.s.c; c <= m.e.c; c++) {
          if (r !== m.s.r || c !== m.s.c) a[r][c] = v;
        }
      }
    });
    const parsed = parseMatrixSheet(a, raw, fname, sname);
    return { parsed, merged: a, raw };
  };

  const extractPdfMatrix = async (file) => {
    const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
    const matrix = [];

    for (let p = 1; p <= pdf.numPages; p++) {
      const page = await pdf.getPage(p);
      const content = await page.getTextContent();
      const items = content.items
        .map((it) => ({
          str: String(it.str || '').trim(),
          x: Math.round(it.transform[4]),
          y: Math.round(it.transform[5]),
        }))
        .filter((it) => it.str);

      items.sort((a, b) => b.y - a.y || a.x - b.x);
      const rowBuckets = [];
      items.forEach((it) => {
        const bucket = rowBuckets.find((b) => Math.abs(b.y - it.y) <= 5);
        if (bucket) bucket.cells.push(it);
        else rowBuckets.push({ y: it.y, cells: [it] });
      });

      rowBuckets.forEach((b) => {
        b.cells.sort((a, b2) => a.x - b2.x);
        matrix.push(b.cells.map((c) => c.str));
      });
    }
    return matrix;
  };

  const loadFiles = async (fileList) => {
    const files = [...fileList];
    if (!files.length) return;

    let loadedCount = 0;
    const newSheets = [];
    const newGroups = [];
    const unmappedAdded = [];
    const workingCfg = {
      ...cfg,
      pfx: { ...cfg.pfx },
      next: { ...cfg.next },
    };

    for (const f of files) {
      const ext = f.name.split('.').pop().toLowerCase();
      try {
        if (ext === 'pdf') {
          const matrix = await extractPdfMatrix(f);
          const raw = matrix.map((r) => r.slice());
          const parsed = parseMatrixSheet(matrix, raw, f.name, 'PDF Page 1');
          if (parsed && parsed.groups.length) {
            newSheets.push(parsed.sh);
            parsed.groups.forEach((g) => {
              if (!g.sample) g.sample = allocateNextNo(g.cat, workingCfg);
              newGroups.push(g);
            });
            loadedCount++;
          } else if (matrix.length) {
            unmappedAdded.push({ file: f.name, name: 'PDF Extract', merged: matrix, raw });
          }
        } else if (ext === 'json') {
          const json = JSON.parse(await f.text());
          const arr = Array.isArray(json) ? json : json.items || json.data || [];
          if (arr.length) {
            const keys = Object.keys(arr[0]);
            const matrix = [keys, ...arr.map((obj) => keys.map((k) => obj[k] ?? ''))];
            const raw = matrix.map((r) => r.slice());
            const parsed = parseMatrixSheet(matrix, raw, f.name, 'JSON Data');
            if (parsed && parsed.groups.length) {
              newSheets.push(parsed.sh);
              parsed.groups.forEach((g) => {
                if (!g.sample) g.sample = allocateNextNo(g.cat, workingCfg);
                newGroups.push(g);
              });
              loadedCount++;
            } else {
              unmappedAdded.push({ file: f.name, name: 'JSON Data', merged: matrix, raw });
            }
          }
        } else {
          const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
          wb.SheetNames.forEach((nm) => {
            const { parsed, merged, raw } = parseExcelWorksheet(wb.Sheets[nm], f.name, nm);
            if (parsed && parsed.groups.length) {
              newSheets.push(parsed.sh);
              parsed.groups.forEach((g) => {
                if (!g.sample) g.sample = allocateNextNo(g.cat, workingCfg);
                newGroups.push(g);
              });
              loadedCount++;
            } else if (merged.some((r) => r.some((c) => String(c ?? '').trim() !== ''))) {
              unmappedAdded.push({ file: f.name, name: nm, merged, raw });
            }
          });
        }
      } catch (err) {
        console.error(err);
        toast(`Error reading ${f.name}: ${err.message}`);
      }
    }

    setCfg(workingCfg);
    sv('tbs.cfg', workingCfg);

    if (newSheets.length) {
      setSheets((prev) => [...prev, ...newSheets]);
      setGroups((prev) => [...prev, ...newGroups]);
      setActiveSheetId(newSheets[0].id);
    }
    if (unmappedAdded.length) {
      setUnmapped((prev) => [...prev, ...unmappedAdded]);
    }

    if (loadedCount > 0) {
      toast(
        `${loadedCount} sheet${loadedCount > 1 ? 's' : ''} auto-detected & loaded` +
          (unmappedAdded.length ? ` · ${unmappedAdded.length} custom sheet(s) ready for manual mapping` : '')
      );
    } else if (unmappedAdded.length > 0) {
      openUnmappedMapper(unmappedAdded[0], 0);
      toast('Custom layout detected — please confirm columns below');
    } else {
      toast('No readable rows found in the uploaded file.');
    }
  };

  // Sample / Price Master Upload
  const handleSampleMasterUpload = async (e) => {
    const files = [...(e.target.files || [])];
    e.target.value = '';
    if (!files.length) return;

    let learned = 0;
    const nextMaster = { ...sampleMaster };
    const nextRates = { ...rates };

    for (const f of files) {
      try {
        const wb = XLSX.read(await f.arrayBuffer(), { type: 'array' });
        wb.SheetNames.forEach((nm) => {
          const rows = XLSX.utils.sheet_to_json(wb.Sheets[nm], { header: 1, defval: '', raw: true });
          if (rows.length < 2) return;
          const hdr = rows[0].map((x) => String(x ?? '').trim().toLowerCase());
          const idxSample = hdr.findIndex((h) => /sampleno|sample\s*no/.test(h));
          const idxCombo = hdr.findIndex((h) => /keyentry2|combo|colou?r/.test(h));
          const idxDesc = hdr.findIndex((h) => /keyentry9|desc|item/.test(h));
          const idxPrice = hdr.findIndex((h) => /^price$/.test(h));

          const iSmp = idxSample >= 0 ? idxSample : 9;
          const iCombo = idxCombo >= 0 ? idxCombo : 11;
          const iDesc = idxDesc >= 0 ? idxDesc : 18;
          const iPrice = idxPrice >= 0 ? idxPrice : 21;

          for (let r = 1; r < rows.length; r++) {
            const smp = String(rows[r][iSmp] ?? '').trim();
            const desc = String(rows[r][iDesc] ?? '').trim();
            const combo = String(rows[r][iCombo] ?? '').trim();
            const pr = parseFloat(rows[r][iPrice]);
            if (!smp && isNaN(pr)) continue;
            const baseItem = desc.split('(')[0].trim().toLowerCase();
            const key = `${baseItem}|${combo.toLowerCase()}`;
            nextMaster[key] = { sample: smp, price: isNaN(pr) ? '' : pr };
            if (!nextMaster[baseItem]) nextMaster[baseItem] = { sample: smp, price: isNaN(pr) ? '' : pr };
            if (!isNaN(pr) && baseItem) nextRates[baseItem] = pr;
            learned++;
          }
        });
      } catch (err) {
        console.error(err);
      }
    }

    setSampleMaster(nextMaster);
    setRates(nextRates);
    sv('tbs.sampleMaster', nextMaster);
    sv('tbs.rates', nextRates);

    let updated = 0;
    setGroups((prev) =>
      prev.map((g) => {
        const k1 = `${g.name.toLowerCase()}|${g.combo.toLowerCase()}`;
        const k2 = g.name.toLowerCase();
        const match = nextMaster[k1] || nextMaster[k2];
        if (!match) return g;
        updated++;
        return {
          ...g,
          sample: match.sample && !edited.has(`g:${g.id}:sample`) ? match.sample : g.sample,
          price: match.price !== '' && !edited.has(`g:${g.id}:price`) ? match.price : g.price,
        };
      })
    );

    toast(`Learned ${learned} master entries · Updated ${updated} items`);
  };

  // Sample Demo Excel Download
  const downloadDemoSampleXlsx = () => {
    const demoRows = [
      ['WORK ORDER'],
      ['STYLE NO: 1F233561R2'],
      ['DATE: -25-Nov-2026'],
      ['STYLE NAME: NC EARVIN'],
      ['PO-181455'],
      ['ITEM NAME: LABEL, HANG TAG & BARCODE STICKER BOOKING'],
      ['STYLE', 'GARMENTS COMBO', 'ITEMS CODE', 'SIZE', 'GARMENTS QTY', 'BOOKING QTY (Pcs)', 'Ref Pic', 'Remarks'],
      ['1F233561R2  NC EARVIN', 'Sky Captain Navy', 'NC001-02\n(TROUSER)\nHIGH DEFINITION WOVEN MITER LABEL\nWITH WOVEN SIZE PIP', 'S', 172, 177.16, '5.7 CMS', 'Main Label'],
      ['', '', '', 'M', 344, 354.32, '', ''],
      ['', '', '', 'L', 344, 354.32, '', ''],
      ['', '', '', 'XL', 172, 177.16, '', ''],
      ['1F233561R2  NC EARVIN', 'Grey', 'NC001-02\n(TROUSER)\nHIGH DEFINITION WOVEN MITER LABEL\nWITH WOVEN SIZE PIP', 'S', 172, 177.16, '5.7 CMS', 'Main Label'],
      ['', '', '', 'M', 344, 354.32, '', ''],
      ['', '', '', 'L', 344, 354.32, '', ''],
      ['', '', '', 'XL', 172, 177.16, '', ''],
      ['1F233561R2  NC EARVIN', 'Nomad Sand', 'NC001-02\n(TROUSER)\nHIGH DEFINITION WOVEN MITER LABEL\nWITH WOVEN SIZE PIP', 'S', 172, 177.16, '5.7 CMS', 'Main Label'],
      ['', '', '', 'M', 344, 354.32, '', ''],
      ['', '', '', 'L', 344, 354.32, '', ''],
      ['', '', '', 'XL', 172, 177.16, '', ''],
      ['1F233561R2  NC EARVIN', 'Sky Captain Navy', 'NC001-60 SIZE PIP', 'S', 172, 177.16, '5MM', 'Size Label'],
      ['', '', '', 'M', 344, 354.32, '', ''],
      ['', '', '', 'L', 344, 354.32, '', ''],
      ['', '', '', 'XL', 172, 177.16, '', ''],
      ['1F233561R2  NC EARVIN', 'All', 'NC001-55 "LINEN RICH" ADDITIONAL\nPAPER SWINGER', 'All', 3096, 3188.88, '', ''],
      ['1F233561R2  NC EARVIN', 'All', 'Care Label', 'All', 3096, 3188.88, '', 'Satin Printed Label\n70%CHINESE COTTON 30%LINEN'],
      ['1F233561R2  NC EARVIN', 'All', 'NC001-01 - NEW VERSION\nMAIN SWING TICKET', 'All', 3096, 3188.88, '', 'HANGTAG'],
      ['1F233561R2  NC EARVIN', 'Sky Captain Navy', 'Price sticker', 'S', 172, 177.16, '43MM', ''],
      ['', '', '', 'M', 344, 354.32, '', ''],
      ['', '', '', 'L', 344, 354.32, '', ''],
      ['', '', '', 'XL', 172, 177.16, '', ''],
      ['1F233561R2  NC EARVIN', 'All', 'NC001-30 PRINTED TISSUE PAPER\nSIZE TO BE 41.5 X 33.5 CM', 'All', 3096, 3188.88, '', ''],
      ['1F233561R2  NC EARVIN', 'All', '1MM COATED STRING\nCOL 2', 'All', 3096, 3188.88, '', ''],
      ['TOTAL', '', '', '', '', 19133.28, '', ''],
    ];
    const ws = XLSX.utils.aoa_to_sheet(demoRows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'PO-181455');
    XLSX.writeFile(wb, 'Sample_Buyer_Booking_PO-181455.xlsx');
    toast('Downloaded Sample_Buyer_Booking_PO-181455.xlsx');
  };

  // =========================================================================
  // 2. ERP 2-SHEET EXPORT (MATCHING G-LABEL & G-OFFSET EXACTLY)
  // =========================================================================
  const buildExportRows = (gs) => {
    const m = cfg.meta;
    const out = [];
    gs.forEach((g) => {
      const sh = sheets.find((s) => s.id === g.sid);
      const poVal = g.po !== undefined && g.po !== '' ? g.po : sh?.po || '';
      g.rows.forEach((r) => {
        out.push([
          m.company,
          m.customer,
          m.production,
          m.buyer,
          m.brand,
          m.category,
          m.sub,
          m.refMode === 'po' ? poVal : '',
          '',
          g.sample,
          g.style,
          g.combo,
          poVal,
          '',
          '',
          r.size,
          '',
          '',
          g.desc,
          +r.qty || 0,
          cfg.base,
          g.price === '' ? '' : +g.price,
          cfg.unit,
        ]);
      });
    });
    return out;
  };

  const exportExcelFile = (gs, baseName) => {
    if (!gs.length) return;
    const prefixedName = /^G-\s*/i.test(baseName) ? baseName : `G- ${baseName}`;
    const sheet1Data = [HEAD];
    if (cfg.spacer) sheet1Data.push(HEAD.map(() => ''));
    sheet1Data.push(...buildExportRows(gs));

    const ws1 = XLSX.utils.aoa_to_sheet(sheet1Data);
    ws1['!cols'] = HEAD.map((_, i) => ({
      wch: i === 18 ? 60 : [10, 18, 19].includes(i) ? 18 : i === 9 ? 13 : 14,
    }));

    const ws2 = XLSX.utils.aoa_to_sheet([HEAD2]);
    ws2['!cols'] = HEAD2.map(() => ({ wch: 16 }));

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, ws2, 'Sheet2');
    XLSX.writeFile(wb, `${prefixedName.replace(/[\\/:*?"<>|]/g, '_')}.xlsx`);
  };

  const doExport = (scope, a, b) => {
    setExportOpen(false);
    let jobs = [];
    const gs = (sid, c) => groups.filter((g) => g.sid === sid && (!c || g.cat === c));

    if (scope === 'item') {
      const item = groups.find((g) => g.id === a);
      if (item) jobs = [[[item], `G- ${item.sample}_${item.name}`]];
    } else if (scope === 'sheet') {
      const targetSh = sheets.find((s) => s.id === a);
      jobs = [[gs(a, b), `G- ${b}_${targetSh?.po || 'Sheet'}`]];
    } else if (scope === 'all') {
      jobs = [[groups.filter((g) => g.cat === a), `G- ${a}_All_Sheets`]];
    } else {
      sheets.forEach((s) => allCats.forEach((c) => jobs.push([gs(s.id, c), `G- ${c}_${s.po}`])));
    }

    jobs = jobs.filter((j) => j[0].length);
    if (!jobs.length) {
      toast('No items available for this export option.');
      return;
    }
    jobs.forEach((j, idx) => setTimeout(() => exportExcelFile(...j), idx * 320));
    toast(`Exporting ${jobs.length} ERP file${jobs.length > 1 ? 's' : ''}...`);
  };

  // =========================================================================
  // 3. INLINE EDITING, SEQUENCING & REACTIVE SYNC HANDLERS
  // =========================================================================
  const updateGroupField = (gid, field, val) => {
    markEditedKey(`g:${gid}:${field}`);

    if (field === 'sample') {
      const g = groups.find((x) => x.id === gid);
      if (g) {
        const m = String(val || '').trim().match(/^([A-Za-z_-]+)(\d+)$/);
        if (m) {
          const num = parseInt(m[2], 10);
          if (!isNaN(num)) {
            const updatedCfg = {
              ...cfg,
              pfx: { ...cfg.pfx, [g.cat]: m[1] },
              next: { ...cfg.next, [g.cat]: Math.max(cfg.next[g.cat] || 1, num + 1) },
            };
            setCfg(updatedCfg);
            sv('tbs.cfg', updatedCfg);
          }
        }
      }
    }

    if (field === 'cat') {
      const g = groups.find((x) => x.id === gid);
      if (g && !edited.has(`g:${gid}:sample`) && g.sample.startsWith(getPfx(cfg, g.cat))) {
        const workingCfg = { ...cfg, pfx: { ...cfg.pfx }, next: { ...cfg.next } };
        const newSample = allocateNextNo(val, workingCfg);
        setCfg(workingCfg);
        sv('tbs.cfg', workingCfg);
        setGroups((prev) =>
          prev.map((x) => (x.id === gid ? { ...x, cat: val, sample: newSample } : x))
        );
        return;
      }
    }

    if (field === 'move') {
      if (!val) return;
      setGroups((prev) => prev.map((x) => (x.id === gid ? { ...x, sid: val } : x)));
      setActiveSheetId(val);
      toast('Item moved to target sheet');
      return;
    }

    setGroups((prev) =>
      prev.map((g) => {
        if (g.id !== gid) return g;
        if (field === 'price') {
          const parsedPrice = val === '' ? '' : Math.max(0, +val) || 0;
          if (parsedPrice !== '') {
            const nextRates = { ...rates, [g.name.toLowerCase()]: parsedPrice };
            setRates(nextRates);
            sv('tbs.rates', nextRates);
          }
          return { ...g, price: parsedPrice };
        }
        if (field === 'name') {
          const nextDesc = g.desc.startsWith(g.name) ? val + g.desc.slice(g.name.length) : g.desc;
          const autoRate = lookupDefaultRate(val, nextDesc, g.style);
          return {
            ...g,
            name: val,
            desc: nextDesc,
            price: autoRate !== '' && g.price === '' ? autoRate : g.price,
          };
        }
        return { ...g, [field]: val };
      })
    );
  };

  const updateRowField = (gid, rid, field, val) => {
    markEditedKey(`r:${gid}:${rid}:${field}`);
    setGroups((prev) =>
      prev.map((g) => {
        if (g.id !== gid) return g;
        const sh = sheets.find((s) => s.id === g.sid);
        return {
          ...g,
          rows: g.rows.map((r) => {
            if (r.id !== rid) return r;
            if (field === 'base') {
              const baseVal = +val || 0;
              markEditedKey(`r:${gid}:${rid}:qty`);
              return {
                ...r,
                base: baseVal,
                qty: calcRoundedQty(
                  baseVal * (1 + (sh?.wastage ?? cfg.wastage) / 100),
                  sh?.roundMode || cfg.roundMode
                ),
              };
            }
            if (field === 'qty') {
              return { ...r, qty: +val || 0 };
            }
            return { ...r, size: val };
          }),
        };
      })
    );
  };

  const redistributeGroupQty = (gid, targetTotalStr) => {
    const targetTotal = +targetTotalStr || 0;
    markEditedKey(`c:${gid}:qty`);
    setGroups((prev) =>
      prev.map((g) => {
        if (g.id !== gid || !g.rows.length) return g;
        const currentTotal = groupQty(g);
        return {
          ...g,
          rows: g.rows.map((r) => ({
            ...r,
            qty: r2(currentTotal > 0 ? (r.qty * targetTotal) / currentTotal : targetTotal / g.rows.length),
          })),
        };
      })
    );
  };

  const updateSheetMeta = (sid, field, val) => {
    markEditedKey(`m:${sid}:${field}`);
    const targetSheet = sheets.find((s) => s.id === sid);
    if (!targetSheet) return;

    if (field === 'wastage') {
      const wVal = +val || 0;
      setSheets((prev) => prev.map((s) => (s.id === sid ? { ...s, wastage: wVal } : s)));
      setGroups((prev) =>
        prev.map((g) =>
          g.sid !== sid
            ? g
            : {
                ...g,
                rows: g.rows.map((r) => ({
                  ...r,
                  qty: calcRoundedQty(r.base * (1 + wVal / 100), targetSheet.roundMode || cfg.roundMode),
                })),
              }
        )
      );
      toast(`Recalculated booking quantities with ${wVal}% wastage`);
      return;
    }

    if (field === 'roundMode') {
      const updatedCfg = { ...cfg, roundMode: val };
      setCfg(updatedCfg);
      sv('tbs.cfg', updatedCfg);
      setSheets((prev) => prev.map((s) => (s.id === sid ? { ...s, roundMode: val } : s)));
      setGroups((prev) =>
        prev.map((g) =>
          g.sid !== sid
            ? g
            : {
                ...g,
                rows: g.rows.map((r) => ({
                  ...r,
                  qty: calcRoundedQty(r.base * (1 + targetSheet.wastage / 100), val),
                })),
              }
        )
      );
      toast(
        `Number format updated: ${
          val === 'nearest' ? 'Nearest Whole' : val === 'ceil' ? 'Round Up' : 'Actual Decimal'
        }`
      );
      return;
    }

    if (field === 'po') {
      const oldPo = targetSheet.po;
      setGroups((prev) =>
        prev.map((g) =>
          g.sid === sid && (g.po === undefined || g.po === oldPo) ? { ...g, po: val } : g
        )
      );
    }

    setSheets((prev) => prev.map((s) => (s.id === sid ? { ...s, [field]: val } : s)));
  };

  const autoSequenceSheetSamples = (sid) => {
    const sheetGroups = groups.filter((g) => g.sid === sid);
    const byCat = {};
    sheetGroups.forEach((g) => {
      (byCat[g.cat] = byCat[g.cat] || []).push(g);
    });

    const workingCfg = { ...cfg, pfx: { ...cfg.pfx }, next: { ...cfg.next } };
    const sampleMap = {};
    const newlyEdited = new Set(edited);

    Object.entries(byCat).forEach(([cat, list]) => {
      if (!list.length) return;
      const first = String(list[0].sample || '').trim();
      const match = first.match(/^([A-Za-z_-]*)(\d+)$/);
      const prefix = match ? match[1] : getPfx(workingCfg, cat);
      const padLen = match ? match[2].length : 6;
      let num = match ? parseInt(match[2], 10) : workingCfg.next[cat] || 1;

      list.forEach((g) => {
        sampleMap[g.id] = prefix + String(num).padStart(padLen, '0');
        newlyEdited.add(`g:${g.id}:sample`);
        num++;
      });
      workingCfg.pfx[cat] = prefix;
      workingCfg.next[cat] = num;
    });

    setCfg(workingCfg);
    sv('tbs.cfg', workingCfg);
    setEdited(newlyEdited);
    setGroups((prev) => prev.map((g) => (sampleMap[g.id] ? { ...g, sample: sampleMap[g.id] } : g)));
    toast('Sequential Sample Nos updated without duplicates!');
  };

  const applySavedSampleSeries = (sid) => {
    let offNum = 3109;
    let pflNum = 1466;
    const sampleMap = {};
    const newlyEdited = new Set(edited);

    groups
      .filter((g) => g.sid === sid)
      .forEach((g) => {
        if (g.cat === 'Offset') {
          sampleMap[g.id] = 'OFF' + String(offNum++).padStart(6, '0');
          newlyEdited.add(`g:${g.id}:sample`);
        } else if (g.cat === 'Label') {
          sampleMap[g.id] = 'PFL' + String(pflNum++).padStart(6, '0');
          newlyEdited.add(`g:${g.id}:sample`);
        }
      });

    const updatedCfg = {
      ...cfg,
      pfx: { ...cfg.pfx, Offset: 'OFF', Label: 'PFL' },
      next: { ...cfg.next, Offset: offNum, Label: pflNum },
    };
    setCfg(updatedCfg);
    sv('tbs.cfg', updatedCfg);
    setEdited(newlyEdited);
    setGroups((prev) => prev.map((g) => (sampleMap[g.id] ? { ...g, sample: sampleMap[g.id] } : g)));
    toast('Continued from your last Sample Series (OFF003109+ & PFL001466+)');
  };

  const addSizeRow = (gid) => {
    setGroups((prev) =>
      prev.map((g) =>
        g.id === gid ? { ...g, rows: [...g.rows, { id: uid('r'), size: '', base: 0, qty: 0 }] } : g
      )
    );
  };

  const deleteSizeRow = (gid, rid) => {
    setGroups((prev) =>
      prev
        .map((g) => (g.id === gid ? { ...g, rows: g.rows.filter((r) => r.id !== rid) } : g))
        .filter((g) => g.rows.length > 0)
    );
  };

  const deleteItemGroup = (gid) => {
    setGroups((prev) => prev.filter((g) => g.id !== gid));
    toast('Item removed');
  };

  const confirmRemoveSheet = (sid) => {
    const target = sheets.find((s) => s.id === sid);
    setConfirmState({
      open: true,
      title: 'Remove Sheet',
      msg: `Remove "${target?.po || 'this sheet'}" from the workspace?`,
      onConfirm: () => {
        setGroups((prev) => prev.filter((g) => g.sid !== sid));
        setSheets((prev) => {
          const remaining = prev.filter((x) => x.id !== sid);
          setActiveSheetId(remaining[0]?.id || null);
          return remaining;
        });
        setConfirmState((prev) => ({ ...prev, open: false }));
        toast('Sheet removed');
      },
    });
  };

  const openResetConfirmModal = () => {
    setConfirmState({
      open: true,
      title: 'Reset Workspace',
      msg: 'Clear all uploaded files and return to the upload screen?',
      onConfirm: () => {
        setSheets([]);
        setGroups([]);
        setUnmapped([]);
        setEdited(new Set());
        setActiveSheetId(null);
        setConfirmState((prev) => ({ ...prev, open: false }));
        toast('Workspace cleared');
      },
    });
  };

  // =========================================================================
  // 4. COLUMN MAPPER MODAL HELPERS
  // =========================================================================
  const openUnmappedMapper = (specificItem = null, idx = 0) => {
    const item = specificItem || unmapped[idx];
    if (!item) {
      toast('All uploaded sheets were already detected!');
      return;
    }
    const rows = item.merged;
    const maxCols = Math.max(1, ...rows.map((r) => r.length));
    const firstNonEmpty = rows.findIndex((r) => r.filter((x) => String(x ?? '').trim()).length >= 2);
    setMapperState({
      sheetIdx: idx,
      headerRow: firstNonEmpty >= 0 ? firstNonEmpty : 0,
      mode: 'vertical',
      colItem: 0,
      colQty: maxCols > 1 ? 1 : 0,
      colSize: -1,
      colBook: -1,
      colStyle: -1,
      colCombo: -1,
    });
    setMapperOpen(true);
  };

  const handleMapperSheetChange = (newIdx) => {
    const item = unmapped[newIdx];
    if (!item) return;
    const rows = item.merged;
    const maxCols = Math.max(1, ...rows.map((r) => r.length));
    const firstNonEmpty = rows.findIndex((r) => r.filter((x) => String(x ?? '').trim()).length >= 2);
    setMapperState({
      sheetIdx: newIdx,
      headerRow: firstNonEmpty >= 0 ? firstNonEmpty : 0,
      mode: 'vertical',
      colItem: 0,
      colQty: maxCols > 1 ? 1 : 0,
      colSize: -1,
      colBook: -1,
      colStyle: -1,
      colCombo: -1,
    });
  };

  const applyCustomColumnMapping = () => {
    const item = unmapped[mapperState.sheetIdx];
    if (!item) return;

    const col = {
      item: +mapperState.colItem,
      qty: +mapperState.colQty,
      size: +mapperState.colSize,
      book: +mapperState.colBook,
      style: +mapperState.colStyle,
      combo: +mapperState.colCombo,
    };

    const sizeCols = [];
    if (mapperState.mode === 'matrix') {
      const hdrRow = item.merged[mapperState.headerRow] || [];
      hdrRow.forEach((val, c) => {
        const lbl = String(val ?? '').trim();
        if (lbl && c !== col.item && c !== col.style && c !== col.combo && SIZE_HEADER_RE.test(lbl)) {
          sizeCols.push({ c, label: lbl });
        }
      });
    }

    const res = buildParsedGroupsFromMatrix(
      item.merged.map((r) => r.slice()),
      item.raw.map((r) => r.slice()),
      item.file,
      item.name,
      col,
      +mapperState.headerRow,
      mapperState.mode,
      sizeCols
    );

    if (!res || !res.groups.length) {
      toast('No valid item + quantity rows found with those columns. Adjust column selection and try again.');
      return;
    }

    const workingCfg = { ...cfg, pfx: { ...cfg.pfx }, next: { ...cfg.next } };
    res.groups.forEach((g) => {
      g.sample = allocateNextNo(g.cat, workingCfg);
    });
    setCfg(workingCfg);
    sv('tbs.cfg', workingCfg);

    setSheets((prev) => [...prev, res.sh]);
    setGroups((prev) => [...prev, ...res.groups]);
    setActiveSheetId(res.sh.id);

    const nextUnmapped = unmapped.filter((_, i) => i !== mapperState.sheetIdx);
    setUnmapped(nextUnmapped);
    if (nextUnmapped.length) {
      handleMapperSheetChange(0);
    } else {
      setMapperOpen(false);
    }
    toast(`Imported ${res.groups.length} items from ${item.name}`);
  };

  // =========================================================================
  // 5. ADD ITEM MODAL & SETTINGS MODAL HANDLERS
  // =========================================================================
  const openAddItemModal = () => {
    const defaultStyle =
      groups.find((g) => g.sid === activeSheet?.id)?.style || activeSheet?.style || '';
    setAddDraft({
      target: activeSheet?.id || '__NEW__',
      newFile: 'Manual_Booking.xlsx',
      newPo: '',
      cat: allCats[0] || 'Label',
      name: '',
      style: defaultStyle,
      combo: 'All',
      price: '',
      spec: '',
      sizes: 'S 100\nM 200\nL 200\nXL 100',
    });
    setAddOpen(true);
  };

  const submitAddItemForm = (e) => {
    e.preventDefault();
    if (!addDraft) return;

    let targetSh = sheets.find((s) => s.id === addDraft.target);
    let createdNewSheet = false;

    if (addDraft.target === '__NEW__' || !targetSh) {
      const po = (addDraft.newPo || '').trim() || `PO-NEW-${sheets.length + 1}`;
      const file = (addDraft.newFile || '').trim() || 'Manual_Booking.xlsx';
      targetSh = {
        id: uid('s'),
        file,
        name: po,
        po,
        style: addDraft.style || '',
        styleName: '',
        date: '',
        wastage: cfg.wastage,
        roundMode: cfg.roundMode,
      };
      createdNewSheet = true;
    }

    const cat = (addDraft.cat || '').trim() || 'Other';
    const name = (addDraft.name || '').trim();
    const spec = (addDraft.spec || '').trim();
    const priceStr = String(addDraft.price ?? '').trim();
    const price = priceStr === '' ? lookupDefaultRate(name, spec, addDraft.style || '') : +priceStr || 0;

    const rows = (addDraft.sizes || '')
      .split('\n')
      .map((l) => l.trim())
      .filter(Boolean)
      .map((l) => {
        const m = l.match(/^(.*?)[\s,:=]+([\d.]+)$/);
        const base = m ? +m[2] : 0;
        return {
          id: uid('r'),
          size: m ? m[1] : l,
          base,
          qty: calcRoundedQty(base * (1 + targetSh.wastage / 100), targetSh.roundMode || cfg.roundMode),
        };
      });

    const workingCfg = { ...cfg, pfx: { ...cfg.pfx }, next: { ...cfg.next } };
    const sample = allocateNextNo(cat, workingCfg);
    setCfg(workingCfg);
    sv('tbs.cfg', workingCfg);

    const newGroup = {
      id: uid('g'),
      sid: targetSh.id,
      cat,
      name,
      style: addDraft.style || '',
      combo: addDraft.combo || 'All',
      desc: mkDesc(name, spec ? [spec] : [], cat),
      sample,
      price,
      rows: rows.length ? rows : [{ id: uid('r'), size: 'All', base: 0, qty: 0 }],
    };

    if (createdNewSheet) {
      setSheets((prev) => [...prev, targetSh]);
    }
    setGroups((prev) => [...prev, newGroup]);
    setActiveSheetId(targetSh.id);
    setAddOpen(false);
    toast(`Added "${name}" to ${targetSh.po}`);
  };

  const openSettingsModal = () => {
    setSettingsDraft({
      meta: { ...cfg.meta },
      base: cfg.base,
      unit: cfg.unit,
      wastage: cfg.wastage,
      spacer: cfg.spacer ? '1' : '0',
      rules: cfg.rules,
      cats: allCats.map((c) => ({
        cat: c,
        pfx: getPfx(cfg, c),
        next: cfg.next[c] || 1,
      })),
    });
    setSettingsOpen(true);
  };

  const saveSettingsForm = (e) => {
    e.preventDefault();
    if (!settingsDraft) return;
    const nextPfx = { ...cfg.pfx };
    const nextNum = { ...cfg.next };
    settingsDraft.cats.forEach((cObj) => {
      nextPfx[cObj.cat] = (cObj.pfx || '').trim() || getPfx(cfg, cObj.cat);
      nextNum[cObj.cat] = +cObj.next || 1;
    });

    const updatedCfg = {
      ...cfg,
      meta: { ...settingsDraft.meta },
      base: settingsDraft.base || 'PC',
      unit: settingsDraft.unit || '/DZ',
      wastage: +settingsDraft.wastage || 0,
      spacer: settingsDraft.spacer === '1',
      rules: settingsDraft.rules || '',
      pfx: nextPfx,
      next: nextNum,
    };
    setCfg(updatedCfg);
    sv('tbs.cfg', updatedCfg);
    setSettingsOpen(false);
    toast('ERP Settings saved');
  };

  // =========================================================================
  // 6. KPI CALCULATIONS, DUPLICATE SAMPLE CHECK & RESIZABLE HEADER HELPER
  // =========================================================================
  const kpi = useMemo(() => {
    const priced = groups.filter((g) => g.price !== '' && +g.price > 0);
    const avgPrice = priced.length
      ? priced.reduce((s, g) => s + (+g.price || 0), 0) / priced.length
      : 0;
    const allAmt = groups.reduce((s, g) => s + groupAmt(g, cfg.unit), 0);

    const activeGroups = activeSheet ? groups.filter((g) => g.sid === activeSheet.id) : [];
    const sheetQty = activeGroups.reduce((s, g) => s + groupQty(g), 0);
    const sheetAmt = activeGroups.reduce((s, g) => s + groupAmt(g, cfg.unit), 0);

    return {
      sheetsCount: sheets.length,
      itemsCount: groups.length,
      avgPrice,
      allAmt,
      sheetQty,
      sheetAmt,
    };
  }, [sheets, groups, activeSheet, cfg.unit]);

  const sampleCounts = useMemo(() => {
    const counts = {};
    groups.forEach((g) => {
      const smp = String(g.sample || '').trim().toUpperCase();
      if (!smp) return;
      const key = `${g.sid}|${g.cat}|${smp}`;
      counts[key] = (counts[key] || 0) + 1;
    });
    return counts;
  }, [groups]);

  const isDuplicateSample = (g) => {
    const smp = String(g.sample || '').trim().toUpperCase();
    return !!smp && (sampleCounts[`${g.sid}|${g.cat}|${smp}`] || 0) > 1;
  };

  const startResizeColumn = (e, tableKey, colIndex, defaultWidth) => {
    e.preventDefault();
    const startX = e.clientX;
    const currentWidths = colWidths[tableKey] || [];
    const startW = currentWidths[colIndex] || defaultWidth;

    const onPointerMove = (moveEv) => {
      const newW = Math.max(48, startW + moveEv.clientX - startX);
      setColWidths((prev) => {
        const nextArr = [...(prev[tableKey] || [])];
        nextArr[colIndex] = newW;
        return { ...prev, [tableKey]: nextArr };
      });
    };

    const onPointerUp = () => {
      window.removeEventListener('pointermove', onPointerMove);
      window.removeEventListener('pointerup', onPointerUp);
    };

    window.addEventListener('pointermove', onPointerMove);
    window.addEventListener('pointerup', onPointerUp);
  };

  const getColStyle = (tableKey, colIndex, defaultWidth) => {
    const w = colWidths[tableKey]?.[colIndex] || defaultWidth;
    return { width: `${w}px`, minWidth: `${w}px` };
  };

  const getTableTotalWidth = (tableKey, cols) => {
    const saved = colWidths[tableKey] || [];
    return cols.reduce((sum, c, idx) => sum + (saved[idx] || c[1]), 0);
  };

  // Filtered groups for active sheet
  const activeSheetGroups = useMemo(() => {
    if (!activeSheet) return [];
    const q = searchQuery.toLowerCase().trim();
    return groups
      .filter((g) => g.sid === activeSheet.id)
      .filter((g) => {
        if (!q) return true;
        const hay = `${g.sample} ${g.name} ${g.combo} ${g.style} ${g.po || activeSheet.po || ''} ${g.desc} ${g.cat}`.toLowerCase();
        return hay.includes(q);
      })
      .sort((a, b) => allCats.indexOf(a.cat) - allCats.indexOf(b.cat));
  }, [groups, activeSheet, searchQuery, allCats]);

  const activeSheetCats = useMemo(() => {
    if (!activeSheet) return [];
    return [...new Set(groups.filter((g) => g.sid === activeSheet.id).map((g) => g.cat))];
  }, [groups, activeSheet]);

  const inputBaseClass = (k, extra = '', isDup = false) => {
    const isEd = edited.has(k);
    let stateCls = 'bg-transparent border-transparent hover:border-slate-300 hover:bg-white focus:border-indigo-600 focus:bg-white focus:ring-2 focus:ring-indigo-500/20';
    if (isDup) {
      stateCls = 'border-red-500 bg-red-50 text-red-700 font-semibold';
    } else if (isEd) {
      stateCls = 'border-amber-500 bg-amber-100/80 text-amber-900 hover:border-amber-600 focus:border-amber-600';
    }
    return `w-full min-w-0 border rounded-md px-2 py-1 text-xs outline-none transition ${stateCls} ${extra}`;
  };

  // =========================================================================
  // RENDER
  // =========================================================================
  return (
    <div
      className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased flex flex-col"
      onDragOver={(e) => {
        e.preventDefault();
        setIsDragging(true);
      }}
      onDragEnter={(e) => {
        e.preventDefault();
        setIsDragging(true);
      }}
      onDragLeave={(e) => {
        e.preventDefault();
        if (e.currentTarget === e.target) setIsDragging(false);
      }}
      onDrop={(e) => {
        e.preventDefault();
        setIsDragging(false);
        if (e.dataTransfer?.files?.length) {
          loadFiles(e.dataTransfer.files);
        }
      }}
    >
      {/* Hidden File Inputs */}
      <input
        ref={fileInputRef}
        type="file"
        accept=".xlsx,.xls,.xlsm,.xlsb,.ods,.csv,.tsv,.txt,.json,.pdf"
        multiple
        className="hidden"
        onChange={(e) => {
          if (e.target.files?.length) loadFiles(e.target.files);
          e.target.value = '';
        }}
      />
      <input
        ref={masterInputRef}
        type="file"
        accept=".xlsx,.xls,.xlsm,.csv"
        multiple
        className="hidden"
        onChange={handleSampleMasterUpload}
      />

      {/* Rate Presets Datalist */}
      <datalist id="rate-presets">
        <option value="0.125">Main Label (0.125)</option>
        <option value="0.095">Main &amp; Size Label (0.095)</option>
        <option value="0.05">Size Label (0.05)</option>
        <option value="0.10">Care Label / Additional Tag / Sticker TL (0.10)</option>
        <option value="0.22">Hang Tag (0.22)</option>
        <option value="0.14">Hang Tag T-Laundry (0.14)</option>
        <option value="0.09">Additional Tag / Swinger (0.09)</option>
        <option value="0.06">Hang Tag String (0.06)</option>
        <option value="0.15">String (0.15)</option>
        <option value="0.03">Price Sticker (0.03)</option>
        <option value="0.19">Tissue Paper (0.19)</option>
      </datalist>

      {/* Main Container */}
      <div className="w-full max-w-[1540px] mx-auto px-4 sm:px-6 py-5 space-y-5 flex-1 flex flex-col">
        {/* AutoWeb Pro Hero Header Card */}
        <header className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/cut-n-sew"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-200 hover:text-white transition"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                <span>Back to Cut N Sew</span>
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-2xl bg-indigo-500/20 border border-indigo-400/30 text-indigo-300 flex items-center justify-center">
                  <Layers className="w-5 h-5" />
                </div>
                <div>
                  <h1 className="text-xl sm:text-2xl font-bold tracking-tight text-white">
                    Trim Booking Studio
                  </h1>
                  <p className="text-xs sm:text-sm text-slate-300">
                    Garments Trims, Label (PFL) &amp; Offset (OFF) 2-Sheet ERP Automation
                  </p>
                </div>
              </div>
            </div>

            {/* Workspace Toolbar Actions */}
            {sheets.length > 0 && (
              <div className="flex items-center gap-2 flex-wrap">
                <div className="relative">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Search sample, item, colour..."
                    className="pl-8 pr-3 py-1.5 text-xs bg-white/10 border border-white/15 text-white placeholder:text-slate-400 rounded-xl focus:outline-none focus:bg-white focus:text-slate-900 focus:placeholder:text-slate-400 w-44 sm:w-56 transition"
                  />
                </div>

                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium bg-white/10 hover:bg-white/20 border border-white/15 text-white transition"
                >
                  <FilePlus2 className="w-3.5 h-3.5 text-indigo-300" />
                  <span>+ Add File(s)</span>
                </button>

                <button
                  type="button"
                  onClick={openAddItemModal}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium bg-white/10 hover:bg-white/20 border border-white/15 text-white transition"
                >
                  <PlusCircle className="w-3.5 h-3.5 text-emerald-300" />
                  <span>+ Add Item</span>
                </button>

                <button
                  type="button"
                  onClick={() => masterInputRef.current?.click()}
                  title="Upload G-Label / G-Offset reference files to auto-fill Sample Nos & Prices"
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium bg-emerald-500/20 hover:bg-emerald-500/30 border border-emerald-400/30 text-emerald-200 transition"
                >
                  <Sparkles className="w-3.5 h-3.5 text-emerald-300" />
                  <span>Load Sample/Price Master</span>
                </button>

                <button
                  type="button"
                  onClick={openSettingsModal}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium bg-white/10 hover:bg-white/20 border border-white/15 text-white transition"
                >
                  <SlidersHorizontal className="w-3.5 h-3.5 text-slate-300" />
                  <span>Settings</span>
                </button>

                {unmapped.length > 0 && (
                  <button
                    type="button"
                    onClick={() => openUnmappedMapper(unmapped[0], 0)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-amber-500 hover:bg-amber-600 text-slate-950 transition"
                  >
                    <TableProperties className="w-3.5 h-3.5" />
                    <span>
                      Map {unmapped.length} Custom Sheet{unmapped.length > 1 ? 's' : ''}
                    </span>
                  </button>
                )}

                {/* Export Dropdown */}
                <div className="relative" ref={exportWrapRef}>
                  <button
                    type="button"
                    onClick={(e) => {
                      e.stopPropagation();
                      setExportOpen((o) => !o);
                    }}
                    className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs transition"
                  >
                    <Download className="w-3.5 h-3.5" />
                    <span>Export ERP</span>
                    <ChevronDown className="w-3.5 h-3.5" />
                  </button>

                  {exportOpen && activeSheet && (
                    <div className="absolute right-0 mt-2 w-64 bg-white border border-slate-200 rounded-xl shadow-xl py-1.5 z-40 text-slate-800">
                      <div className="px-3 py-1.5 text-[10px] font-bold uppercase tracking-wider text-slate-400">
                        Active Sheet ({activeSheet.po})
                      </div>
                      {activeSheetCats.map((c) => (
                        <button
                          key={`exp-sheet-${c}`}
                          type="button"
                          onClick={() => doExport('sheet', activeSheet.id, c)}
                          className="w-full text-left px-3 py-2 text-xs font-medium text-slate-700 hover:bg-indigo-50 hover:text-indigo-700 flex items-center justify-between"
                        >
                          <span>
                            Export G- {c} ({activeSheet.po})
                          </span>
                          <span className="text-[10px] text-slate-400">.xlsx</span>
                        </button>
                      ))}
                      <div className="my-1 border-t border-slate-100" />
                      <div className="px-3 py-1.5 text-[10px] font-bold uppercase tracking-wider text-slate-400">
                        All Sheets Combined
                      </div>
                      {allCats
                        .filter((c) => groups.some((g) => g.cat === c))
                        .map((c) => (
                          <button
                            key={`exp-all-${c}`}
                            type="button"
                            onClick={() => doExport('all', c)}
                            className="w-full text-left px-3 py-2 text-xs font-medium text-slate-700 hover:bg-indigo-50 hover:text-indigo-700 flex items-center justify-between"
                          >
                            <span>All G- {c} Items</span>
                            <span className="text-[10px] text-slate-400">.xlsx</span>
                          </button>
                        ))}
                      <div className="my-1 border-t border-slate-100" />
                      <button
                        type="button"
                        onClick={() => doExport('every')}
                        className="w-full text-left px-3 py-2 text-xs font-semibold text-indigo-600 hover:bg-indigo-50 flex items-center justify-between"
                      >
                        <span>Batch Export All Sheets (Separate)</span>
                        <Files className="w-3.5 h-3.5" />
                      </button>
                    </div>
                  )}
                </div>

                <button
                  type="button"
                  onClick={openResetConfirmModal}
                  title="Reset workspace"
                  className="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-xl text-xs font-medium text-slate-300 hover:text-rose-200 hover:bg-rose-500/20 transition"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span className="hidden sm:inline">Reset</span>
                </button>
              </div>
            )}
          </div>
        </header>

        {/* ================================================================= */}
        {/* STATE 1: CLEAN UPLOAD-FIRST DROPZONE + SAMPLE PDF DEMO            */}
        {/* ================================================================= */}
        {sheets.length === 0 ? (
          <main className="flex-1 flex flex-col items-center justify-center py-6 space-y-6">
            <div
              onClick={() => fileInputRef.current?.click()}
              className={`w-full max-w-2xl bg-white rounded-3xl border-2 border-dashed p-8 sm:p-10 text-center cursor-pointer transition shadow-xs group ${
                isDragging
                  ? 'border-indigo-500 bg-indigo-50/40'
                  : 'border-slate-300 hover:border-indigo-500 hover:bg-indigo-50/30'
              }`}
            >
              <div className="w-14 h-14 rounded-2xl bg-indigo-50 text-indigo-600 group-hover:bg-indigo-600 group-hover:text-white flex items-center justify-center mx-auto transition">
                <UploadCloud className="w-7 h-7" />
              </div>
              <h2 className="mt-4 text-xl font-bold text-slate-900">
                Upload Any Buyer Trims / Label File
              </h2>
              <p className="mt-1.5 text-xs sm:text-sm text-slate-500 max-w-md mx-auto leading-relaxed">
                Drop <strong className="text-slate-700">any buyer format</strong> (vertical size rows,
                horizontal S&ndash;XXL size matrix, CSV, or PDF work order). Every sheet is
                auto-detected, classified into <strong className="text-slate-700">Label (PFL)</strong>{' '}
                and <strong className="text-slate-700">Offset (OFF)</strong>, and ready to edit &amp;
                export.
              </p>
              <div className="mt-5 flex flex-wrap items-center justify-center gap-2.5">
                <span className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-indigo-600 group-hover:bg-indigo-700 text-white text-sm font-semibold shadow-xs transition">
                  <FolderOpen className="w-4 h-4" />
                  <span>Choose Buyer File(s)</span>
                </span>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    setShowDemo((prev) => !prev);
                  }}
                  className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 hover:border-indigo-400 text-sm font-semibold shadow-2xs transition"
                >
                  <FileText className="w-4 h-4 text-amber-600" />
                  <span>{showDemo ? 'Hide Sample PDF Demo' : 'View Sample PDF Demo'}</span>
                </button>
              </div>
              <p className="mt-3.5 text-xs text-slate-400">
                Supports <span className="font-mono text-slate-500">.xlsx</span> &bull;{' '}
                <span className="font-mono text-slate-500">.xls</span> &bull;{' '}
                <span className="font-mono text-slate-500">.csv</span> &bull;{' '}
                <span className="font-mono text-slate-500">.tsv</span> &bull;{' '}
                <span className="font-mono text-slate-500">.pdf</span> &bull;{' '}
                <span className="font-mono text-slate-500">.json</span> &bull; Custom Column Mapper
              </p>
            </div>

            {/* Collapsible Direct PDF Document View */}
            {showDemo && (
              <section className="w-full max-w-5xl bg-slate-200/80 border border-slate-300 rounded-2xl shadow-sm overflow-hidden">
                <div className="px-4 py-2.5 bg-slate-800 text-white flex flex-wrap items-center justify-between gap-2">
                  <div className="flex items-center gap-2">
                    <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-amber-300">
                      <FileText className="w-4 h-4" />
                      sample.pdf (Page 1 of 1 &bull; Demo Preview Only)
                    </span>
                    <span className="text-[11px] text-slate-400 hidden sm:inline">
                      &mdash; Reference layout for buyer work order
                    </span>
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={downloadDemoSampleXlsx}
                      className="inline-flex items-center gap-1.5 px-3 py-1 rounded-lg text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white transition"
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>Download Sample .xlsx</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => setShowDemo(false)}
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-medium bg-white/10 hover:bg-rose-500/80 text-white transition"
                    >
                      <X className="w-3.5 h-3.5" />
                      <span>Close</span>
                    </button>
                  </div>
                </div>

                <div className="p-3 sm:p-6 overflow-x-auto">
                  <div className="min-w-[820px] max-w-4xl mx-auto bg-white text-slate-900 border border-slate-300 shadow-md p-5 sm:p-7 text-[11px] leading-snug">
                    <div className="grid grid-cols-2 gap-4 pb-2.5 border-b-2 border-slate-900 font-bold text-xs">
                      <div className="space-y-0.5">
                        <div>
                          STYLE NO: <span className="font-mono">1F233561R2</span>
                        </div>
                        <div>
                          STYLE NAME: <span className="font-mono">NC EARVIN</span>
                        </div>
                        <div>ITEM NAME: LABEL, HANG TAG &amp; BARCODE STICKER BOOKING</div>
                      </div>
                      <div className="text-right space-y-0.5">
                        <div>
                          DATE: <span className="font-mono">-25-Nov-2026</span>
                        </div>
                        <div className="text-sm tracking-wide">PO-181455</div>
                        <div className="text-slate-700">WORK ORDER</div>
                      </div>
                    </div>

                    <table className="w-full border-collapse border border-slate-800 mt-3 text-[10.5px] tabular-nums">
                      <thead>
                        <tr className="bg-slate-100 text-slate-900 font-bold text-center">
                          <th rowSpan={2} className="border border-slate-800 px-2 py-1.5 w-28">
                            STYLE
                          </th>
                          <th rowSpan={2} className="border border-slate-800 px-2 py-1.5 w-28">
                            GARMENTS COMBO
                          </th>
                          <th rowSpan={2} className="border border-slate-800 px-2 py-1.5 w-44">
                            ITEMS CODE
                          </th>
                          <th rowSpan={2} className="border border-slate-800 px-1.5 py-1.5 w-12">
                            SIZE
                          </th>
                          <th colSpan={2} className="border border-slate-800 px-2 py-1">
                            SIZE WISE QTY
                          </th>
                          <th rowSpan={2} className="border border-slate-800 px-2 py-1.5 w-28">
                            Ref Pic
                          </th>
                          <th rowSpan={2} className="border border-slate-800 px-2 py-1.5 w-32">
                            Remarks
                          </th>
                        </tr>
                        <tr className="bg-slate-100 text-slate-900 font-bold text-center">
                          <th className="border border-slate-800 px-1.5 py-1 w-20">GARMENTS QTY</th>
                          <th className="border border-slate-800 px-1.5 py-1 w-20">
                            BOOKING QTY (Pcs)
                          </th>
                        </tr>
                      </thead>
                      <tbody>
                        {['Sky Captain Navy', 'Grey', 'Nomad Sand'].map((combo) => (
                          <React.Fragment key={combo}>
                            <tr>
                              <td
                                rowSpan={5}
                                className="border border-slate-800 px-2 py-1 text-center font-semibold align-middle"
                              >
                                1F233561R2
                                <br />
                                NC EARVIN
                              </td>
                              <td
                                rowSpan={5}
                                className="border border-slate-800 px-2 py-1 text-center align-middle"
                              >
                                {combo}
                              </td>
                              <td rowSpan={5} className="border border-slate-800 px-2 py-1 align-middle">
                                <div className="font-bold">NC001-02</div>
                                <div>(TROUSER)</div>
                                <div>HIGH DEFINITION WOVEN MITER LABEL WITH WOVEN SIZE DID</div>
                              </td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-center">S</td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-right">172</td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-right">177</td>
                              <td
                                rowSpan={5}
                                className="border border-slate-800 px-2 py-1 text-center align-middle text-[10px]"
                              >
                                5.7 CMS
                                <br />
                                0.6 CM SEAM ALLOWANCE
                                <br />
                                NINES 1.7 CMS
                              </td>
                              <td
                                rowSpan={5}
                                className="border border-slate-800 px-2 py-1 text-center font-medium align-middle"
                              >
                                Main Label
                              </td>
                            </tr>
                            <tr>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-center">M</td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-right">344</td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-right">354</td>
                            </tr>
                            <tr>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-center">L</td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-right">344</td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-right">354</td>
                            </tr>
                            <tr>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-center">XL</td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-right">172</td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-right">177</td>
                            </tr>
                            <tr>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-center">2XL</td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-right">172</td>
                              <td className="border border-slate-800 px-1.5 py-0.5 text-right">0</td>
                            </tr>
                          </React.Fragment>
                        ))}
                        <tr>
                          <td className="border border-slate-800 px-2 py-1 text-center font-semibold">
                            1F233561R2 NC EARVIN
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center">
                            Sky Captain Navy / Grey / Nomad Sand
                          </td>
                          <td className="border border-slate-800 px-2 py-1 font-semibold">
                            NC001-60 SIZE PIP
                          </td>
                          <td className="border border-slate-800 px-1.5 py-1 text-center">S&ndash;2XL</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,612</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,186</td>
                          <td className="border border-slate-800 px-2 py-1 text-center text-[10px]">
                            5MM / 10MM / 32W
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center font-medium">
                            Size Label
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-slate-800 px-2 py-1 text-center font-semibold">
                            1F233561R2 NC EARVIN
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center">All</td>
                          <td className="border border-slate-800 px-2 py-1 font-semibold">
                            NC001-55 &ldquo;LINEN RICH&rdquo; ADDITIONAL PAPER SWINGER
                          </td>
                          <td className="border border-slate-800 px-1.5 py-1 text-center">All</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,096</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,189</td>
                          <td className="border border-slate-800 px-2 py-1 text-center text-[10px]">
                            LINE / NINES
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center">
                            Paper Swinger
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-slate-800 px-2 py-1 text-center font-semibold">
                            1F233561R2 NC EARVIN
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center">All</td>
                          <td className="border border-slate-800 px-2 py-1 font-semibold">Care Label</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-center">All</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,096</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,189</td>
                          <td className="border border-slate-800 px-2 py-1 text-center text-[10px]">
                            NINES
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center">
                            Satin Printed Label
                            <br />
                            70% CHINESE COTTON 30% LINEN
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-slate-800 px-2 py-1 text-center font-semibold">
                            1F233561R2 NC EARVIN
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center">All</td>
                          <td className="border border-slate-800 px-2 py-1 font-semibold">
                            NC001-01-NEW VERSION MAIN SWING TICKET
                          </td>
                          <td className="border border-slate-800 px-1.5 py-1 text-center">All</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,096</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,189</td>
                          <td className="border border-slate-800 px-2 py-1 text-center text-[10px]">
                            NINES
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center font-medium">
                            HANGTAG
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-slate-800 px-2 py-1 text-center font-semibold">
                            1F233561R2 NC EARVIN
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center">
                            Sky Captain Navy / Grey / Nomad Sand
                          </td>
                          <td className="border border-slate-800 px-2 py-1 font-semibold">
                            Price sticker
                          </td>
                          <td className="border border-slate-800 px-1.5 py-1 text-center">S&ndash;2XL</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,612</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,186</td>
                          <td className="border border-slate-800 px-2 py-1 text-center text-[10px]">
                            43MM / 20.5MM
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center">
                            Price Sticker
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-slate-800 px-2 py-1 text-center font-semibold">
                            1F233561R2 NC EARVIN
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center">All</td>
                          <td className="border border-slate-800 px-2 py-1 font-semibold">
                            NC001-30 PRINTED TISSUE PAPER (41.5 X 33.5 CM)
                          </td>
                          <td className="border border-slate-800 px-1.5 py-1 text-center">All</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,096</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,189</td>
                          <td className="border border-slate-800 px-2 py-1 text-center">&mdash;</td>
                          <td className="border border-slate-800 px-2 py-1 text-center">
                            Tissue Paper
                          </td>
                        </tr>
                        <tr>
                          <td className="border border-slate-800 px-2 py-1 text-center font-semibold">
                            1F233561R2 NC EARVIN
                          </td>
                          <td className="border border-slate-800 px-2 py-1 text-center">All</td>
                          <td className="border border-slate-800 px-2 py-1 font-semibold">
                            1MM COATED STRING COL 2
                          </td>
                          <td className="border border-slate-800 px-1.5 py-1 text-center">All</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,096</td>
                          <td className="border border-slate-800 px-1.5 py-1 text-right">3,189</td>
                          <td className="border border-slate-800 px-2 py-1 text-center">&mdash;</td>
                          <td className="border border-slate-800 px-2 py-1 text-center">String</td>
                        </tr>
                      </tbody>
                      <tfoot>
                        <tr className="bg-slate-100 font-bold text-slate-900">
                          <td colSpan={3} className="border border-slate-800 px-2 py-1.5">
                            LAYOUT STATUS
                          </td>
                          <td colSpan={2} className="border border-slate-800 px-2 py-1.5 text-right">
                            TOTAL
                          </td>
                          <td className="border border-slate-800 px-1.5 py-1.5 text-right">25,511</td>
                          <td colSpan={2} className="border border-slate-800 px-2 py-1.5" />
                        </tr>
                      </tfoot>
                    </table>

                    <div className="mt-3 pt-2 border-t border-slate-300 text-[10.5px]">
                      <span className="font-bold">COMMENTS:</span> Please follow approval layout by mail
                      before production.
                    </div>
                  </div>
                </div>
              </section>
            )}
          </main>
        ) : (
          /* ================================================================= */
          /* STATE 2: INTERACTIVE ERP WORKSPACE                                */
          /* ================================================================= */
          <main className="space-y-5">
            {/* Top KPI Summary Strip */}
            <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3">
              <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                    Detected Sheets
                  </span>
                  <Files className="w-3.5 h-3.5 text-slate-400" />
                </div>
                <div className="mt-1.5 text-xl font-bold text-slate-900 font-mono">
                  {fmt(kpi.sheetsCount)}
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                    Unique Items
                  </span>
                  <Tag className="w-3.5 h-3.5 text-indigo-400" />
                </div>
                <div className="mt-1.5 text-xl font-bold text-slate-900 font-mono">
                  {fmt(kpi.itemsCount)}
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                    Sheet Booking Qty
                  </span>
                  <PackageCheck className="w-3.5 h-3.5 text-sky-500" />
                </div>
                <div className="mt-1.5 text-xl font-bold text-slate-900 font-mono">
                  {fmt(kpi.sheetQty)}
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                    Avg. Unit Price
                  </span>
                  <BadgeDollarSign className="w-3.5 h-3.5 text-amber-500" />
                </div>
                <div className="mt-1.5 text-xl font-bold text-slate-900 font-mono">
                  {fmt(kpi.avgPrice)}
                </div>
              </div>

              <div className="bg-indigo-50/60 rounded-2xl border border-indigo-200/80 p-4 shadow-xs">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-semibold text-indigo-600 uppercase tracking-wider">
                    Sheet Value ($)
                  </span>
                  <Calculator className="w-3.5 h-3.5 text-indigo-600" />
                </div>
                <div className="mt-1.5 text-xl font-bold text-indigo-700 font-mono">
                  {fmt(kpi.sheetAmt)}
                </div>
              </div>

              <div className="bg-emerald-50/60 rounded-2xl border border-emerald-200/80 p-4 shadow-xs">
                <div className="flex items-center justify-between">
                  <span className="text-[11px] font-semibold text-emerald-700 uppercase tracking-wider">
                    All Sheets Total ($)
                  </span>
                  <Wallet className="w-3.5 h-3.5 text-emerald-600" />
                </div>
                <div className="mt-1.5 text-xl font-bold text-emerald-700 font-mono">
                  {fmt(kpi.allAmt)}
                </div>
              </div>
            </div>

            {/* Multi-File / Multi-Sheet Tabs */}
            <div className="flex items-center gap-2 overflow-x-auto pb-1">
              {sheets.map((x) => {
                const isActive = x.id === activeSheet?.id;
                return (
                  <div
                    key={x.id}
                    onClick={() => setActiveSheetId(x.id)}
                    className={`inline-flex items-center gap-2 px-3.5 py-2 rounded-xl border text-xs font-semibold cursor-pointer whitespace-nowrap transition ${
                      isActive
                        ? 'bg-indigo-600 border-indigo-600 text-white shadow-xs'
                        : 'bg-white border-slate-200 text-slate-700 hover:border-indigo-400'
                    }`}
                  >
                    <span>{x.po}</span>
                    <span
                      className={`text-[11px] font-normal ${
                        isActive ? 'text-indigo-200' : 'text-slate-400'
                      }`}
                    >
                      {x.file} &rsaquo; {x.name}
                    </span>
                    <button
                      type="button"
                      onClick={(e) => {
                        e.stopPropagation();
                        confirmRemoveSheet(x.id);
                      }}
                      title="Remove sheet"
                      className="ml-1 opacity-70 hover:opacity-100"
                    >
                      &times;
                    </button>
                  </div>
                );
              })}
            </div>

            {/* Sheet Metadata & Wastage Control Bar */}
            {activeSheet && (
              <div className="bg-white rounded-2xl border border-slate-200/90 p-4 grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3 items-end shadow-xs">
                <label className="block text-[11px] font-medium text-slate-500">
                  PO / Sheet Ref
                  <input
                    type="text"
                    value={activeSheet.po}
                    onChange={(e) => updateSheetMeta(activeSheet.id, 'po', e.target.value)}
                    className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs font-semibold text-slate-800 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 outline-none"
                  />
                </label>
                <label className="block text-[11px] font-medium text-slate-500">
                  Style No
                  <input
                    type="text"
                    value={activeSheet.style}
                    onChange={(e) => updateSheetMeta(activeSheet.id, 'style', e.target.value)}
                    className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs text-slate-800 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 outline-none"
                  />
                </label>
                <label className="block text-[11px] font-medium text-slate-500">
                  Style Name
                  <input
                    type="text"
                    value={activeSheet.styleName}
                    onChange={(e) => updateSheetMeta(activeSheet.id, 'styleName', e.target.value)}
                    className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs text-slate-800 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 outline-none"
                  />
                </label>
                <label className="block text-[11px] font-medium text-slate-500">
                  Order Date
                  <input
                    type="text"
                    value={activeSheet.date}
                    onChange={(e) => updateSheetMeta(activeSheet.id, 'date', e.target.value)}
                    className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs text-slate-800 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 outline-none"
                  />
                </label>
                <label className="block text-[11px] font-medium text-slate-500">
                  Wastage Allowance %
                  <input
                    type="number"
                    step="any"
                    value={activeSheet.wastage}
                    onChange={(e) => updateSheetMeta(activeSheet.id, 'wastage', e.target.value)}
                    className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs font-semibold text-indigo-700 font-mono focus:bg-white focus:ring-2 focus:ring-indigo-500/30 outline-none"
                  />
                </label>
                <label className="block text-[11px] font-medium text-slate-500">
                  Qty Number Format
                  <select
                    value={activeSheet.roundMode || cfg.roundMode}
                    onChange={(e) => updateSheetMeta(activeSheet.id, 'roundMode', e.target.value)}
                    className="mt-1 w-full rounded-xl bg-indigo-50/60 border border-indigo-200 px-2.5 py-1.5 text-xs font-semibold text-indigo-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  >
                    <option value="actual">Actual Decimal (177.16)</option>
                    <option value="nearest">Nearest Whole (177)</option>
                    <option value="ceil">Round Up / Ceil (178)</option>
                  </select>
                </label>
              </div>
            )}

            {/* Top Editable Summary Card */}
            {activeSheet && activeSheetGroups.length > 0 && (() => {
              const sumKey = `sum:${activeSheet.id}`;
              const sumCols = [
                ['Category', 110],
                ['Sample No', 135],
                ['Item Name', 210],
                ['Colour / Combo', 165],
                ['Total Qty', 115],
                [`Price ${cfg.unit}`, 105],
                ['Value ($)', 115],
                ['Itemwise', 90],
              ];
              return (
                <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
                  <div className="px-5 py-3.5 flex flex-wrap items-center gap-2.5">
                    <div className="flex items-center gap-2">
                      <span className="w-2 h-2 rounded-full bg-indigo-600" />
                      <h2 className="text-sm font-bold text-slate-900">
                        Sample No, Price &amp; Qty Summary
                      </h2>
                    </div>
                    <span className="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-indigo-50 text-indigo-700">
                      {activeSheetGroups.length} unique item
                      {activeSheetGroups.length > 1 ? 's' : ''}
                    </span>
                    <button
                      type="button"
                      onClick={() => autoSequenceSheetSamples(activeSheet.id)}
                      title="Automatically re-number all Sample Nos sequentially from the first item in each category"
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition"
                    >
                      <ListOrdered className="w-3 h-3" />
                      <span>Auto-Sequence Sample Nos</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => applySavedSampleSeries(activeSheet.id)}
                      title="Continue sequentially from your last sample numbers: OFF003109+ and PFL001466+"
                      className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-amber-50 hover:bg-amber-600 text-amber-800 hover:text-white border border-amber-200 transition"
                    >
                      <Hash className="w-3 h-3" />
                      <span>Use OFF003109 / PFL001466+</span>
                    </button>
                    <div className="flex-1" />
                    <span className="text-xs text-slate-400">
                      Edits here sync automatically with the detailed size breakdown below
                    </span>
                  </div>

                  <div className="overflow-x-auto border-t border-slate-200">
                    <table
                      className="border-collapse table-fixed min-w-full text-xs"
                      style={{ width: `${getTableTotalWidth(sumKey, sumCols)}px` }}
                    >
                      <thead className="bg-slate-50/90 text-slate-500 border-b border-slate-200">
                        <tr>
                          {sumCols.map((c, idx) => (
                            <th
                              key={c[0]}
                              style={getColStyle(sumKey, idx, c[1])}
                              className="relative select-none px-2.5 py-2.5 text-left font-semibold text-[11px] uppercase tracking-wider whitespace-nowrap overflow-hidden"
                            >
                              {c[0]}
                              <span
                                onPointerDown={(e) => startResizeColumn(e, sumKey, idx, c[1])}
                                className="absolute right-0 top-0 bottom-0 w-1.5 cursor-col-resize hover:bg-indigo-500/40"
                              />
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {activeSheetGroups.map((g) => {
                          const isDup = isDuplicateSample(g);
                          return (
                            <tr key={`sum-${g.id}`} className="hover:bg-slate-50/80 transition">
                              <td className="p-1.5">
                                <select
                                  value={g.cat}
                                  onChange={(e) => updateGroupField(g.id, 'cat', e.target.value)}
                                  className={inputBaseClass(`g:${g.id}:cat`, 'font-medium')}
                                >
                                  {allCats.map((c) => (
                                    <option key={c} value={c}>
                                      {c}
                                    </option>
                                  ))}
                                </select>
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={g.sample}
                                  title={
                                    isDup
                                      ? `Duplicate Sample No "${g.sample}" on this sheet`
                                      : ''
                                  }
                                  onChange={(e) =>
                                    updateGroupField(g.id, 'sample', e.target.value)
                                  }
                                  className={inputBaseClass(
                                    `g:${g.id}:sample`,
                                    'font-mono font-semibold',
                                    isDup
                                  )}
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={g.name}
                                  onChange={(e) => updateGroupField(g.id, 'name', e.target.value)}
                                  className={inputBaseClass(`g:${g.id}:name`, 'font-medium')}
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={g.combo}
                                  onChange={(e) => updateGroupField(g.id, 'combo', e.target.value)}
                                  className={inputBaseClass(`g:${g.id}:combo`)}
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="number"
                                  step="any"
                                  value={r2(groupQty(g))}
                                  onChange={(e) => redistributeGroupQty(g.id, e.target.value)}
                                  className={inputBaseClass(
                                    `c:${g.id}:qty`,
                                    'text-right font-mono font-medium'
                                  )}
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="number"
                                  step="any"
                                  list="rate-presets"
                                  value={g.price}
                                  onChange={(e) => updateGroupField(g.id, 'price', e.target.value)}
                                  className={inputBaseClass(`g:${g.id}:price`, 'text-right font-mono')}
                                />
                              </td>
                              <td className="px-3 py-2 text-right font-mono font-semibold text-slate-800">
                                {fmt(groupAmt(g, cfg.unit))}
                              </td>
                              <td className="p-1.5 text-center">
                                <button
                                  type="button"
                                  onClick={() => doExport('item', g.id)}
                                  title="Export this single item"
                                  className="inline-flex items-center gap-1 px-2 py-1 rounded-md text-[11px] font-medium bg-slate-900 hover:bg-indigo-600 text-white transition"
                                >
                                  <Download className="w-3 h-3" />
                                  <span>.xlsx</span>
                                </button>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                      <tfoot className="bg-slate-50 font-semibold text-slate-800 border-t border-slate-200">
                        <tr>
                          <td colSpan={4} className="px-3 py-2.5 text-slate-600">
                            Sheet Summary Total
                          </td>
                          <td className="px-3 py-2.5 text-right font-mono">
                            {fmt(activeSheetGroups.reduce((s, g) => s + groupQty(g), 0))}
                          </td>
                          <td />
                          <td className="px-3 py-2.5 text-right font-mono text-indigo-700">
                            {fmt(
                              activeSheetGroups.reduce((s, g) => s + groupAmt(g, cfg.unit), 0)
                            )}
                          </td>
                          <td />
                        </tr>
                      </tfoot>
                    </table>
                  </div>
                </section>
              );
            })()}

            {/* Category-Separated ERP Detail Tables */}
            {activeSheet &&
              activeSheetCats.map((cat) => {
                const catGroups = activeSheetGroups.filter((g) => g.cat === cat);
                if (!catGroups.length) return null;

                const detKey = `det:${activeSheet.id}:${cat}`;
                const detCols = [
                  ['Sample No', 125],
                  ['Style (KeyEntry1)', 155],
                  ['Colour (KeyEntry2)', 135],
                  ['PO No (KeyEntry3)', 120],
                  ['Description (KeyEntry9)', 285],
                  ['Price', 85],
                  ['Size', 72],
                  ['Garments Qty', 105],
                  ['Booking Qty', 105],
                  ['', 36],
                  ['Actions', 155],
                ];

                const badgeColor =
                  cat === 'Label'
                    ? 'bg-emerald-50 text-emerald-700 border-emerald-200'
                    : cat === 'Offset'
                    ? 'bg-amber-50 text-amber-700 border-amber-200'
                    : 'bg-slate-100 text-slate-700 border-slate-200';

                const catQty = catGroups.reduce((s, g) => s + groupQty(g), 0);
                const catAmt = catGroups.reduce((s, g) => s + groupAmt(g, cfg.unit), 0);

                return (
                  <section
                    key={detKey}
                    className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden"
                  >
                    <div className="px-5 py-3.5 flex flex-wrap items-center gap-3">
                      <span className={`px-2.5 py-0.5 rounded-full text-xs font-bold border ${badgeColor}`}>
                        {cat}
                      </span>
                      <h2 className="text-sm font-bold text-slate-900">{cat} Export Group</h2>
                      <span className="text-xs text-slate-400">
                        {catGroups.length} item{catGroups.length > 1 ? 's' : ''}
                      </span>
                      <div className="flex-1" />
                      <div className="text-xs text-slate-600">
                        Qty: <strong className="font-mono text-slate-900">{fmt(catQty)}</strong> &bull;
                        Value: <strong className="font-mono text-indigo-700">{fmt(catAmt)}</strong>
                      </div>
                      <button
                        type="button"
                        onClick={() => doExport('sheet', activeSheet.id, cat)}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-2xs transition"
                      >
                        <Download className="w-3.5 h-3.5" />
                        <span>Export {cat}</span>
                      </button>
                    </div>

                    <div className="overflow-x-auto border-t border-slate-200">
                      <table
                        className="border-collapse table-fixed min-w-full text-xs"
                        style={{ width: `${getTableTotalWidth(detKey, detCols)}px` }}
                      >
                        <thead className="bg-slate-50/90 text-slate-500 border-b border-slate-200">
                          <tr>
                            {detCols.map((c, idx) => (
                              <th
                                key={`${detKey}-h-${idx}`}
                                style={getColStyle(detKey, idx, c[1])}
                                className="relative select-none px-2.5 py-2.5 text-left font-semibold text-[11px] uppercase tracking-wider whitespace-nowrap overflow-hidden"
                              >
                                {c[0]}
                                <span
                                  onPointerDown={(e) => startResizeColumn(e, detKey, idx, c[1])}
                                  className="absolute right-0 top-0 bottom-0 w-1.5 cursor-col-resize hover:bg-indigo-500/40"
                                />
                              </th>
                            ))}
                          </tr>
                        </thead>
                        {catGroups.map((g) => {
                          const n = g.rows.length;
                          const isDup = isDuplicateSample(g);
                          const effectivePo = g.po !== undefined ? g.po : activeSheet.po || '';
                          return (
                            <tbody
                              key={`det-g-${g.id}`}
                              className="border-b border-slate-200 last:border-b-0"
                            >
                              {g.rows.map((r, i) => (
                                <tr key={r.id} className="hover:bg-slate-50/60">
                                  {i === 0 && (
                                    <>
                                      <td
                                        rowSpan={n}
                                        className="p-1.5 align-top border-r border-slate-100"
                                      >
                                        <input
                                          type="text"
                                          value={g.sample}
                                          title={
                                            isDup
                                              ? `Duplicate Sample No "${g.sample}" on this sheet`
                                              : ''
                                          }
                                          onChange={(e) =>
                                            updateGroupField(g.id, 'sample', e.target.value)
                                          }
                                          className={inputBaseClass(
                                            `g:${g.id}:sample`,
                                            'font-mono font-semibold',
                                            isDup
                                          )}
                                        />
                                      </td>
                                      <td
                                        rowSpan={n}
                                        className="p-1.5 align-top border-r border-slate-100"
                                      >
                                        <input
                                          type="text"
                                          value={g.style}
                                          onChange={(e) =>
                                            updateGroupField(g.id, 'style', e.target.value)
                                          }
                                          className={inputBaseClass(`g:${g.id}:style`)}
                                        />
                                      </td>
                                      <td
                                        rowSpan={n}
                                        className="p-1.5 align-top border-r border-slate-100"
                                      >
                                        <input
                                          type="text"
                                          value={g.combo}
                                          onChange={(e) =>
                                            updateGroupField(g.id, 'combo', e.target.value)
                                          }
                                          className={inputBaseClass(`g:${g.id}:combo`)}
                                        />
                                      </td>
                                      <td
                                        rowSpan={n}
                                        className="p-1.5 align-top border-r border-slate-100"
                                      >
                                        <input
                                          type="text"
                                          value={effectivePo}
                                          onChange={(e) =>
                                            updateGroupField(g.id, 'po', e.target.value)
                                          }
                                          className={inputBaseClass(`g:${g.id}:po`, 'font-mono')}
                                        />
                                      </td>
                                      <td
                                        rowSpan={n}
                                        className="p-1.5 align-top border-r border-slate-100"
                                      >
                                        <textarea
                                          rows={3}
                                          value={g.desc}
                                          onChange={(e) =>
                                            updateGroupField(g.id, 'desc', e.target.value)
                                          }
                                          className={inputBaseClass(
                                            `g:${g.id}:desc`,
                                            'leading-snug resize-y'
                                          )}
                                        />
                                      </td>
                                      <td
                                        rowSpan={n}
                                        className="p-1.5 align-top border-r border-slate-100"
                                      >
                                        <input
                                          type="number"
                                          step="any"
                                          list="rate-presets"
                                          value={g.price}
                                          onChange={(e) =>
                                            updateGroupField(g.id, 'price', e.target.value)
                                          }
                                          className={inputBaseClass(
                                            `g:${g.id}:price`,
                                            'text-right font-mono'
                                          )}
                                        />
                                      </td>
                                    </>
                                  )}

                                  <td className="p-1 border-b border-slate-100">
                                    <input
                                      type="text"
                                      value={r.size}
                                      onChange={(e) =>
                                        updateRowField(g.id, r.id, 'size', e.target.value)
                                      }
                                      className={inputBaseClass(
                                        `r:${g.id}:${r.id}:size`,
                                        'text-center font-medium'
                                      )}
                                    />
                                  </td>
                                  <td className="p-1 border-b border-slate-100">
                                    <input
                                      type="number"
                                      step="any"
                                      value={r.base}
                                      onChange={(e) =>
                                        updateRowField(g.id, r.id, 'base', e.target.value)
                                      }
                                      className={inputBaseClass(
                                        `r:${g.id}:${r.id}:base`,
                                        'text-right font-mono text-slate-600'
                                      )}
                                    />
                                  </td>
                                  <td className="p-1 border-b border-slate-100">
                                    <input
                                      type="number"
                                      step="any"
                                      value={r.qty}
                                      onChange={(e) =>
                                        updateRowField(g.id, r.id, 'qty', e.target.value)
                                      }
                                      className={inputBaseClass(
                                        `r:${g.id}:${r.id}:qty`,
                                        'text-right font-mono font-semibold'
                                      )}
                                    />
                                  </td>
                                  <td className="p-1 border-b border-slate-100 text-center">
                                    <button
                                      type="button"
                                      onClick={() => deleteSizeRow(g.id, r.id)}
                                      title="Remove size row"
                                      className="text-slate-400 hover:text-rose-600 p-1 rounded transition text-xs"
                                    >
                                      &times;
                                    </button>
                                  </td>

                                  {i === 0 && (
                                    <td
                                      rowSpan={n}
                                      className="p-2 align-top border-l border-slate-100 bg-slate-50/40 space-y-1.5"
                                    >
                                      <select
                                        value={g.cat}
                                        onChange={(e) =>
                                          updateGroupField(g.id, 'cat', e.target.value)
                                        }
                                        className="w-full text-[11px] bg-white border border-slate-200 rounded-md px-1.5 py-1"
                                      >
                                        {allCats.map((c) => (
                                          <option key={c} value={c}>
                                            {c}
                                          </option>
                                        ))}
                                      </select>

                                      <select
                                        value=""
                                        onChange={(e) =>
                                          updateGroupField(g.id, 'move', e.target.value)
                                        }
                                        className="w-full text-[11px] bg-white border border-slate-200 rounded-md px-1.5 py-1 text-slate-600"
                                      >
                                        <option value="">Move to sheet...</option>
                                        {sheets
                                          .filter((x) => x.id !== activeSheet.id)
                                          .map((x) => (
                                            <option key={x.id} value={x.id}>
                                              {x.po} ({x.name})
                                            </option>
                                          ))}
                                      </select>

                                      <div className="flex items-center gap-1 pt-0.5">
                                        <button
                                          type="button"
                                          onClick={() => addSizeRow(g.id)}
                                          className="flex-1 px-2 py-1 rounded-md text-[11px] font-medium bg-white border border-slate-200 hover:border-indigo-400 text-slate-700"
                                        >
                                          + Size
                                        </button>
                                        <button
                                          type="button"
                                          onClick={() => deleteItemGroup(g.id)}
                                          title="Delete item"
                                          className="px-2 py-1 rounded-md text-[11px] font-medium text-rose-600 hover:bg-rose-50"
                                        >
                                          Del
                                        </button>
                                      </div>
                                    </td>
                                  )}
                                </tr>
                              ))}
                            </tbody>
                          );
                        })}
                      </table>
                    </div>
                  </section>
                );
              })}

            {activeSheet && activeSheetGroups.length === 0 && (
              <div className="bg-white rounded-2xl border border-slate-200 p-8 text-center text-xs text-slate-400">
                No matching items on this sheet. Click <strong>+ Add Item</strong> above to insert
                one or clear your search filter.
              </div>
            )}
          </main>
        )}
      </div>

      {/* =================================================================== */}
      {/* MODAL 1: ERP SETTINGS & CLASSIFICATION RULES                        */}
      {/* =================================================================== */}
      {settingsOpen && settingsDraft && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl border border-slate-200 shadow-xl w-full max-w-2xl max-h-[90vh] overflow-y-auto">
            <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h2 className="text-base font-bold text-slate-900">
                  ERP Export &amp; Auto-Detection Settings
                </h2>
                <p className="text-xs text-slate-500">
                  Default metadata written into Sheet1 &amp; Sheet2 exports and item classification
                  rules
                </p>
              </div>
              <button
                type="button"
                onClick={() => setSettingsOpen(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={saveSettingsForm} className="p-5 space-y-4 text-xs">
              <div>
                <span className="block font-semibold text-slate-700 mb-2">
                  ERP Sheet1 &amp; Sheet2 Default Metadata
                </span>
                <div className="grid grid-cols-2 sm:grid-cols-4 gap-3">
                  {[
                    ['company', 'CompanyName'],
                    ['customer', 'CustomerName'],
                    ['production', 'Production'],
                    ['buyer', 'BuyerName'],
                    ['brand', 'BrandName'],
                    ['category', 'ProductCategoryName'],
                    ['sub', 'ProductSubCategoryName'],
                  ].map(([k, lbl]) => (
                    <label key={k} className="block text-slate-600">
                      <span className="block font-medium mb-1">{lbl}</span>
                      <input
                        type="text"
                        value={settingsDraft.meta[k] || ''}
                        onChange={(e) =>
                          setSettingsDraft((d) => ({
                            ...d,
                            meta: { ...d.meta, [k]: e.target.value },
                          }))
                        }
                        className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs focus:bg-white focus:ring-2 focus:ring-indigo-500/30 outline-none"
                      />
                    </label>
                  ))}
                  <label className="block text-slate-600">
                    <span className="block font-medium mb-1">CustomerReferenceNo</span>
                    <select
                      value={settingsDraft.meta.refMode}
                      onChange={(e) =>
                        setSettingsDraft((d) => ({
                          ...d,
                          meta: { ...d.meta, refMode: e.target.value },
                        }))
                      }
                      className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs"
                    >
                      <option value="blank">Leave Blank</option>
                      <option value="po">Use PO Number</option>
                    </select>
                  </label>
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 pt-2 border-t border-slate-100">
                <label className="block text-slate-600">
                  <span className="block font-medium mb-1">Base Unit</span>
                  <input
                    type="text"
                    value={settingsDraft.base}
                    onChange={(e) => setSettingsDraft((d) => ({ ...d, base: e.target.value }))}
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs"
                  />
                </label>
                <label className="block text-slate-600">
                  <span className="block font-medium mb-1">Price Unit</span>
                  <input
                    type="text"
                    value={settingsDraft.unit}
                    onChange={(e) => setSettingsDraft((d) => ({ ...d, unit: e.target.value }))}
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs"
                  />
                </label>
                <label className="block text-slate-600">
                  <span className="block font-medium mb-1">Default Wastage %</span>
                  <input
                    type="number"
                    step="any"
                    value={settingsDraft.wastage}
                    onChange={(e) => setSettingsDraft((d) => ({ ...d, wastage: e.target.value }))}
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs font-mono"
                  />
                </label>
                <label className="block text-slate-600">
                  <span className="block font-medium mb-1">Row 2 Spacer</span>
                  <select
                    value={settingsDraft.spacer}
                    onChange={(e) => setSettingsDraft((d) => ({ ...d, spacer: e.target.value }))}
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs"
                  >
                    <option value="1">Yes (ERP Standard)</option>
                    <option value="0">No</option>
                  </select>
                </label>
              </div>

              <div className="pt-2 border-t border-slate-100">
                <label className="block text-slate-600">
                  <span className="block font-medium mb-1">
                    Auto-Detection Rules (keyword | category | optional display name)
                  </span>
                  <textarea
                    rows={5}
                    value={settingsDraft.rules}
                    onChange={(e) => setSettingsDraft((d) => ({ ...d, rules: e.target.value }))}
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs font-mono"
                  />
                </label>
              </div>

              <div className="pt-2 border-t border-slate-100">
                <span className="block font-semibold text-slate-700 mb-2">
                  Sample Number Prefix &amp; Next Counter per Category
                </span>
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                  {settingsDraft.cats.map((cObj, i) => (
                    <label key={cObj.cat} className="block text-slate-600">
                      <span className="block font-medium mb-1">{cObj.cat}</span>
                      <div className="flex gap-1.5">
                        <input
                          type="text"
                          value={cObj.pfx}
                          onChange={(e) =>
                            setSettingsDraft((d) => {
                              const nextCats = [...d.cats];
                              nextCats[i] = { ...nextCats[i], pfx: e.target.value };
                              return { ...d, cats: nextCats };
                            })
                          }
                          className="w-20 rounded-xl bg-slate-50 border border-slate-200 px-2 py-1.5 text-xs font-mono uppercase"
                        />
                        <input
                          type="number"
                          value={cObj.next}
                          onChange={(e) =>
                            setSettingsDraft((d) => {
                              const nextCats = [...d.cats];
                              nextCats[i] = { ...nextCats[i], next: e.target.value };
                              return { ...d, cats: nextCats };
                            })
                          }
                          className="flex-1 rounded-xl bg-slate-50 border border-slate-200 px-2 py-1.5 text-xs font-mono"
                        />
                      </div>
                    </label>
                  ))}
                </div>
              </div>

              <div className="pt-3 border-t border-slate-100 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setSettingsOpen(false)}
                  className="px-4 py-2 rounded-xl font-medium border border-slate-200 bg-white text-slate-700 hover:bg-slate-50"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 rounded-xl font-semibold bg-indigo-600 hover:bg-indigo-700 text-white shadow-xs"
                >
                  Save Settings
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* =================================================================== */}
      {/* MODAL 2: ADD ITEM (CURRENT SHEET, ANOTHER SHEET, OR NEW FILE)       */}
      {/* =================================================================== */}
      {addOpen && addDraft && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl border border-slate-200 shadow-xl w-full max-w-xl max-h-[90vh] overflow-y-auto">
            <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h2 className="text-base font-bold text-slate-900">
                  Add New Trims / Label Item
                </h2>
                <p className="text-xs text-slate-500">
                  Insert an item into the current sheet, another sheet, or a brand-new workbook
                </p>
              </div>
              <button
                type="button"
                onClick={() => setAddOpen(false)}
                className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <form onSubmit={submitAddItemForm} className="p-5 space-y-3.5 text-xs">
              <div>
                <label className="block font-semibold text-slate-700 mb-1">
                  Destination Sheet / File
                </label>
                <select
                  value={addDraft.target}
                  onChange={(e) => setAddDraft((d) => ({ ...d, target: e.target.value }))}
                  className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-2 text-xs font-medium"
                >
                  {sheets.map((s) => (
                    <option key={s.id} value={s.id}>
                      Current / Existing: {s.po} ({s.file})
                    </option>
                  ))}
                  <option value="__NEW__">+ Create Brand-New File / Sheet Tab</option>
                </select>
              </div>

              {addDraft.target === '__NEW__' && (
                <div className="grid grid-cols-2 gap-3 p-3 bg-indigo-50/50 border border-indigo-100 rounded-xl">
                  <div>
                    <label className="block font-medium text-slate-700 mb-1">New File Name</label>
                    <input
                      type="text"
                      value={addDraft.newFile}
                      onChange={(e) => setAddDraft((d) => ({ ...d, newFile: e.target.value }))}
                      className="w-full bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs"
                    />
                  </div>
                  <div>
                    <label className="block font-medium text-slate-700 mb-1">
                      New PO / Sheet Name
                    </label>
                    <input
                      type="text"
                      placeholder="e.g. PO-181499"
                      value={addDraft.newPo}
                      onChange={(e) => setAddDraft((d) => ({ ...d, newPo: e.target.value }))}
                      className="w-full bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 text-xs"
                    />
                  </div>
                </div>
              )}

              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Category</label>
                  <input
                    type="text"
                    list="cat-list"
                    value={addDraft.cat}
                    onChange={(e) => setAddDraft((d) => ({ ...d, cat: e.target.value }))}
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs"
                  />
                  <datalist id="cat-list">
                    {allCats.map((c) => (
                      <option key={c} value={c} />
                    ))}
                  </datalist>
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">Item Name *</label>
                  <input
                    type="text"
                    required
                    placeholder="e.g. Main Label, Hangtag, Care Label"
                    value={addDraft.name}
                    onChange={(e) => setAddDraft((d) => ({ ...d, name: e.target.value }))}
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs"
                  />
                </div>
              </div>

              <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                <div>
                  <label className="block font-medium text-slate-700 mb-1">
                    Style (KeyEntry1)
                  </label>
                  <input
                    type="text"
                    value={addDraft.style}
                    onChange={(e) => setAddDraft((d) => ({ ...d, style: e.target.value }))}
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs"
                  />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">
                    Colour (KeyEntry2)
                  </label>
                  <input
                    type="text"
                    value={addDraft.combo}
                    onChange={(e) => setAddDraft((d) => ({ ...d, combo: e.target.value }))}
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs"
                  />
                </div>
                <div>
                  <label className="block font-medium text-slate-700 mb-1">
                    Unit Price ({cfg.unit})
                  </label>
                  <input
                    type="number"
                    step="any"
                    placeholder="Auto if blank"
                    value={addDraft.price}
                    onChange={(e) => setAddDraft((d) => ({ ...d, price: e.target.value }))}
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs font-mono"
                  />
                </div>
              </div>

              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  Specification / KeyEntry9 Note (Optional)
                </label>
                <textarea
                  rows={2}
                  placeholder="e.g. HIGH DEFINITION WOVEN LABEL"
                  value={addDraft.spec}
                  onChange={(e) => setAddDraft((d) => ({ ...d, spec: e.target.value }))}
                  className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs"
                />
              </div>

              <div>
                <label className="block font-medium text-slate-700 mb-1">
                  Sizes &amp; Garments Qty (one per line, e.g. &ldquo;S 172&rdquo;)
                </label>
                <textarea
                  rows={4}
                  value={addDraft.sizes}
                  onChange={(e) => setAddDraft((d) => ({ ...d, sizes: e.target.value }))}
                  className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs font-mono"
                />
              </div>

              <div className="pt-3 border-t border-slate-100 flex justify-end gap-2">
                <button
                  type="button"
                  onClick={() => setAddOpen(false)}
                  className="px-4 py-2 rounded-xl font-medium border border-slate-200 bg-white text-slate-700 hover:bg-slate-50"
                >
                  Cancel
                </button>
                <button
                  type="submit"
                  className="px-4 py-2 rounded-xl font-semibold bg-indigo-600 hover:bg-indigo-700 text-white shadow-xs"
                >
                  Add Item
                </button>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* =================================================================== */}
      {/* MODAL 3: CUSTOM CONFIRMATION DIALOG                                 */}
      {/* =================================================================== */}
      {confirmState.open && (
        <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl border border-slate-200 shadow-xl w-full max-w-sm p-5 space-y-4">
            <div className="flex items-start gap-3">
              <div className="w-9 h-9 rounded-xl bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
                <AlertTriangle className="w-4 h-4" />
              </div>
              <div>
                <h3 className="text-sm font-bold text-slate-900">{confirmState.title}</h3>
                <p className="text-xs text-slate-500 mt-1 leading-relaxed">{confirmState.msg}</p>
              </div>
            </div>
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setConfirmState((prev) => ({ ...prev, open: false }))}
                className="px-3.5 py-1.5 rounded-lg text-xs font-medium border border-slate-200 bg-white text-slate-700 hover:bg-slate-50"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={() => confirmState.onConfirm?.()}
                className="px-3.5 py-1.5 rounded-lg text-xs font-semibold bg-rose-600 hover:bg-rose-700 text-white"
              >
                Confirm
              </button>
            </div>
          </div>
        </div>
      )}

      {/* =================================================================== */}
      {/* MODAL 4: UNIVERSAL COLUMN MAPPER FOR NON-STANDARD FILE LAYOUTS      */}
      {/* =================================================================== */}
      {mapperOpen && unmapped[mapperState.sheetIdx] && (() => {
        const currentItem = unmapped[mapperState.sheetIdx];
        const rows = currentItem.merged;
        const maxCols = Math.max(1, ...rows.map((r) => r.length));
        const previewRows = rows.slice(0, 12);

        const renderColOptions = (allowNone) => (
          <>
            {allowNone && <option value={-1}>&mdash; None &mdash;</option>}
            {Array.from({ length: maxCols }, (_, c) => {
              const colLetter = XLSX.utils.encode_col(c);
              const sampleVal = String((rows[mapperState.headerRow] || [])[c] ?? '').trim();
              return (
                <option key={c} value={c}>
                  Col {colLetter}
                  {sampleVal ? `: ${sampleVal.slice(0, 24)}` : ''}
                </option>
              );
            })}
          </>
        );

        return (
          <div className="fixed inset-0 z-50 bg-slate-900/40 backdrop-blur-xs flex items-center justify-center p-4">
            <div className="bg-white rounded-2xl border border-slate-200 shadow-xl w-full max-w-4xl overflow-hidden">
              <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
                <div>
                  <h2 className="text-base font-bold text-slate-900">
                    Smart Column Mapper &mdash; Custom Buyer File
                  </h2>
                  <p className="text-xs text-slate-500">
                    Pick which columns in your uploaded sheet correspond to Item, Size, Qty, Style,
                    and Colour
                  </p>
                </div>
                <button
                  type="button"
                  onClick={() => setMapperOpen(false)}
                  className="p-1.5 rounded-lg text-slate-400 hover:text-slate-700 hover:bg-slate-100"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>

              <div className="p-5 space-y-4 text-xs max-h-[82vh] overflow-y-auto">
                <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 bg-slate-50 p-3 rounded-xl border border-slate-200">
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      Sheet / File to Map
                    </label>
                    <select
                      value={mapperState.sheetIdx}
                      onChange={(e) => handleMapperSheetChange(+e.target.value)}
                      className="w-full bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 font-medium"
                    >
                      {unmapped.map((u, i) => (
                        <option key={`${u.file}-${u.name}-${i}`} value={i}>
                          {u.file} &rsaquo; {u.name}
                        </option>
                      ))}
                    </select>
                  </div>
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">
                      Header Row Number
                    </label>
                    <select
                      value={mapperState.headerRow}
                      onChange={(e) =>
                        setMapperState((m) => ({ ...m, headerRow: +e.target.value }))
                      }
                      className="w-full bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 font-mono"
                    >
                      {rows.slice(0, 25).map((r, ri) => {
                        const preview = r
                          .filter((x) => String(x ?? '').trim())
                          .slice(0, 4)
                          .join(' | ');
                        return (
                          <option key={ri} value={ri}>
                            Row {ri + 1}: {preview || '(empty)'}
                          </option>
                        );
                      })}
                    </select>
                  </div>
                  <div>
                    <label className="block font-semibold text-slate-700 mb-1">Layout Mode</label>
                    <select
                      value={mapperState.mode}
                      onChange={(e) => setMapperState((m) => ({ ...m, mode: e.target.value }))}
                      className="w-full bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 font-medium"
                    >
                      <option value="vertical">Vertical Size Rows (Standard)</option>
                      <option value="matrix">Horizontal Size Columns (S, M, L, XL...)</option>
                      <option value="nosize">Single Qty per Item (No Size Column)</option>
                    </select>
                  </div>
                </div>

                <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5">
                  <div>
                    <label className="block font-semibold text-indigo-700 mb-1">
                      Item / Description *
                    </label>
                    <select
                      value={mapperState.colItem}
                      onChange={(e) => setMapperState((m) => ({ ...m, colItem: +e.target.value }))}
                      className="w-full bg-white border border-indigo-300 rounded-lg px-2 py-1.5"
                    >
                      {renderColOptions(false)}
                    </select>
                  </div>
                  <div>
                    <label className="block font-semibold text-indigo-700 mb-1">
                      Quantity Column *
                    </label>
                    <select
                      value={mapperState.colQty}
                      onChange={(e) => setMapperState((m) => ({ ...m, colQty: +e.target.value }))}
                      className="w-full bg-white border border-indigo-300 rounded-lg px-2 py-1.5"
                    >
                      {renderColOptions(false)}
                    </select>
                  </div>
                  <div>
                    <label className="block font-medium text-slate-700 mb-1">Size Column</label>
                    <select
                      value={mapperState.colSize}
                      onChange={(e) => setMapperState((m) => ({ ...m, colSize: +e.target.value }))}
                      className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5"
                    >
                      {renderColOptions(true)}
                    </select>
                  </div>
                  <div>
                    <label className="block font-medium text-slate-700 mb-1">
                      Booking Qty (Opt.)
                    </label>
                    <select
                      value={mapperState.colBook}
                      onChange={(e) => setMapperState((m) => ({ ...m, colBook: +e.target.value }))}
                      className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5"
                    >
                      {renderColOptions(true)}
                    </select>
                  </div>
                  <div>
                    <label className="block font-medium text-slate-700 mb-1">Style Column</label>
                    <select
                      value={mapperState.colStyle}
                      onChange={(e) =>
                        setMapperState((m) => ({ ...m, colStyle: +e.target.value }))
                      }
                      className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5"
                    >
                      {renderColOptions(true)}
                    </select>
                  </div>
                  <div>
                    <label className="block font-medium text-slate-700 mb-1">Colour / Combo</label>
                    <select
                      value={mapperState.colCombo}
                      onChange={(e) =>
                        setMapperState((m) => ({ ...m, colCombo: +e.target.value }))
                      }
                      className="w-full bg-white border border-slate-200 rounded-lg px-2 py-1.5"
                    >
                      {renderColOptions(true)}
                    </select>
                  </div>
                </div>

                <div>
                  <span className="block font-semibold text-slate-600 mb-1.5">
                    Raw File Preview (First 12 Rows)
                  </span>
                  <div className="overflow-x-auto border border-slate-200 rounded-xl max-h-56">
                    <table className="w-full text-[11px] border-collapse">
                      <thead>
                        <tr className="bg-slate-100 border-b border-slate-200">
                          <th className="p-1.5 text-left text-slate-400">#</th>
                          {Array.from({ length: maxCols }, (_, c) => (
                            <th
                              key={c}
                              className="p-1.5 text-left font-mono text-slate-600 border-l border-slate-200"
                            >
                              Col {XLSX.utils.encode_col(c)}
                            </th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {previewRows.map((r, ri) => (
                          <tr
                            key={ri}
                            className={`border-b border-slate-100 ${
                              ri === mapperState.headerRow ? 'bg-indigo-50/70 font-semibold' : ''
                            }`}
                          >
                            <td className="p-1.5 font-mono text-slate-400">{ri + 1}</td>
                            {Array.from({ length: maxCols }, (_, c) => (
                              <td
                                key={c}
                                className="p-1.5 border-l border-slate-100 max-w-[160px] truncate"
                              >
                                {String(r[c] ?? '')}
                              </td>
                            ))}
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                <div className="pt-2 border-t border-slate-100 flex justify-end gap-2">
                  <button
                    type="button"
                    onClick={() => setMapperOpen(false)}
                    className="px-4 py-2 rounded-xl font-medium border border-slate-200 bg-white text-slate-700 hover:bg-slate-50"
                  >
                    Close
                  </button>
                  <button
                    type="button"
                    onClick={applyCustomColumnMapping}
                    className="px-4 py-2 rounded-xl font-semibold bg-indigo-600 hover:bg-indigo-700 text-white shadow-xs"
                  >
                    Import Mapped Data
                  </button>
                </div>
              </div>
            </div>
          </div>
        );
      })()}

      {/* Toast Notification */}
      {toastMsg && (
        <div className="fixed bottom-5 left-1/2 -translate-x-1/2 z-50 pointer-events-none">
          <div className="bg-slate-900 text-white text-xs font-medium px-4 py-2.5 rounded-xl shadow-lg">
            {toastMsg}
          </div>
        </div>
      )}
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/cut-n-sew-trim-booking-studio'],
};