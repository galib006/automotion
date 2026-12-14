import React, { useState, useRef, useMemo, useEffect } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Calculator,
  Trash2,
  Plus,
  Columns,
  CheckCircle2,
  AlertTriangle,
  Info,
  X,
  Loader2,
  SlidersHorizontal,
} from 'lucide-react';

// Configure local Vite worker for pdfjs-dist
pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

/* ========================================================================
   1. HIDDEN DEFAULT CONFIGURATION OBJECT
   ======================================================================== */
const DEFAULT_POLY_CONFIG = {
  sampleSequencePrefix: 'POLY',
  sampleSequenceStartNum: 4768,
  sampleSequencePadLength: 6,
  sampleSequenceMaxCount: 12,
  defaultExtraPercent: 0,
  defaultRounding: 'round',
  defaultCompany: '',
  defaultCustomer: '',
  defaultProduction: '',
  defaultBuyer: '',
  defaultBrand: '',
  defaultCategory: '',
  defaultSubCategory: '',
  defaultSampleName: '',
  defaultBaseUnit: 'PC',
  defaultPriceUnit: '/DZ',
  presets: {
    '8x12.5+2.5': { price: 0.22 },
    '9x13+2.5': { price: 0.25 },
    '10x13.5+2.5': { price: 0.28 },
    '11x14+2.5': { price: 0.31 },
    '12x14.5+2.5': { price: 0.34 },
    '10x14+2.5': { price: 0 },
    '10.5x14+2.5': { price: 0 },
    GUSSET: { price: 0 },
    DEFAULT: { price: 0 },
  },
};

/* ========================================================================
   2. ERP 23-COLUMN SCHEMA (SHEET 1) & EXACT SAMPLE SHEET 2 HEADERS
   ======================================================================== */
const INITIAL_ERP_COLUMNS = [
  { letter: 'A', key: 'CompanyName', label: 'CompanyName', width: 115, visible: false },
  { letter: 'B', key: 'CustomerName', label: 'CustomerName', width: 120, visible: false },
  { letter: 'C', key: 'Production', label: 'Production', width: 110, visible: false },
  { letter: 'D', key: 'BuyerName', label: 'BuyerName', width: 110, visible: false },
  { letter: 'E', key: 'BrandName', label: 'BrandName', width: 105, visible: false },
  { letter: 'F', key: 'ProductCategoryName', label: 'ProductCategoryName', width: 135, visible: false },
  { letter: 'G', key: 'ProductSubCategoryName', label: 'ProductSubCategoryName', width: 145, visible: false },
  { letter: 'H', key: 'CustomerReferenceNo', label: 'CustomerReferenceNo', width: 145, visible: false },
  { letter: 'I', key: 'SampleName', label: 'SampleName', width: 120, visible: false },
  { letter: 'J', key: 'SampleNo', label: 'SampleNo', width: 125, visible: true },
  { letter: 'K', key: 'KeyEntry1', label: 'KeyEntry1 (Style)', width: 125, visible: true },
  { letter: 'L', key: 'KeyEntry2', label: 'KeyEntry2', width: 95, visible: false },
  { letter: 'M', key: 'KeyEntry3', label: 'KeyEntry3 (PO)', width: 115, visible: true },
  { letter: 'N', key: 'KeyEntry4', label: 'KeyEntry4 (TPO)', width: 115, visible: true },
  { letter: 'O', key: 'KeyEntry5', label: 'KeyEntry5 (IAL)', width: 100, visible: true },
  { letter: 'P', key: 'KeyEntry6', label: 'KeyEntry6 (Size)', width: 90, visible: true },
  { letter: 'Q', key: 'KeyEntry7', label: 'KeyEntry7', width: 90, visible: false },
  { letter: 'R', key: 'KeyEntry8', label: 'KeyEntry8', width: 90, visible: false },
  { letter: 'S', key: 'KeyEntry9', label: 'KeyEntry9 (Description)', width: 280, visible: true },
  { letter: 'T', key: 'BreakDownQTY', label: 'BreakDownQTY', width: 115, visible: true, numeric: true },
  { letter: 'U', key: 'Base', label: 'Base', width: 75, visible: true },
  { letter: 'V', key: 'Price', label: 'Price', width: 95, visible: true, numeric: true },
  { letter: 'W', key: 'PriceUnit', label: 'Price (Unit)', width: 85, visible: true },
];

const SAMPLE_SHEET2_HEADERS = [
  'CompanyName', 'CustomerName', 'BuyerName', 'BrandName',
  'ProductCategoryName', 'ProductSubCategoryName', 'CustomerReferenceNo',
  'SampleName', 'Length', 'Height', 'Width', 'MesurmentUnit',
  'KeyEntryName1', 'KeyEntryName2', 'KeyEntryName3', 'KeyEntryName4',
  'KeyEntryName5', 'KeyEntryName6', 'KeyEntryName7', 'KeyEntryName8',
  'KeyEntryName9',
];

/* ========================================================================
   3. UTILITY HELPERS & PARSING ENGINE
   ======================================================================== */
function cleanNum(val) {
  if (val === null || val === undefined || val === '') return 0;
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  const cleaned = String(val).replace(/,/g, '').replace(/[^\d.-]/g, '');
  const n = parseFloat(cleaned);
  return Number.isFinite(n) ? n : 0;
}

function formatQtyDisplay(val) {
  const n = cleanNum(val);
  return n.toLocaleString(undefined, { maximumFractionDigits: 4 });
}

function formatDimNum(n) {
  const num = cleanNum(n);
  if (!num) return '';
  return Number.isInteger(num) ? String(num) : String(parseFloat(num.toFixed(4)));
}

function truncateFourDecimals(val) {
  const n = cleanNum(val);
  if (n === 0) return 0;
  return Math.trunc(n * 10000) / 10000;
}

function getSequenceSampleNo(zeroBasedIndex) {
  if (zeroBasedIndex < 0 || zeroBasedIndex >= DEFAULT_POLY_CONFIG.sampleSequenceMaxCount) {
    return '';
  }
  const seqNum = DEFAULT_POLY_CONFIG.sampleSequenceStartNum + zeroBasedIndex;
  return (
    DEFAULT_POLY_CONFIG.sampleSequencePrefix +
    String(seqNum).padStart(DEFAULT_POLY_CONFIG.sampleSequencePadLength, '0')
  );
}

function lookupDefaultPreset(w, l, f, g) {
  const key = `${formatDimNum(w)}x${formatDimNum(l)}+${formatDimNum(f)}`;
  if (DEFAULT_POLY_CONFIG.presets[key]) {
    return DEFAULT_POLY_CONFIG.presets[key];
  }
  if (cleanNum(g) > 0 && DEFAULT_POLY_CONFIG.presets.GUSSET) {
    return DEFAULT_POLY_CONFIG.presets.GUSSET;
  }
  return DEFAULT_POLY_CONFIG.presets.DEFAULT;
}

function buildPolyDescription(w, l, f, g) {
  const ws = formatDimNum(w);
  const ls = formatDimNum(l);
  const fs = formatDimNum(f);
  const gs = formatDimNum(g);
  if (!ws && !ls) return '';
  if (cleanNum(g) > 0) {
    return `PE Poly Bag (W-${ws} × L-${ls} + F-${fs || '0'} + G-${gs}) inch`;
  }
  return `PE Poly Bag (W-${ws} × L-${ls}${fs ? ' + F-' + fs : ''}) inch`;
}

function computeBookingQty(baseQty, ratioPerPoly, extraPercent, roundingMode) {
  const q = cleanNum(baseQty);
  if (q <= 0) return 0;
  const ratio = cleanNum(ratioPerPoly) > 0 ? cleanNum(ratioPerPoly) : 1;
  const raw = (q / ratio) * (1 + cleanNum(extraPercent) / 100);
  if (roundingMode === 'exact') return parseFloat(raw.toFixed(4));
  if (roundingMode === 'floor') return Math.floor(raw + 1e-9);
  if (roundingMode === 'round') return Math.round(raw);
  return Math.ceil(raw - 1e-9);
}

function createErpRow(partial = {}) {
  const w = cleanNum(partial.width);
  const l = cleanNum(partial.length);
  const f = cleanNum(partial.flap);
  const g = cleanNum(partial.gusset);
  const preset = lookupDefaultPreset(w, l, f, g);
  const description =
    partial.KeyEntry9 !== undefined
      ? String(partial.KeyEntry9)
      : buildPolyDescription(w, l, f, g);

  return {
    id: 'row_' + Math.random().toString(36).slice(2, 10) + '_' + Date.now().toString(36),
    _baseQty: cleanNum(partial._baseQty),
    _ratioPerPoly: cleanNum(partial._ratioPerPoly) || 1,
    _hasDirectBookingQty: Boolean(partial._hasDirectBookingQty),
    CompanyName: partial.CompanyName ?? DEFAULT_POLY_CONFIG.defaultCompany,
    CustomerName: partial.CustomerName ?? DEFAULT_POLY_CONFIG.defaultCustomer,
    Production: partial.Production ?? DEFAULT_POLY_CONFIG.defaultProduction,
    BuyerName: partial.BuyerName ?? DEFAULT_POLY_CONFIG.defaultBuyer,
    BrandName: partial.BrandName ?? DEFAULT_POLY_CONFIG.defaultBrand,
    ProductCategoryName: '',
    ProductSubCategoryName: '',
    CustomerReferenceNo: partial.CustomerReferenceNo ?? '',
    SampleName: '',
    SampleNo: partial.SampleNo !== undefined ? String(partial.SampleNo) : '',
    KeyEntry1: partial.KeyEntry1 ?? '',
    KeyEntry2: '',
    KeyEntry3: partial.KeyEntry3 ?? '',
    KeyEntry4: partial.KeyEntry4 !== undefined ? String(partial.KeyEntry4) : '',
    KeyEntry5: partial.KeyEntry5 ?? '',
    KeyEntry6: partial.KeyEntry6 ?? '',
    KeyEntry7: partial.KeyEntry7 ?? '',
    KeyEntry8: partial.KeyEntry8 ?? '',
    KeyEntry9: description,
    BreakDownQTY: cleanNum(partial.BreakDownQTY),
    Base: partial.Base ?? DEFAULT_POLY_CONFIG.defaultBaseUnit,
    Price:
      partial.Price !== undefined
        ? truncateFourDecimals(partial.Price)
        : truncateFourDecimals(preset.price),
    PriceUnit: partial.PriceUnit ?? DEFAULT_POLY_CONFIG.defaultPriceUnit,
  };
}

function applySequentialSampleNumbers(rows) {
  const uniqueMap = new Map();
  return rows.map((row) => {
    const desc = String(row.KeyEntry9 ?? '').trim();
    if (!desc) return row;
    if (!uniqueMap.has(desc)) {
      const idx = uniqueMap.size;
      uniqueMap.set(desc, getSequenceSampleNo(idx));
    }
    return { ...row, SampleNo: uniqueMap.get(desc) };
  });
}

function normalizeHeaderToken(val) {
  return String(val ?? '')
    .toUpperCase()
    .replace(/\([^)]*\)/g, ' ')
    .replace(/[^A-Z0-9/]+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function sheetToResolvedMatrix(sheet) {
  if (!sheet || !sheet['!ref']) return [];
  const range = XLSX.utils.decode_range(sheet['!ref']);
  const rowCount = range.e.r + 1;
  const colCount = range.e.c + 1;
  const matrix = Array.from({ length: rowCount }, () => Array(colCount).fill(''));

  for (let r = range.s.r; r <= range.e.r; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = sheet[addr];
      if (cell) {
        matrix[r][c] = cell.v !== undefined && cell.v !== null ? cell.v : cell.w || '';
      }
    }
  }

  const merges = sheet['!merges'] || [];
  merges.forEach((m) => {
    const topLeftVal = matrix[m.s.r]?.[m.s.c];
    if (topLeftVal !== '' && topLeftVal !== undefined && topLeftVal !== null) {
      for (let r = m.s.r; r <= m.e.r; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) {
          if (matrix[r][c] === '' || matrix[r][c] === null || matrix[r][c] === undefined) {
            matrix[r][c] = topLeftVal;
          }
        }
      }
    }
  });

  return matrix;
}

function detectHeaderMapping(matrix) {
  let bestRowIdx = -1;
  let bestScore = 0;
  let bestMap = null;

  const maxScan = Math.min(matrix.length, 30);
  for (let r = 0; r < maxScan; r++) {
    const row = matrix[r] || [];
    const map = {
      style: -1,
      ial: -1,
      po: -1,
      tpo: -1,
      size: -1,
      width: -1,
      length: -1,
      flap: -1,
      gusset: -1,
      ratioPoly: -1,
      garmentQty: -1,
      bookingQty: -1,
      description: -1,
    };
    let score = 0;

    row.forEach((cellVal, c) => {
      const tok = normalizeHeaderToken(cellVal);
      if (!tok) return;

      if (tok === 'STYLE' || tok.includes('STYLE NO') || tok === 'ARTICLE') {
        map.style = c;
        score += 2;
      } else if (tok === 'IAL' || tok.includes('IAL NO') || tok === 'JOB' || tok === 'ORDER NO') {
        map.ial = c;
        score += 2;
      } else if (tok === 'TPO' || tok === 'TPO NO' || tok.includes('TPO NUMBER')) {
        map.tpo = c;
        score += 2;
      } else if (tok === 'PO' || tok === 'PO NO' || tok.includes('PURCHASE ORDER')) {
        map.po = c;
        score += 2;
      } else if (tok === 'SIZE' || tok === 'GARMENT SIZE') {
        map.size = c;
        score += 2;
      } else if (tok === 'WIDTH' || tok === 'W' || tok.startsWith('WIDTH ')) {
        map.width = c;
        score += 3;
      } else if (tok === 'LENGTH' || tok === 'L' || tok.startsWith('LENGTH ')) {
        map.length = c;
        score += 3;
      } else if (
        tok === 'FLAP' ||
        tok === 'FIAP' ||
        tok === 'F' ||
        tok.startsWith('FLAP ') ||
        tok.startsWith('FIAP ')
      ) {
        map.flap = c;
        score += 3;
      } else if (tok === 'GUSSET' || tok === 'G' || tok.startsWith('GUSSET ')) {
        map.gusset = c;
        score += 2;
      } else if (
        tok.includes('QTY/ POLY') ||
        tok.includes('QTY/POLY') ||
        tok.includes('PCS/POLY') ||
        tok.includes('RATIO')
      ) {
        map.ratioPoly = c;
        score += 3;
      } else if (
        tok.includes('POLY BOOKING') ||
        tok.includes('BOOKING QTY') ||
        tok.includes('REQ QTY')
      ) {
        map.bookingQty = c;
        score += 3;
      } else if (
        tok.includes('GARMENT') ||
        tok === 'QTY' ||
        tok === 'ORDER QTY' ||
        tok === 'PCS'
      ) {
        if (map.garmentQty === -1) {
          map.garmentQty = c;
          score += 2;
        }
      } else if (
        tok.includes('DESCRIPTION') ||
        tok.includes('ITEM NAME') ||
        tok.includes('POLY SIZE')
      ) {
        map.description = c;
        score += 2;
      }
    });

    if (score > bestScore && (map.width !== -1 || map.length !== -1 || map.description !== -1)) {
      bestScore = score;
      bestRowIdx = r;
      bestMap = map;
    }
  }

  return { headerRowIdx: bestRowIdx, map: bestMap, score: bestScore };
}

function extractRowsFromMatrix(
  matrix,
  headerRowIdx,
  map,
  fallbackFileName = '',
  activeExtraPct = 0,
  activeRounding = 'round'
) {
  const extracted = [];
  let lastStyle = '';
  let lastIal = '';
  let lastPo = '';
  let lastTpo = '';

  const fileIalMatch = fallbackFileName.match(/IAL[-\s_]*(\d+)/i);
  const filePoMatch = fallbackFileName.match(/(?:^|[^T])PO[-\s_]*(\d+)/i);
  const fileTpoMatch = fallbackFileName.match(/TPO[-\s_]*([A-Z0-9-]+)/i);
  if (fileIalMatch) lastIal = fileIalMatch[1];
  if (filePoMatch) lastPo = filePoMatch[1];
  if (fileTpoMatch) lastTpo = fileTpoMatch[1];

  for (let r = headerRowIdx + 1; r < matrix.length; r++) {
    const row = matrix[r] || [];
    const joined = row
      .map((v) => String(v ?? '').trim())
      .join(' ')
      .toUpperCase();
    if (!joined.replace(/\s+/g, '')) continue;
    if (joined.includes('TOTAL') || joined.includes('GRAND TOTAL') || joined.includes('SUB TOTAL'))
      continue;

    if (map.style !== -1 && String(row[map.style] ?? '').trim() !== '') {
      lastStyle = String(row[map.style]).trim();
    }
    if (map.ial !== -1 && String(row[map.ial] ?? '').trim() !== '') {
      lastIal = String(row[map.ial]).trim();
    }
    if (map.po !== -1 && String(row[map.po] ?? '').trim() !== '') {
      lastPo = String(row[map.po]).trim();
    }
    if (map.tpo !== -1 && String(row[map.tpo] ?? '').trim() !== '') {
      lastTpo = String(row[map.tpo]).trim();
    }

    const sizeVal = map.size !== -1 ? String(row[map.size] ?? '').trim() : '';
    let w = map.width !== -1 ? cleanNum(row[map.width]) : 0;
    let l = map.length !== -1 ? cleanNum(row[map.length]) : 0;
    let f = map.flap !== -1 ? cleanNum(row[map.flap]) : 0;
    let g = map.gusset !== -1 ? cleanNum(row[map.gusset]) : 0;

    if ((!w || !l) && map.description !== -1) {
      const descRaw = String(row[map.description] ?? '');
      const dimMatch = descRaw.match(
        /(\d+(?:\.\d+)?)\s*[xX×*]\s*(\d+(?:\.\d+)?)(?:\s*\+\s*(\d+(?:\.\d+)?))?(?:\s*\+\s*(\d+(?:\.\d+)?))?/
      );
      if (dimMatch) {
        w = cleanNum(dimMatch[1]);
        l = cleanNum(dimMatch[2]);
        f = cleanNum(dimMatch[3]);
        g = cleanNum(dimMatch[4]);
      }
    }

    if (!w && !l) continue;

    const ratio = map.ratioPoly !== -1 ? cleanNum(row[map.ratioPoly]) || 1 : 1;
    const garmentQty = map.garmentQty !== -1 ? cleanNum(row[map.garmentQty]) : 0;
    const directBooking = map.bookingQty !== -1 ? cleanNum(row[map.bookingQty]) : 0;

    let finalQty = 0;
    let baseForRecalc = 0;

    if (directBooking > 0) {
      baseForRecalc = directBooking;
      finalQty = computeBookingQty(directBooking, 1, activeExtraPct, activeRounding);
    } else if (garmentQty > 0) {
      baseForRecalc = garmentQty;
      finalQty = computeBookingQty(garmentQty, ratio, activeExtraPct, activeRounding);
    } else {
      continue;
    }

    if (finalQty <= 0) continue;

    extracted.push(
      createErpRow({
        _baseQty: baseForRecalc,
        _ratioPerPoly: directBooking > 0 ? 1 : ratio,
        _hasDirectBookingQty: false,
        KeyEntry1: lastStyle,
        KeyEntry2: '',
        KeyEntry3: lastPo,
        KeyEntry4: lastTpo,
        KeyEntry5: lastIal,
        KeyEntry6: sizeVal,
        width: w,
        length: l,
        flap: f,
        gusset: g,
        BreakDownQTY: finalQty,
      })
    );
  }

  return extracted;
}

function parseFreeTextToRows(text, fileName = '', extraPercent = 0, rounding = 'round') {
  const lines = String(text || '').split(/\r?\n/);
  const extracted = [];
  const fileIalMatch = fileName.match(/IAL[-\s_]*(\d+)/i);
  const filePoMatch = fileName.match(/(?:^|[^T])PO[-\s_]*(\d+)/i);
  const fileTpoMatch = fileName.match(/TPO[-\s_]*([A-Z0-9-]+)/i);
  const ial = fileIalMatch ? fileIalMatch[1] : '';
  const po = filePoMatch ? filePoMatch[1] : '';
  const tpo = fileTpoMatch ? fileTpoMatch[1] : '';

  lines.forEach((line) => {
    const clean = line.trim();
    if (!clean) return;
    const m = clean.match(
      /\b(3XS|2XS|XXS|XS|S|M|L|XL|XXL|2XL|3XL|4XL|3X|2X|\d{1,2})\b.*?(\d+(?:\.\d+)?)\s*[xX×*]\s*(\d+(?:\.\d+)?)(?:\s*\+\s*(\d+(?:\.\d+)?))?.*?(\d[\d,]*(?:\.\d+)?)\s*$/i
    );
    if (m) {
      const size = m[1].toUpperCase();
      const w = cleanNum(m[2]);
      const l = cleanNum(m[3]);
      const f = cleanNum(m[4]);
      const qtyRaw = cleanNum(m[5]);
      if (w > 0 && l > 0 && qtyRaw > 0) {
        const bookingQty = computeBookingQty(qtyRaw, 1, extraPercent, rounding);
        extracted.push(
          createErpRow({
            _baseQty: qtyRaw,
            _ratioPerPoly: 1,
            KeyEntry2: '',
            KeyEntry3: po,
            KeyEntry4: tpo,
            KeyEntry5: ial,
            KeyEntry6: size,
            width: w,
            length: l,
            flap: f,
            BreakDownQTY: bookingQty,
          })
        );
      }
    }
  });

  return extracted;
}

function loadTesseractScript() {
  if (window.Tesseract) return Promise.resolve(window.Tesseract);
  return new Promise((resolve, reject) => {
    const urls = [
      'https://cdn.jsdelivr.net/npm/tesseract.js@5.0.5/dist/tesseract.min.js',
      'https://unpkg.com/tesseract.js@5.0.5/dist/tesseract.min.js',
    ];
    let idx = 0;
    function tryNext() {
      if (idx >= urls.length) {
        reject(new Error('OCR engine could not be loaded. Check internet connection.'));
        return;
      }
      const s = document.createElement('script');
      s.src = urls[idx++];
      s.async = true;
      s.onload = () => resolve(window.Tesseract);
      s.onerror = () => {
        s.remove();
        tryNext();
      };
      document.head.appendChild(s);
    }
    tryNext();
  });
}

/* ========================================================================
   4. MAIN REACT COMPONENT
   ======================================================================== */
export default function InterstoffReitmensPolyTool() {
  const [rows, setRows] = useState([]);
  const [exportPrefix, setExportPrefix] = useState('G');
  const [extraPercent, setExtraPercent] = useState(DEFAULT_POLY_CONFIG.defaultExtraPercent);
  const [rounding, setRounding] = useState(DEFAULT_POLY_CONFIG.defaultRounding);
  const [uploadedFileNames, setUploadedFileNames] = useState([]);
  const [columns, setColumns] = useState(INITIAL_ERP_COLUMNS);
  const [showAllColumns, setShowAllColumns] = useState(false);
  const [colPickerOpen, setColPickerOpen] = useState(false);
  const [isDragOver, setIsDragOver] = useState(false);

  // Toast & Processing modal state
  const [toast, setToast] = useState({
    visible: true,
    type: 'info',
    message: 'Ready. Upload a buyer file to begin.',
  });
  const [processing, setProcessing] = useState({
    visible: false,
    title: 'Processing File...',
    sub: 'Detecting headers and polybag dimensions',
  });

  // Manual Column Mapper fallback state
  const [manualMapper, setManualMapper] = useState({
    visible: false,
    matrix: null,
    headerRow: 1,
    style: -1,
    ial: -1,
    po: -1,
    tpo: -1,
    size: -1,
    width: -1,
    length: -1,
    flap: -1,
    ratioPoly: -1,
    garmentQty: -1,
  });

  const fileInputRef = useRef(null);
  const colPickerRef = useRef(null);

  useEffect(() => {
    const handleOutsideClick = (e) => {
      if (colPickerRef.current && !colPickerRef.current.contains(e.target)) {
        setColPickerOpen(false);
      }
    };
    document.addEventListener('click', handleOutsideClick);
    return () => document.removeEventListener('click', handleOutsideClick);
  }, []);

  const showToast = (message, type = 'info') => {
    setToast({ visible: true, type, message });
  };

  /* -------------------- Derived Summaries & KPIs -------------------- */
  const kpis = useMemo(() => {
    const uniqueSet = new Set(
      rows.map((r) => String(r.KeyEntry9 ?? '').trim()).filter(Boolean)
    );
    const totalQty = rows.reduce((sum, r) => sum + cleanNum(r.BreakDownQTY), 0);
    return {
      totalRows: rows.length,
      uniqueSizes: uniqueSet.size,
      totalQty,
    };
  }, [rows]);

  const ialSummaryList = useMemo(() => {
    const groups = new Map();
    rows.forEach((row) => {
      const ial = String(row.KeyEntry5 ?? '').trim();
      if (!groups.has(ial)) {
        groups.set(ial, {
          ial,
          styles: new Set(),
          pos: new Set(),
          rowCount: 0,
          totalQty: 0,
          tpo: String(row.KeyEntry4 ?? '').trim(),
        });
      }
      const g = groups.get(ial);
      g.rowCount += 1;
      g.totalQty += cleanNum(row.BreakDownQTY);
      if (row.KeyEntry1 && String(row.KeyEntry1).trim()) {
        g.styles.add(String(row.KeyEntry1).trim());
      }
      if (row.KeyEntry3 && String(row.KeyEntry3).trim()) {
        g.pos.add(String(row.KeyEntry3).trim());
      }
      if (!g.tpo && row.KeyEntry4 && String(row.KeyEntry4).trim()) {
        g.tpo = String(row.KeyEntry4).trim();
      }
    });
    return Array.from(groups.values());
  }, [rows]);

  const descriptionSummaryList = useMemo(() => {
    const groups = new Map();
    rows.forEach((row) => {
      const desc = String(row.KeyEntry9 ?? '').trim();
      if (!groups.has(desc)) {
        groups.set(desc, {
          description: desc,
          rowCount: 0,
          totalQty: 0,
          sampleNo: String(row.SampleNo ?? ''),
          price: truncateFourDecimals(row.Price),
        });
      }
      const g = groups.get(desc);
      g.rowCount += 1;
      g.totalQty += cleanNum(row.BreakDownQTY);
    });
    return Array.from(groups.values());
  }, [rows]);

  const visibleColumns = useMemo(() => {
    if (showAllColumns) return columns;
    return columns.filter((c) => c.visible);
  }, [columns, showAllColumns]);

  /* -------------------- File Ingestion -------------------- */
  const ingestSingleFile = async (file, pct, roundMode) => {
    const name = file.name || 'uploaded_file';
    const ext = name.split('.').pop().toLowerCase();

    if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') {
      const buffer = await file.arrayBuffer();
      const workbook = XLSX.read(buffer, { type: 'array' });
      let allRows = [];

      for (const sheetName of workbook.SheetNames) {
        const sheet = workbook.Sheets[sheetName];
        const matrix = sheetToResolvedMatrix(sheet);
        if (!matrix.length) continue;
        const detected = detectHeaderMapping(matrix);
        if (detected.headerRowIdx !== -1 && detected.map) {
          const extracted = extractRowsFromMatrix(
            matrix,
            detected.headerRowIdx,
            detected.map,
            name,
            pct,
            roundMode
          );
          allRows = allRows.concat(extracted);
        }
      }

      if (allRows.length === 0) {
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        const matrix = sheetToResolvedMatrix(firstSheet);
        setManualMapper((prev) => ({
          ...prev,
          visible: true,
          matrix,
          headerRow: 1,
          style: -1,
          ial: -1,
          po: -1,
          tpo: -1,
          size: -1,
          width: -1,
          length: -1,
          flap: -1,
          ratioPoly: -1,
          garmentQty: -1,
        }));
        showToast(
          `Could not auto-match headers in "${name}". Use the Quick Column Mapper below.`,
          'warning'
        );
      }
      return allRows;
    }

    if (ext === 'pdf') {
      const buffer = await file.arrayBuffer();
      const pdf = await pdfjsLib.getDocument({ data: buffer }).promise;
      let fullText = '';
      for (let p = 1; p <= pdf.numPages; p++) {
        const page = await pdf.getPage(p);
        const content = await page.getTextContent();
        fullText += content.items.map((it) => it.str).join(' ') + '\n';
      }
      return parseFreeTextToRows(fullText, name, pct, roundMode);
    }

    if (['png', 'jpg', 'jpeg', 'webp'].includes(ext)) {
      const Tesseract = await loadTesseractScript();
      const res = await Tesseract.recognize(file, 'eng');
      return parseFreeTextToRows(res?.data?.text || '', name, pct, roundMode);
    }

    throw new Error(`Unsupported file type: .${ext}`);
  };

  const handleFilesUpload = async (fileList) => {
    const files = Array.from(fileList || []);
    if (!files.length) return;

    const resetPct = DEFAULT_POLY_CONFIG.defaultExtraPercent;
    setExtraPercent(resetPct);
    setManualMapper((prev) => ({ ...prev, visible: false, matrix: null }));
    setProcessing({
      visible: true,
      title: `Processing ${files.length} File(s)...`,
      sub: 'Replacing previous data & extracting poly booking quantities',
    });

    let combinedRows = [];
    const loadedNames = [];

    try {
      for (const file of files) {
        const extracted = await ingestSingleFile(file, resetPct, rounding);
        if (extracted && extracted.length > 0) {
          combinedRows = combinedRows.concat(extracted);
          if (!loadedNames.includes(file.name)) {
            loadedNames.push(file.name);
          }
        }
      }

      if (combinedRows.length > 0) {
        combinedRows = applySequentialSampleNumbers(combinedRows);
      }

      setRows(combinedRows);
      setUploadedFileNames(loadedNames);

      if (combinedRows.length > 0) {
        showToast(`Loaded ${combinedRows.length} polybag row(s) from Poly Booking QTY.`, 'success');
      }
    } catch (err) {
      console.error(err);
      setRows([]);
      setUploadedFileNames([]);
      showToast(err.message || 'Error reading uploaded file.', 'error');
    } finally {
      setProcessing((prev) => ({ ...prev, visible: false }));
    }
  };

  const handleApplyManualMap = () => {
    if (!manualMapper.matrix) return;
    const hRow = Math.max(0, (parseInt(manualMapper.headerRow, 10) || 1) - 1);
    const customMap = {
      style: parseInt(manualMapper.style, 10),
      ial: parseInt(manualMapper.ial, 10),
      po: parseInt(manualMapper.po, 10),
      tpo: parseInt(manualMapper.tpo, 10),
      size: parseInt(manualMapper.size, 10),
      width: parseInt(manualMapper.width, 10),
      length: parseInt(manualMapper.length, 10),
      flap: parseInt(manualMapper.flap, 10),
      gusset: -1,
      ratioPoly: parseInt(manualMapper.ratioPoly, 10),
      garmentQty: parseInt(manualMapper.garmentQty, 10),
      bookingQty: -1,
      description: -1,
    };

    const extracted = extractRowsFromMatrix(
      manualMapper.matrix,
      hRow,
      customMap,
      '',
      extraPercent,
      rounding
    );

    if (extracted.length > 0) {
      const sequenced = applySequentialSampleNumbers(extracted);
      setRows(sequenced);
      setManualMapper((prev) => ({ ...prev, visible: false }));
      showToast(`Loaded ${sequenced.length} row(s) with sequential Sample Nos.`, 'success');
    } else {
      showToast('No valid dimension & quantity rows found with those selected columns.', 'warning');
    }
  };

  /* -------------------- Calculations & Summary Sync -------------------- */
  const recalculateRows = (targetPct, targetRounding) => {
    setRows((prev) =>
      prev.map((row) => {
        if (!row._hasDirectBookingQty && row._baseQty > 0) {
          return {
            ...row,
            BreakDownQTY: computeBookingQty(
              row._baseQty,
              row._ratioPerPoly,
              targetPct,
              targetRounding
            ),
          };
        }
        return row;
      })
    );
  };

  const handleRoundingChange = (newMode) => {
    setRounding(newMode);
    recalculateRows(extraPercent, newMode);
    const labels = {
      round: 'Nearest (72.65 → 73)',
      floor: 'Round Down (72.65 → 72)',
      ceil: 'Round Up (72.35 → 73)',
      exact: 'Exact Number (72.65)',
    };
    showToast(`Rounding mode switched to: ${labels[newMode] || newMode}`, 'info');
  };

  const handleApplyExtraPercent = () => {
    recalculateRows(extraPercent, rounding);
    showToast(`Applied ${extraPercent}% extra (${rounding}) to all rows.`, 'info');
  };

  const handleClearAll = () => {
    setRows([]);
    setUploadedFileNames([]);
    setExtraPercent(DEFAULT_POLY_CONFIG.defaultExtraPercent);
    setManualMapper((prev) => ({ ...prev, visible: false, matrix: null }));
    showToast('Workspace cleared.', 'info');
  };

  const handleIalSummaryChange = (origIal, field, value, notify = false) => {
    const cleanVal = String(value ?? '').trim();
    setRows((prev) =>
      prev.map((row) => {
        const currentIal = String(row.KeyEntry5 ?? '').trim();
        if (currentIal === origIal) {
          return { ...row, [field]: cleanVal };
        }
        return row;
      })
    );
    if (notify) {
      showToast(
        field === 'KeyEntry4'
          ? `Updated TPO for IAL "${origIal || 'Blank'}" across all matching rows.`
          : 'Updated IAL across all matching rows.',
        'info'
      );
    }
  };

  const handleDescriptionSummaryChange = (origDesc, field, value) => {
    setRows((prev) =>
      prev.map((row) => {
        const currentDesc = String(row.KeyEntry9 ?? '').trim();
        if (currentDesc === origDesc) {
          if (field === 'Price') {
            return { ...row, Price: truncateFourDecimals(value) };
          }
          return { ...row, [field]: String(value) };
        }
        return row;
      })
    );
    showToast('Updated all matching rows from Unique Description Summary.', 'info');
  };

  /* -------------------- ERP Grid Inline Editing & Resizing -------------------- */
  const handleGridCellChange = (rowId, key, value) => {
    setRows((prev) =>
      prev.map((row) => {
        if (row.id !== rowId) return row;
        if (
          key === 'ProductCategoryName' ||
          key === 'ProductSubCategoryName' ||
          key === 'SampleName'
        ) {
          return { ...row, [key]: '' };
        }
        if (key === 'BreakDownQTY') {
          const rawQty = Math.max(0, cleanNum(value));
          const updatedQty =
            rounding === 'exact' ? parseFloat(rawQty.toFixed(4)) : Math.round(rawQty);
          return {
            ...row,
            BreakDownQTY: updatedQty,
            _hasDirectBookingQty: true,
          };
        }
        if (key === 'Price') {
          return { ...row, Price: truncateFourDecimals(value) };
        }
        return { ...row, [key]: value };
      })
    );
  };

  const handleAddRow = () => {
    setRows((prev) => {
      const next = [
        ...prev,
        createErpRow({ width: 10, length: 14, flap: 2.5, BreakDownQTY: 0 }),
      ];
      return applySequentialSampleNumbers(next);
    });
  };

  const handleDeleteRow = (rowId) => {
    setRows((prev) => prev.filter((r) => r.id !== rowId));
  };

  const startColumnResize = (e, colKey, currentWidth) => {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.pageX;

    const onMouseMove = (moveEvent) => {
      const newWidth = Math.max(60, currentWidth + (moveEvent.pageX - startX));
      setColumns((prev) =>
        prev.map((c) => (c.key === colKey ? { ...c, width: newWidth } : c))
      );
    };

    const onMouseUp = () => {
      document.removeEventListener('mousemove', onMouseMove);
      document.removeEventListener('mouseup', onMouseUp);
    };

    document.addEventListener('mousemove', onMouseMove);
    document.addEventListener('mouseup', onMouseUp);
  };

  /* -------------------- Excel Export (Sheet1 + Sample Sheet2) -------------------- */
  const handleExportExcel = () => {
    if (rows.length === 0) {
      showToast('No rows available to export. Please upload a file or add rows first.', 'warning');
      return;
    }

    try {
      const wb = XLSX.utils.book_new();

      // Row 1: Exact ERP Headers (PriceUnit exported as 'Price')
      const headers = columns.map((c) => (c.key === 'PriceUnit' ? 'Price' : c.key));
      // Row 2: Blank separator row (matches red divider row in ERP template)
      const blankDividerRow = Array(columns.length).fill('');

      const dataRows = rows.map((row) =>
        columns.map((col) => {
          if (
            col.key === 'ProductCategoryName' ||
            col.key === 'ProductSubCategoryName' ||
            col.key === 'SampleName'
          ) {
            return '';
          }
          if (col.key === 'KeyEntry2') return '';
          if (col.key === 'SampleNo') return String(row.SampleNo ?? '').trim();
          if (col.key === 'BreakDownQTY') return cleanNum(row[col.key]);
          if (col.key === 'Base') return String(row[col.key] || 'PC');
          if (col.key === 'Price') return truncateFourDecimals(row[col.key]);
          if (col.key === 'PriceUnit') return String(row[col.key] || '/DZ');

          const v = row[col.key];
          if (v === undefined || v === null || v === '') return '';
          const strVal = String(v).trim();
          if ((col.key === 'KeyEntry3' || col.key === 'KeyEntry5') && /^\d+$/.test(strVal)) {
            return Number(strVal);
          }
          return strVal;
        })
      );

      const aoaSheet1 = [headers, blankDividerRow, ...dataRows];
      const ws1 = XLSX.utils.aoa_to_sheet(aoaSheet1);

      // Apply column widths & number formats
      ws1['!cols'] = columns.map((c) => ({
        wch: Math.max(10, Math.round((c.width || 110) / 7.5)),
      }));

      for (let r = 0; r < dataRows.length; r++) {
        const excelRowIdx = r + 2; // 0-indexed (Row 3 in Excel)
        const qtyAddr = XLSX.utils.encode_cell({ r: excelRowIdx, c: 19 }); // Col T (BreakDownQTY)
        if (ws1[qtyAddr]) {
          const qv = cleanNum(rows[r].BreakDownQTY);
          ws1[qtyAddr].z = Number.isInteger(qv) ? '#,##0' : '#,##0.####';
        }
        const priceAddr = XLSX.utils.encode_cell({ r: excelRowIdx, c: 21 }); // Col V (Price)
        if (ws1[priceAddr]) {
          const pv = truncateFourDecimals(rows[r].Price);
          ws1[priceAddr].z = pv === 0 ? '0' : '0.0000';
        }
      }

      XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');

      // Sheet2: Sample Template Headers
      const ws2 = XLSX.utils.aoa_to_sheet([SAMPLE_SHEET2_HEADERS]);
      ws2['!cols'] = SAMPLE_SHEET2_HEADERS.map(() => ({ wch: 20 }));
      XLSX.utils.book_append_sheet(wb, ws2, 'Sheet2');

      const prefix = (exportPrefix || 'G').trim() || 'G';
      const outFileName = `${prefix}-Poly.xlsx`;
      XLSX.writeFile(wb, outFileName);

      showToast(`Exported "${outFileName}" with Sheet1 & sample Sheet2.`, 'success');
    } catch (err) {
      console.error(err);
      showToast('Export failed: ' + (err.message || 'Unknown error'), 'error');
    }
  };

  /* -------------------- Manual Mapper Options Helper -------------------- */
  const mapperColumnOptions = useMemo(() => {
    if (!manualMapper.matrix) return [];
    const maxCols = manualMapper.matrix.reduce((m, r) => Math.max(m, r.length), 0);
    const sampleRow = manualMapper.matrix.find((r) => r.filter(Boolean).length >= 3) || [];
    return Array.from({ length: maxCols }, (_, c) => {
      const colLetter = XLSX.utils.encode_col(c);
      const preview = String(sampleRow[c] ?? '').slice(0, 18);
      return {
        value: c,
        label: `Col ${colLetter}${preview ? ` (${preview})` : ''}`,
      };
    });
  }, [manualMapper.matrix]);

  const effectivePrefix = (exportPrefix || 'G').trim() || 'G';

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased pb-12">
      {/* Hidden File Input */}
      <input
        ref={fileInputRef}
        type="file"
        multiple
        className="hidden"
        onChange={(e) => {
          if (e.target.files && e.target.files.length > 0) {
            handleFilesUpload(e.target.files);
            e.target.value = '';
          }
        }}
      />

      <div className="max-w-[1600px] mx-auto px-4 sm:px-6 pt-5 space-y-5">
        {/* Hero Header Card */}
        <header className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-5">
            <div className="space-y-2.5">
              <Link
                to="/buyer/interstoff"
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-indigo-300 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Interstoff Workspace
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-11 h-11 rounded-2xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center font-mono font-bold text-indigo-300 text-base shrink-0">
                  PF
                </div>
                <div>
                  <h1 className="text-xl sm:text-2xl font-bold tracking-tight text-white">
                    PolyFlow ERP — Interstoff Reitmans Polybag Automation
                  </h1>
                  <p className="text-xs sm:text-sm text-slate-300 mt-0.5">
                    Auto-Detect Excel, PDF & Images • Auto 12-Sample Sequence (POLY004768–POLY004779) • 23-Col ERP Export
                  </p>
                </div>
              </div>
            </div>

            {/* Export Controls */}
            <div className="flex flex-wrap items-center gap-3 bg-white/5 border border-white/10 rounded-2xl p-3">
              <div className="flex items-center gap-2 bg-slate-900/80 border border-slate-700 rounded-xl px-3 py-1.5">
                <label
                  htmlFor="exportPrefixInput"
                  className="text-xs font-medium text-slate-300 whitespace-nowrap"
                >
                  Export Prefix:
                </label>
                <input
                  id="exportPrefixInput"
                  type="text"
                  maxLength={15}
                  value={exportPrefix}
                  onChange={(e) => setExportPrefix(e.target.value)}
                  className="w-16 bg-slate-950 border border-slate-600 rounded-lg px-2 py-1 text-center font-mono text-xs font-bold text-white focus:outline-none focus:ring-2 focus:ring-indigo-500"
                />
              </div>

              <span className="font-mono text-xs text-indigo-200 bg-indigo-500/20 border border-indigo-400/30 px-3 py-1.5 rounded-xl">
                {effectivePrefix}-Poly.xlsx
              </span>

              <button
                type="button"
                onClick={handleExportExcel}
                className="inline-flex items-center gap-2 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs sm:text-sm font-semibold shadow-sm transition-colors cursor-pointer"
              >
                <FileSpreadsheet className="w-4 h-4" />
                Export ERP Excel
              </button>
            </div>
          </div>
        </header>

        {/* Status Toast */}
        {toast.visible && (
          <div
            role="status"
            className={`flex items-center justify-between gap-3 px-4 py-3 rounded-2xl border text-xs sm:text-sm font-medium shadow-xs ${
              toast.type === 'success'
                ? 'bg-emerald-50 border-emerald-200 text-emerald-800'
                : toast.type === 'warning'
                ? 'bg-amber-50 border-amber-200 text-amber-800'
                : toast.type === 'error'
                ? 'bg-rose-50 border-rose-200 text-rose-800'
                : 'bg-indigo-50 border-indigo-200 text-indigo-800'
            }`}
          >
            <div className="flex items-center gap-2.5">
              {toast.type === 'success' && <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />}
              {toast.type === 'warning' && <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0" />}
              {toast.type === 'error' && <AlertTriangle className="w-4 h-4 text-rose-600 shrink-0" />}
              {toast.type === 'info' && <Info className="w-4 h-4 text-indigo-600 shrink-0" />}
              <span>{toast.message}</span>
            </div>
            <button
              type="button"
              onClick={() => setToast((prev) => ({ ...prev, visible: false }))}
              className="p-1 rounded-lg hover:bg-black/5 transition-colors cursor-pointer"
              aria-label="Close notification"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        )}

        {/* Top Grid: Dropzone + KPIs & Wastage Controls */}
        <section className="grid grid-cols-1 lg:grid-cols-12 gap-5">
          {/* File Dropzone */}
          <div
            onClick={() => fileInputRef.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              e.stopPropagation();
              setIsDragOver(true);
            }}
            onDragLeave={(e) => {
              e.preventDefault();
              e.stopPropagation();
              setIsDragOver(false);
            }}
            onDrop={(e) => {
              e.preventDefault();
              e.stopPropagation();
              setIsDragOver(false);
              if (e.dataTransfer?.files?.length > 0) {
                handleFilesUpload(e.dataTransfer.files);
              }
            }}
            className={`lg:col-span-7 rounded-2xl border-2 border-dashed p-5 sm:p-6 flex flex-col sm:flex-row items-start sm:items-center justify-between gap-4 cursor-pointer transition-all shadow-xs ${
              isDragOver
                ? 'border-indigo-500 bg-indigo-50/70'
                : 'border-slate-300 bg-white hover:border-indigo-400 hover:bg-slate-50/70'
            }`}
          >
            <div className="flex items-start gap-4">
              <div className="w-12 h-12 rounded-2xl bg-indigo-50 border border-indigo-100 text-indigo-600 flex items-center justify-center shrink-0">
                <Upload className="w-6 h-6" />
              </div>
              <div className="space-y-1.5">
                <h2 className="text-sm sm:text-base font-bold text-slate-900">
                  Drop Buyer File(s) Here or Click to Browse
                </h2>
                <p className="text-xs text-slate-500">
                  Uploading new file(s) automatically replaces previous data.
                </p>
                <div className="flex flex-wrap gap-1.5 pt-1">
                  {['.XLSX / .XLS', '.CSV', '.PDF', '.PNG / .JPG (OCR)'].map((fmt) => (
                    <span
                      key={fmt}
                      className="font-mono text-[11px] font-semibold px-2.5 py-0.5 rounded-full bg-slate-100 text-slate-600 border border-slate-200"
                    >
                      {fmt}
                    </span>
                  ))}
                </div>
                {uploadedFileNames.length > 0 && (
                  <div className="inline-block mt-1.5 px-2.5 py-1 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-700 text-xs font-semibold">
                    Loaded: {uploadedFileNames.join(', ')}
                  </div>
                )}
              </div>
            </div>

            <span className="inline-flex items-center justify-center px-4 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs sm:text-sm font-semibold shrink-0 transition-colors">
              Browse Files
            </span>
          </div>

          {/* KPIs & Calculation Settings */}
          <div className="lg:col-span-5 bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs flex flex-col justify-between gap-4">
            <div className="grid grid-cols-3 gap-3">
              <div className="bg-slate-50 border border-slate-200/80 rounded-xl p-3">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                  Total ERP Rows
                </div>
                <div className="text-lg sm:text-xl font-bold font-mono text-slate-900 mt-0.5">
                  {kpis.totalRows.toLocaleString()}
                </div>
              </div>
              <div className="bg-slate-50 border border-slate-200/80 rounded-xl p-3">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                  Unique Poly Sizes
                </div>
                <div className="text-lg sm:text-xl font-bold font-mono text-slate-900 mt-0.5">
                  {kpis.uniqueSizes.toLocaleString()}
                </div>
              </div>
              <div className="bg-slate-50 border border-slate-200/80 rounded-xl p-3">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                  Total BreakDown QTY
                </div>
                <div className="text-lg sm:text-xl font-bold font-mono text-indigo-600 mt-0.5">
                  {formatQtyDisplay(kpis.totalQty)}
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-end gap-2.5 pt-3 border-t border-slate-100">
              <div className="flex flex-col gap-1">
                <label
                  htmlFor="extraPercentInput"
                  className="text-[11px] font-semibold text-slate-600"
                >
                  Wastage / Extra %
                </label>
                <input
                  id="extraPercentInput"
                  type="number"
                  min={0}
                  max={100}
                  step={0.5}
                  value={extraPercent}
                  onChange={(e) => setExtraPercent(cleanNum(e.target.value))}
                  className="w-24 px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 font-mono text-xs sm:text-sm focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                />
              </div>

              <div className="flex flex-col gap-1">
                <label
                  htmlFor="roundingSelect"
                  className="text-[11px] font-semibold text-slate-600"
                >
                  Rounding Rule
                </label>
                <select
                  id="roundingSelect"
                  value={rounding}
                  onChange={(e) => handleRoundingChange(e.target.value)}
                  className="px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 text-xs sm:text-sm focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                >
                  <option value="round">Nearest (72.65 → 73)</option>
                  <option value="floor">Round Down (72.65 → 72)</option>
                  <option value="ceil">Round Up (72.35 → 73)</option>
                  <option value="exact">Exact Number (72.65)</option>
                </select>
              </div>

              <button
                type="button"
                onClick={handleApplyExtraPercent}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-slate-900 hover:bg-indigo-600 text-white text-xs font-semibold transition-colors cursor-pointer"
              >
                <Calculator className="w-3.5 h-3.5" />
                Apply %
              </button>

              <button
                type="button"
                onClick={handleClearAll}
                className="ml-auto inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl border border-rose-200 text-rose-600 hover:bg-rose-50 text-xs font-semibold transition-colors cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
                Clear All
              </button>
            </div>
          </div>
        </section>

        {/* Fallback Manual Column Mapper */}
        {manualMapper.visible && (
          <section className="bg-amber-50/90 border border-amber-300 rounded-2xl p-5 sm:p-6 shadow-xs space-y-4">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div>
                <h3 className="text-sm font-bold text-amber-900 flex items-center gap-2">
                  <SlidersHorizontal className="w-4 h-4" />
                  Custom Header Detected — Quick Column Mapper
                </h3>
                <p className="text-xs text-amber-800 mt-0.5">
                  Select which spreadsheet columns correspond to Style, PO, Size, Dimensions, and Quantity.
                </p>
              </div>
              <button
                type="button"
                onClick={handleApplyManualMap}
                className="px-4 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold transition-colors cursor-pointer"
              >
                Extract Mapped Rows
              </button>
            </div>

            <div className="grid grid-cols-2 sm:grid-cols-3 md:grid-cols-6 gap-3">
              <div className="flex flex-col gap-1">
                <label className="text-[11px] font-semibold text-amber-900">Header Row #</label>
                <input
                  type="number"
                  min={1}
                  max={manualMapper.matrix?.length || 50}
                  value={manualMapper.headerRow}
                  onChange={(e) =>
                    setManualMapper((prev) => ({
                      ...prev,
                      headerRow: parseInt(e.target.value, 10) || 1,
                    }))
                  }
                  className="px-2.5 py-1.5 rounded-xl bg-white border border-amber-300 font-mono text-xs"
                />
              </div>

              {[
                { key: 'style', label: 'Style Column' },
                { key: 'ial', label: 'IAL Column' },
                { key: 'po', label: 'PO Column' },
                { key: 'tpo', label: 'TPO Column' },
                { key: 'size', label: 'Size Column' },
                { key: 'width', label: 'Width Column' },
                { key: 'length', label: 'Length Column' },
                { key: 'flap', label: 'Flap Column' },
                { key: 'ratioPoly', label: 'QTY/Poly Ratio' },
                { key: 'garmentQty', label: 'Garments / Booking QTY' },
              ].map((field) => (
                <div key={field.key} className="flex flex-col gap-1">
                  <label className="text-[11px] font-semibold text-amber-900">{field.label}</label>
                  <select
                    value={manualMapper[field.key]}
                    onChange={(e) =>
                      setManualMapper((prev) => ({
                        ...prev,
                        [field.key]: parseInt(e.target.value, 10),
                      }))
                    }
                    className="px-2.5 py-1.5 rounded-xl bg-white border border-amber-300 text-xs"
                  >
                    <option value={-1}>-- Ignore --</option>
                    {mapperColumnOptions.map((opt) => (
                      <option key={opt.value} value={opt.value}>
                        {opt.label}
                      </option>
                    ))}
                  </select>
                </div>
              ))}
            </div>
          </section>
        )}

        {/* Split Summary Section: Unique IAL Manager & Unique Description Summary */}
        <section className="grid grid-cols-1 xl:grid-cols-12 gap-5 items-start">
          {/* Unique IAL-Wise TPO Summary */}
          <div className="xl:col-span-5 bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
            <div className="p-5 border-b border-slate-100">
              <h3 className="text-sm sm:text-base font-bold text-slate-900">
                Unique IAL Summary (TPO Manager)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Assign or edit TPO (KeyEntry4) per unique IAL. Blank by default if absent.
              </p>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs sm:text-sm">
                <thead>
                  <tr className="bg-slate-50/90 border-b border-slate-200/80 text-[11px] font-bold uppercase tracking-wider text-slate-500">
                    <th className="py-2.5 px-3 w-10">#</th>
                    <th className="py-2.5 px-3 w-28">Unique IAL</th>
                    <th className="py-2.5 px-3">Styles / POs</th>
                    <th className="py-2.5 px-3 w-16 text-right">Rows</th>
                    <th className="py-2.5 px-3 w-24 text-right">Total QTY</th>
                    <th className="py-2.5 px-3 w-36">TPO (KeyEntry4)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {ialSummaryList.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="py-10 px-4 text-center text-slate-500">
                        <div className="font-semibold text-slate-800 text-sm">
                          No Unique IALs Yet
                        </div>
                        <div className="text-xs mt-1">
                          Upload a buyer file to assign TPOs per IAL.
                        </div>
                      </td>
                    </tr>
                  ) : (
                    ialSummaryList.map((item, idx) => (
                      <tr key={`${item.ial}_${idx}`} className="hover:bg-slate-50/80">
                        <td className="py-2.5 px-3 font-mono text-xs text-slate-400">
                          {idx + 1}
                        </td>
                        <td className="py-2.5 px-3">
                          <input
                            type="text"
                            value={item.ial}
                            placeholder="(Blank IAL)"
                            onChange={(e) =>
                              handleIalSummaryChange(item.ial, 'KeyEntry5', e.target.value, false)
                            }
                            onBlur={(e) =>
                              handleIalSummaryChange(item.ial, 'KeyEntry5', e.target.value, true)
                            }
                            className="w-full px-2 py-1 rounded-lg bg-slate-50 border border-slate-200 font-mono text-xs focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </td>
                        <td className="py-2.5 px-3">
                          <div className="flex flex-wrap gap-1">
                            {Array.from(item.styles).map((s) => (
                              <span
                                key={s}
                                className="font-mono text-[10.5px] font-semibold px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 border border-slate-200"
                              >
                                Style: {s}
                              </span>
                            ))}
                            {Array.from(item.pos).map((p) => (
                              <span
                                key={p}
                                className="font-mono text-[10.5px] font-semibold px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 border border-slate-200"
                              >
                                PO: {p}
                              </span>
                            ))}
                            {item.styles.size === 0 && item.pos.size === 0 && (
                              <span className="text-slate-400 text-xs">—</span>
                            )}
                          </div>
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono font-semibold text-xs">
                          {item.rowCount}
                        </td>
                        <td className="py-2.5 px-3 text-right font-mono font-bold text-indigo-600 text-xs">
                          {formatQtyDisplay(item.totalQty)}
                        </td>
                        <td className="py-2.5 px-3">
                          <input
                            type="text"
                            value={item.tpo}
                            placeholder="Enter TPO..."
                            onChange={(e) =>
                              handleIalSummaryChange(item.ial, 'KeyEntry4', e.target.value, false)
                            }
                            onBlur={(e) =>
                              handleIalSummaryChange(item.ial, 'KeyEntry4', e.target.value, true)
                            }
                            className="w-full px-2 py-1 rounded-lg bg-slate-50 border border-slate-200 font-mono text-xs focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          </div>

          {/* Unique Description Summary Table */}
          <div className="xl:col-span-7 bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
            <div className="p-5 border-b border-slate-100">
              <h3 className="text-sm sm:text-base font-bold text-slate-900">
                Unique Description Summary (Auto Sample No & Price Sync)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                1st–12th unique measurements auto-assign{' '}
                <span className="font-mono font-semibold text-slate-700">
                  POLY004768 → POLY004779
                </span>
                ; #13+ stay blank for manual entry.
              </p>
            </div>

            <div className="overflow-x-auto">
              <table className="w-full text-left border-collapse text-xs sm:text-sm">
                <thead>
                  <tr className="bg-slate-50/90 border-b border-slate-200/80 text-[11px] font-bold uppercase tracking-wider text-slate-500">
                    <th className="py-2.5 px-3 w-10">#</th>
                    <th className="py-2.5 px-3">Unique Description (KeyEntry9)</th>
                    <th className="py-2.5 px-3 w-16 text-right">Rows</th>
                    <th className="py-2.5 px-3 w-28 text-right">Total QTY</th>
                    <th className="py-2.5 px-3 w-36">Sample No (1–12)</th>
                    <th className="py-2.5 px-3 w-28 text-right">Price</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {descriptionSummaryList.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="py-10 px-4 text-center text-slate-500">
                        <div className="font-semibold text-slate-800 text-sm">
                          No Unique Descriptions Yet
                        </div>
                        <div className="text-xs mt-1">
                          Upload a buyer Excel, PDF, or Image file above to generate the live summary.
                        </div>
                      </td>
                    </tr>
                  ) : (
                    descriptionSummaryList.map((item, idx) => {
                      const isAutoRange = idx < DEFAULT_POLY_CONFIG.sampleSequenceMaxCount;
                      return (
                        <tr key={`${item.description}_${idx}`} className="hover:bg-slate-50/80">
                          <td className="py-2.5 px-3 font-mono text-xs text-slate-400">
                            {idx + 1}
                          </td>
                          <td className="py-2.5 px-3 space-y-1">
                            <span
                              className={`inline-block font-mono text-[10px] font-bold px-1.5 py-0.5 rounded border ${
                                isAutoRange
                                  ? 'bg-indigo-50 text-indigo-700 border-indigo-200'
                                  : 'bg-amber-50 text-amber-700 border-amber-200'
                              }`}
                            >
                              {isAutoRange ? `Auto #${idx + 1}` : `#${idx + 1} Manual`}
                            </span>
                            <input
                              type="text"
                              value={item.description}
                              placeholder="Polybag Description"
                              onChange={(e) =>
                                handleDescriptionSummaryChange(
                                  item.description,
                                  'KeyEntry9',
                                  e.target.value
                                )
                              }
                              className="w-full px-2 py-1 rounded-lg bg-slate-50 border border-slate-200 text-xs focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-semibold text-xs">
                            {item.rowCount}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-bold text-indigo-600 text-xs">
                            {formatQtyDisplay(item.totalQty)}
                          </td>
                          <td className="py-2.5 px-3">
                            <input
                              type="text"
                              value={item.sampleNo}
                              placeholder={isAutoRange ? 'Auto Sample No' : 'Enter Sample No...'}
                              onChange={(e) =>
                                handleDescriptionSummaryChange(
                                  item.description,
                                  'SampleNo',
                                  e.target.value
                                )
                              }
                              className="w-full px-2 py-1 rounded-lg bg-slate-50 border border-slate-200 font-mono text-xs focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                          </td>
                          <td className="py-2.5 px-3">
                            <input
                              type="number"
                              step="0.0001"
                              value={item.price}
                              placeholder="0"
                              onChange={(e) =>
                                handleDescriptionSummaryChange(
                                  item.description,
                                  'Price',
                                  e.target.value
                                )
                              }
                              className="w-full px-2 py-1 rounded-lg bg-slate-50 border border-slate-200 font-mono text-xs text-right focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </div>
        </section>

        {/* Main 23-Column Resizable & Editable ERP Grid */}
        <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
          <div className="p-5 border-b border-slate-100 flex flex-wrap items-center justify-between gap-3">
            <div>
              <h3 className="text-sm sm:text-base font-bold text-slate-900">
                ERP Booking Grid (Columns A–W • Inline Editable & Resizable)
              </h3>
              <p className="text-xs text-slate-500 mt-0.5">
                Drag any column border to resize. Click any cell to edit directly before exporting.
              </p>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => setShowAllColumns(false)}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold border transition-colors cursor-pointer ${
                  !showAllColumns
                    ? 'bg-indigo-600 text-white border-indigo-600'
                    : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                }`}
              >
                Key Columns
              </button>

              <button
                type="button"
                onClick={() => setShowAllColumns(true)}
                className={`px-3 py-1.5 rounded-xl text-xs font-semibold border transition-colors cursor-pointer ${
                  showAllColumns
                    ? 'bg-indigo-600 text-white border-indigo-600'
                    : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                }`}
              >
                All 23 Columns
              </button>

              {/* Column Visibility Dropdown */}
              <div className="relative" ref={colPickerRef}>
                <button
                  type="button"
                  onClick={() => setColPickerOpen((prev) => !prev)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-white border border-slate-200 hover:bg-slate-50 text-slate-700 text-xs font-semibold transition-colors cursor-pointer"
                >
                  <Columns className="w-3.5 h-3.5" />
                  Columns
                </button>

                {colPickerOpen && (
                  <div className="absolute right-0 mt-1.5 w-60 max-h-80 overflow-y-auto bg-white border border-slate-200 rounded-2xl shadow-lg p-2 z-30">
                    {columns.map((col, idx) => (
                      <label
                        key={col.key}
                        className="flex items-center gap-2 px-2.5 py-1.5 rounded-lg hover:bg-slate-50 text-xs cursor-pointer"
                      >
                        <input
                          type="checkbox"
                          checked={col.visible || showAllColumns}
                          onChange={(e) => {
                            const checked = e.target.checked;
                            setShowAllColumns(false);
                            setColumns((prev) =>
                              prev.map((c, cIdx) =>
                                cIdx === idx ? { ...c, visible: checked } : c
                              )
                            );
                          }}
                          className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                        />
                        <span>
                          <strong className="font-mono text-indigo-600">{col.letter}</strong> —{' '}
                          {col.label}
                        </span>
                      </label>
                    ))}
                  </div>
                )}
              </div>

              <button
                type="button"
                onClick={handleAddRow}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-slate-900 hover:bg-indigo-600 text-white text-xs font-semibold transition-colors cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                Add Row
              </button>
            </div>
          </div>

          <div className="w-full overflow-x-auto max-h-[560px] overflow-y-auto">
            <table className="table-fixed w-max min-w-full border-collapse text-xs">
              <thead className="sticky top-0 z-10 bg-slate-50/95 backdrop-blur-xs border-b border-slate-200">
                <tr>
                  <th className="w-11 py-2.5 px-2 text-center font-bold text-slate-500 border-r border-slate-200">
                    #
                  </th>
                  {visibleColumns.map((col) => (
                    <th
                      key={col.key}
                      style={{ width: `${col.width}px` }}
                      className="relative py-2.5 px-2.5 text-left font-bold text-slate-600 border-r border-slate-200 select-none whitespace-nowrap"
                    >
                      <span className="inline-block font-mono text-[10px] font-bold text-indigo-700 bg-indigo-100/80 px-1.5 py-0.5 rounded mr-1.5">
                        {col.letter}
                      </span>
                      {col.label}
                      <div
                        onMouseDown={(e) => startColumnResize(e, col.key, col.width)}
                        title="Drag to resize column"
                        className="absolute top-0 right-0 w-1.5 h-full cursor-col-resize hover:bg-indigo-500 transition-colors"
                      />
                    </th>
                  ))}
                  <th className="w-12 py-2.5 px-2 text-center font-bold text-slate-500">
                    Del
                  </th>
                </tr>
              </thead>

              <tbody className="divide-y divide-slate-100">
                {rows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={visibleColumns.length + 2}
                      className="py-12 px-4 text-center text-slate-500"
                    >
                      <div className="font-semibold text-slate-800 text-sm">
                        Workspace Ready — No Rows Loaded
                      </div>
                      <div className="text-xs mt-1">
                        Upload a buyer file or click "+ Add Row" to begin editing your ERP booking sheet.
                      </div>
                    </td>
                  </tr>
                ) : (
                  rows.map((row, rIdx) => (
                    <tr key={row.id} className="hover:bg-slate-50/80">
                      <td className="py-1.5 px-2 text-center font-mono text-[11px] text-slate-400 border-r border-slate-100">
                        {rIdx + 1}
                      </td>
                      {visibleColumns.map((col) => {
                        const isNum = Boolean(col.numeric);
                        return (
                          <td
                            key={col.key}
                            className="p-1 border-r border-slate-100"
                          >
                            <input
                              type={isNum ? 'number' : 'text'}
                              step={
                                col.key === 'Price'
                                  ? '0.0001'
                                  : col.key === 'BreakDownQTY'
                                  ? 'any'
                                  : undefined
                              }
                              value={row[col.key] ?? ''}
                              onChange={(e) =>
                                handleGridCellChange(row.id, col.key, e.target.value)
                              }
                              className={`w-full px-2 py-1 rounded-lg border border-transparent hover:border-slate-200 focus:border-indigo-400 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/20 bg-transparent text-xs ${
                                isNum ? 'text-right font-mono' : 'text-left'
                              }`}
                            />
                          </td>
                        );
                      })}
                      <td className="py-1 px-2 text-center">
                        <button
                          type="button"
                          onClick={() => handleDeleteRow(row.id)}
                          title="Delete row"
                          className="p-1 rounded-lg text-rose-500 hover:bg-rose-50 transition-colors cursor-pointer"
                        >
                          <X className="w-3.5 h-3.5" />
                        </button>
                      </td>
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </section>
      </div>

      {/* Processing Modal */}
      {processing.visible && (
        <div className="fixed inset-0 bg-slate-900/55 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl p-6 max-w-sm w-full text-center shadow-xl border border-slate-200 space-y-3">
            <Loader2 className="w-9 h-9 text-indigo-600 animate-spin mx-auto" />
            <h4 className="text-sm font-bold text-slate-900">{processing.title}</h4>
            <p className="text-xs text-slate-500">{processing.sub}</p>
          </div>
        </div>
      )}
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/interstoff-reitmens-poly'],
};
