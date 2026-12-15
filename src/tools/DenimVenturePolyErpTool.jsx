import React, { useState, useEffect, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import {
  ArrowLeft,
  FileSpreadsheet,
  Upload,
  Download,
  SlidersHorizontal,
  Plus,
  RotateCcw,
  Trash2,
  X,
  CheckCircle2,
  AlertTriangle,
  XCircle,
  Hash,
} from 'lucide-react';

// Configure PDF.js worker using the installed pdfjs-dist package
pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
  'pdfjs-dist/build/pdf.worker.min.mjs',
  import.meta.url
).toString();

const DEFAULT_MEASUREMENTS = [
  { measurement: 'PE Poly (L-57 + 5 × W-33) CM', sampleNo: 'POLY004764', price: 0, buyer: 'PIAZZA ITALIA' },
  { measurement: 'PE Poly (L-55 + 5 × W-34) CM', sampleNo: 'POLY004765', price: 0, buyer: 'PIAZZA ITALIA' },
  { measurement: 'PE Poly (L-68 × W-40) CM', sampleNo: 'POLY004766', price: 0, buyer: 'PIAZZA ITALIA' },
  { measurement: 'PE Poly (L-72 × W-38) CM', sampleNo: 'POLY004767', price: 0, buyer: 'PIAZZA ITALIA' },
];

const DEFAULT_SAMPLE_START = 'POLY004780';
const DEFAULT_SAMPLE_COUNT = 20;

const PARTY_NAME = "DENIM VENTURE & FASHION INT'L";
const STORAGE_KEY_RULES = 'dvfi_poly_master_rules_v1';
const STORAGE_KEY_SEQ = 'dvfi_poly_sample_seq_v1';

// Exact 23-column schema matching G-Poly.xlsx Sheet1 (including duplicate 'Price' header)
const G_POLY_COLUMNS = [
  { key: 'CompanyName', label: 'CompanyName', width: 130, isNumber: false },
  { key: 'CustomerName', label: 'CustomerName', width: 190, isNumber: false },
  { key: 'Production', label: 'Production', width: 110, isNumber: false },
  { key: 'BuyerName', label: 'BuyerName', width: 150, isNumber: false },
  { key: 'BrandName', label: 'BrandName', width: 120, isNumber: false },
  { key: 'ProductCategoryName', label: 'ProductCategoryName', width: 155, isNumber: false },
  { key: 'ProductSubCategoryName', label: 'ProductSubCategoryName', width: 170, isNumber: false },
  { key: 'CustomerReferenceNo', label: 'CustomerReferenceNo', width: 165, isNumber: false },
  { key: 'SampleName', label: 'SampleName', width: 130, isNumber: false },
  { key: 'SampleNo', label: 'SampleNo', width: 130, isNumber: false },
  { key: 'KeyEntry1', label: 'KeyEntry1', width: 110, isNumber: false },
  { key: 'KeyEntry2', label: 'KeyEntry2', width: 95, isNumber: false },
  { key: 'KeyEntry3', label: 'KeyEntry3', width: 95, isNumber: false },
  { key: 'KeyEntry4', label: 'KeyEntry4', width: 95, isNumber: false },
  { key: 'KeyEntry5', label: 'KeyEntry5', width: 95, isNumber: false },
  { key: 'KeyEntry6', label: 'KeyEntry6', width: 95, isNumber: false },
  { key: 'KeyEntry7', label: 'KeyEntry7', width: 95, isNumber: false },
  { key: 'KeyEntry8', label: 'KeyEntry8', width: 95, isNumber: false },
  { key: 'KeyEntry9', label: 'KeyEntry9', width: 250, isNumber: false },
  { key: 'BreakDownQTY', label: 'BreakDownQTY', width: 125, isNumber: true },
  { key: 'Base', label: 'Base', width: 80, isNumber: false },
  { key: 'PriceValue', label: 'Price', width: 95, isNumber: true },
  { key: 'PriceUnit', label: 'Price', width: 80, isNumber: false },
];

const G_POLY_SHEET2_HEADERS = [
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

function formatQtyByMode(exactVal, mode = 'nearest') {
  const num = Number(exactVal);
  if (isNaN(num)) return 0;
  if (mode === 'actual') {
    return Math.round(num * 10000) / 10000;
  }
  if (mode === 'rounded') {
    return Math.ceil(num - 1e-9);
  }
  // 'nearest' (default)
  return Math.round(num);
}

function generateSamplePool(startCode = DEFAULT_SAMPLE_START, count = DEFAULT_SAMPLE_COUNT) {
  const clean = String(startCode || DEFAULT_SAMPLE_START).trim().toUpperCase();
  const safeCount = Math.max(1, Math.min(100, Number(count) || DEFAULT_SAMPLE_COUNT));
  const match = clean.match(/^(.*?)(\d+)$/);
  if (!match) {
    return Array.from({ length: safeCount }, (_, i) => `${clean}${i + 1}`);
  }
  const prefix = match[1];
  const numPart = match[2];
  const width = numPart.length;
  const startNum = parseInt(numPart, 10);
  return Array.from({ length: safeCount }, (_, i) => {
    const nextNum = String(startNum + i).padStart(width, '0');
    return `${prefix}${nextNum}`;
  });
}

function loadRulesFromStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY_RULES);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) return parsed;
    }
  } catch (_) {
    // Fallback to defaults
  }
  return JSON.parse(JSON.stringify(DEFAULT_MEASUREMENTS));
}

function loadSeqConfigFromStorage() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY_SEQ);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed.startSample === 'string') {
        return {
          startSample: parsed.startSample || DEFAULT_SAMPLE_START,
          count: Number(parsed.count) || DEFAULT_SAMPLE_COUNT,
        };
      }
    }
  } catch (_) {
    // Fallback to defaults
  }
  return { startSample: DEFAULT_SAMPLE_START, count: DEFAULT_SAMPLE_COUNT };
}

function normalizeMeasurementString(raw) {
  if (!raw) return '';
  const cleaned = String(raw).replace(/\s+/g, ' ').trim();

  if (/^PE\s*Poly\s*\(/i.test(cleaned)) {
    return cleaned.replace(/x/gi, '×').replace(/\s+/g, ' ').trim();
  }

  const fullMatch = cleaned.match(
    /(?:length|l)\s*[-:]?\s*(\d+(?:\.\d+)?)\s*(?:cm|m|mm|in)?(?:\s*\+\s*(\d+(?:\.\d+)?)\s*(?:cm|m|mm|in)?)?\s*[x×*]\s*(?:width|w)\s*[-:]?\s*(\d+(?:\.\d+)?)\s*(?:cm|m|mm|in)?/i
  );
  if (fullMatch) {
    const len = fullMatch[1];
    const flap = fullMatch[2];
    const wid = fullMatch[3];
    return flap ? `PE Poly (L-${len} + ${flap} × W-${wid}) CM` : `PE Poly (L-${len} × W-${wid}) CM`;
  }

  const compactMatch = cleaned.match(
    /(\d+(?:\.\d+)?)(?:\s*\+\s*(\d+(?:\.\d+)?))?\s*[x×*]\s*(\d+(?:\.\d+)?)\s*(?:cm|m)?/i
  );
  if (compactMatch) {
    const len = compactMatch[1];
    const flap = compactMatch[2];
    const wid = compactMatch[3];
    return flap ? `PE Poly (L-${len} + ${flap} × W-${wid}) CM` : `PE Poly (L-${len} × W-${wid}) CM`;
  }

  return cleaned;
}

function canonicalMeasureKey(str) {
  return String(str || '')
    .toLowerCase()
    .replace(/pe\s*poly/g, '')
    .replace(/cm/g, '')
    .replace(/[×x*]/g, 'x')
    .replace(/[^a-z0-9+x.]/g, '');
}

function normalizeBuyerName(val) {
  return String(val || '')
    .replace(/[\u00a0\s]+/g, ' ')
    .trim()
    .toUpperCase();
}

function findRuleInList(rules, measurement, buyerName = '') {
  const normalized = normalizeMeasurementString(measurement);
  const targetCanon = canonicalMeasureKey(normalized);
  const activeBuyer = normalizeBuyerName(buyerName);

  return (
    rules.find((r) => {
      const ruleBuyer = normalizeBuyerName(r.buyer);
      if (ruleBuyer && ruleBuyer !== 'ALL' && ruleBuyer !== 'ANY') {
        if (!activeBuyer || activeBuyer !== ruleBuyer) {
          return false;
        }
      }
      return (
        r.measurement.trim().toLowerCase() === normalized.trim().toLowerCase() ||
        (targetCanon && canonicalMeasureKey(r.measurement) === targetCanon)
      );
    }) || null
  );
}

function findSheetCaseInsensitive(wb, targetName) {
  if (!wb || !wb.SheetNames || !targetName) return null;
  const clean = String(targetName).replace(/^'+|'+$/g, '').trim().toLowerCase();
  const matchedName = wb.SheetNames.find((n) => n.trim().toLowerCase() === clean);
  return matchedName ? { name: matchedName, sheet: wb.Sheets[matchedName] } : null;
}

function evalExcelCell(wb, sheetName, row0, col0, visited = new Set()) {
  const sheetObj = findSheetCaseInsensitive(wb, sheetName);
  if (!sheetObj) return '';
  const actualSheetName = sheetObj.name;
  const sheet = sheetObj.sheet;
  const cellAddr = XLSX.utils.encode_cell({ r: row0, c: col0 });
  const visitKey = `${actualSheetName}!${cellAddr}`;
  if (visited.has(visitKey)) return '';
  visited.add(visitKey);

  const cell = sheet[cellAddr];
  if (!cell) return '';

  const hasFormula = typeof cell.f === 'string' && cell.f.trim().length > 0;
  if (cell.v !== undefined && cell.v !== null && cell.v !== '') {
    if (typeof cell.v === 'number' && !isNaN(cell.v)) {
      if (cell.v !== 0 || !hasFormula) return cell.v;
    } else if (typeof cell.v === 'string' && !cell.v.trim().startsWith('=')) {
      return cell.v;
    }
  }

  if (hasFormula) {
    let f = cell.f.replace(/^=\+?/, '').replace(/^\++/, '').trim();

    const crossMatch = f.match(/^'?([^'!]+)'?!\$?([A-Z]{1,3})\$?(\d+)$/i);
    if (crossMatch) {
      const tSheet = crossMatch[1];
      const tCol = XLSX.utils.decode_col(crossMatch[2].toUpperCase());
      const tRow = parseInt(crossMatch[3], 10) - 1;
      return evalExcelCell(wb, tSheet, tRow, tCol, visited);
    }

    const sameMatch = f.match(/^\$?([A-Z]{1,3})\$?(\d+)$/i);
    if (sameMatch) {
      const tCol = XLSX.utils.decode_col(sameMatch[1].toUpperCase());
      const tRow = parseInt(sameMatch[2], 10) - 1;
      return evalExcelCell(wb, actualSheetName, tRow, tCol, visited);
    }

    const sumRangeOnSheet = (targetSht, c1, r1, c2, r2) => {
      const startC = XLSX.utils.decode_col(c1.toUpperCase());
      const endC = XLSX.utils.decode_col(c2.toUpperCase());
      const startR = parseInt(r1, 10) - 1;
      const endR = parseInt(r2, 10) - 1;
      let sum = 0;
      for (let r = Math.min(startR, endR); r <= Math.max(startR, endR); r++) {
        for (let c = Math.min(startC, endC); c <= Math.max(startC, endC); c++) {
          const val = evalExcelCell(wb, targetSht, r, c, new Set(visited));
          const num = parseFloat(String(val).replace(/,/g, ''));
          if (!isNaN(num)) sum += num;
        }
      }
      return sum;
    };

    f = f.replace(
      /SUBTOTAL\(\s*\d+\s*,\s*(?:'([^'!]+)'!|([A-Za-z0-9_ -]+)!)?\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)\s*\)/gi,
      (_, qS, uS, c1, r1, c2, r2) => String(sumRangeOnSheet(qS || uS || actualSheetName, c1, r1, c2, r2))
    );

    f = f.replace(
      /SUM\(\s*(?:'([^'!]+)'!|([A-Za-z0-9_ -]+)!)?\$?([A-Z]{1,3})\$?(\d+):\$?([A-Z]{1,3})\$?(\d+)\s*\)/gi,
      (_, qS, uS, c1, r1, c2, r2) => String(sumRangeOnSheet(qS || uS || actualSheetName, c1, r1, c2, r2))
    );

    f = f.replace(
      /(?:'([^'!]+)'!|([A-Za-z0-9_-]+)!)?\$?([A-Z]{1,3})\$?(\d+)/gi,
      (_, qS, uS, colStr, rowStr) => {
        const tSheet = qS || uS || actualSheetName;
        const tCol = XLSX.utils.decode_col(colStr.toUpperCase());
        const tRow = parseInt(rowStr, 10) - 1;
        const resolved = evalExcelCell(wb, tSheet, tRow, tCol, new Set(visited));
        const num = parseFloat(String(resolved).replace(/,/g, ''));
        return isNaN(num) ? '0' : String(num);
      }
    );

    if (/^[0-9+\-*/().\s]+$/.test(f)) {
      try {
        const res = Function(`"use strict"; return (${f});`)();
        if (typeof res === 'number' && isFinite(res)) {
          return res;
        }
      } catch (_) {
        // Fall through
      }
    }
  }

  if (cell.v !== undefined && cell.v !== null) return cell.v;
  return cell.w ?? '';
}

function worksheetToResolvedMatrix(wb, sheetName) {
  const sheetObj = findSheetCaseInsensitive(wb, sheetName);
  if (!sheetObj || !sheetObj.sheet['!ref']) return [];
  const sheet = sheetObj.sheet;
  const range = XLSX.utils.decode_range(sheet['!ref']);
  const maxR = Math.min(range.e.r, 500);
  const maxC = Math.min(range.e.c, 60);
  const matrix = [];

  for (let r = 0; r <= maxR; r++) {
    const rowArr = [];
    for (let c = 0; c <= maxC; c++) {
      const val = evalExcelCell(wb, sheetObj.name, r, c);
      rowArr.push(val === undefined || val === null ? '' : val);
    }
    matrix.push(rowArr);
  }

  const merges = sheet['!merges'] || [];
  for (const m of merges) {
    if (m.s.r > maxR || m.s.c > maxC) continue;
    const topLeftVal = matrix[m.s.r]?.[m.s.c];
    if (topLeftVal === undefined || topLeftVal === null || String(topLeftVal).trim() === '') continue;
    const endR = Math.min(m.e.r, maxR);
    const endC = Math.min(m.e.c, maxC);
    for (let r = m.s.r; r <= endR; r++) {
      for (let c = m.s.c; c <= endC; c++) {
        if (matrix[r][c] === '' || matrix[r][c] === null || matrix[r][c] === undefined) {
          matrix[r][c] = topLeftVal;
        }
      }
    }
  }

  return matrix;
}

function parseValidGarmentSize(rawVal) {
  if (rawVal === undefined || rawVal === null) return '';
  const str = String(rawVal).replace(/\s+/g, ' ').trim();
  if (!str) return '';

  const upper = str.toUpperCase();
  if (
    upper === '0' ||
    upper === 'SIZE' ||
    upper === 'SIZES' ||
    upper === 'SZ' ||
    upper === 'TOTAL' ||
    upper === 'SUBTTL' ||
    upper === 'SUBTOTAL' ||
    upper === 'N/A' ||
    upper === '-' ||
    upper === 'O/Q' ||
    upper === 'EXCESS' ||
    upper.startsWith('TOTAL ') ||
    upper.startsWith('SUBTTL')
  ) {
    return '';
  }

  // Ratio size strings like "44(2) 46(3) 48(3) 50(3) 52(2)"
  if (/\d{1,2}\s*\(\s*\d{1,2}\s*\)/.test(str)) {
    return str;
  }

  if (/^(ALL\s*SIZES?|ASSORT(?:ED)?|FREE\s*SIZE|ONE\s*SIZE|OS)$/i.test(upper)) {
    return upper;
  }

  if (/^\d+(?:\.\d+)?$/.test(str)) {
    const num = parseFloat(str);
    if (Number.isInteger(num) && num >= 1 && num <= 70) {
      return String(num);
    }
    return '';
  }

  if (/^\d{1,2}\s*[\/\-]\s*\d{1,2}$/.test(str)) {
    return str.replace(/\s+/g, '');
  }

  if (
    /^(XXS|XS|S|M|L|XL|XXL|XXXL|XXXXL|XXXXXL|[2-6]XL|FREE|\d{1,2}Y|\d{1,2}M)$/i.test(upper)
  ) {
    return upper;
  }

  return '';
}

function looksLikeMeasurement(str) {
  const s = String(str ?? '').trim();
  if (!s) return false;
  return /(?:(?:length|l)\s*[-:]?\s*\d+(?:\.\d+)?(?:\s*(?:cm|m|mm|in))?(?:\s*\+\s*\d+(?:\.\d+)?(?:\s*(?:cm|m|mm|in))?)?\s*[x×*]\s*(?:width|w)\s*[-:]?\s*\d+(?:\.\d+)?|\d+(?:\.\d+)?(?:\s*\+\s*\d+(?:\.\d+)?)?\s*[x×*]\s*\d+(?:\.\d+)?\s*(?:cm|m|mm|in)?)/i.test(
    s
  );
}

function isSummaryOrFooterRow(row) {
  const cells = row
    .map((c) => String(c ?? '').replace(/[\u00a0\s]+/g, ' ').trim().toUpperCase())
    .filter(Boolean);
  if (cells.length === 0) return true;
  return cells.some(
    (c) =>
      c === 'TOTAL' ||
      c === 'TTL' ||
      c === 'GRAND TOTAL' ||
      c === 'SUBTTL' ||
      c === 'SUBTOTAL' ||
      c === 'SUB TOTAL' ||
      c === 'SUB-TOTAL' ||
      c.includes('TOTAL') ||
      c.includes('SUBTTL') ||
      c.includes('SUBTOTAL') ||
      c.startsWith('TTL ') ||
      c === 'PREPARED BY' ||
      c === 'APPROVED BY' ||
      c === 'CHECKED BY'
  );
}

function extractMetadataFromMatrix(matrix, sourceName = '') {
  let buyerName = '';
  let styleRef = '';

  const fileRefMatch = sourceName.match(/(?:FOR[_\s-]*|BOOKING[_\s-]*)([A-Z0-9-]{3,15})/i);
  if (fileRefMatch) {
    styleRef = fileRefMatch[1].replace(/^_+/, '').toUpperCase();
  }

  for (let r = 0; r < Math.min(matrix.length, 35); r++) {
    const row = matrix[r] || [];
    const rowJoined = row
      .map((c) => String(c ?? '').trim())
      .filter(Boolean)
      .join(' ');
    if (!rowJoined) continue;

    const buyerMatch = rowJoined.match(
      /BUYER\s*(?:NAME)?\s*[:\-]\s*([A-Z0-9 &'.,-]+?)(?:\s{2,}|\bDATE\b|\bPI\b|\bADDRESS\b|\bSTYLE\b|\bTO:\b|$)/i
    );
    if (buyerMatch && !buyerName) {
      buyerName = buyerMatch[1].trim();
    }

    const styleMatch = rowJoined.match(
      /(?:POLY\s*BOOKING\s*FOR\s*[_:\-\s]*|STYLE\s*(?:NO|REF|NAME)?\s*[:\-]\s*|ORDER\s*(?:NO|REF)?\s*[:\-]\s*)([A-Z0-9-]{3,20})/i
    );
    if (styleMatch && !/^\d{1,2}[\/-]\d{1,2}/.test(styleMatch[1])) {
      styleRef = styleMatch[1].replace(/^_+/, '').trim().toUpperCase();
    }
  }

  if (!styleRef) {
    for (let r = 8; r < Math.min(matrix.length, 25); r++) {
      const aVal = String(matrix[r]?.[0] ?? '').trim();
      if (/^[A-Z0-9-]{3,15}$/i.test(aVal) && !/^(STLYLE|STYLE|PACK|SIZE|TOTAL)$/i.test(aVal)) {
        styleRef = aVal.toUpperCase();
        break;
      }
    }
  }

  return { buyerName, styleRef };
}

export default function MaDenimVenturePolyErpTool() {
  const [measurementRules, setMeasurementRules] = useState(loadRulesFromStorage);
  const [seqConfig, setSeqConfig] = useState(loadSeqConfigFromStorage);
  const [qtySource, setQtySource] = useState('poly'); // 'poly' (default) | 'order'
  const [rowMode, setRowMode] = useState('individual'); // 'individual' (default) | 'merge'
  const [roundingMode, setRoundingMode] = useState('nearest'); // 'nearest' (default) | 'rounded' | 'actual'

  // Unmerged source rows kept so toggling Merge -> Individual or Poly Qty -> Order Qty is instant & lossless
  const [rawRows, setRawRows] = useState([]);
  const [rows, setRows] = useState([]);
  const [columnWidths, setColumnWidths] = useState(() => G_POLY_COLUMNS.map((c) => c.width));
  const [detectedMeta, setDetectedMeta] = useState({ fileNames: [], buyer: '—', ref: '—' });
  const [fillPartyCustomer, setFillPartyCustomer] = useState(false);

  const [exportFileName, setExportFileName] = useState('');
  const [isFileNameManuallyEdited, setIsFileNameManuallyEdited] = useState(false);

  const [showPasteBox, setShowPasteBox] = useState(false);
  const [rawTextInput, setRawTextInput] = useState('');
  const [isDragging, setIsDragging] = useState(false);

  const [diagnostic, setDiagnostic] = useState(null);
  const [rulesDrawerOpen, setRulesDrawerOpen] = useState(false);
  const [newRuleMeasurement, setNewRuleMeasurement] = useState('');
  const [newRuleSampleNo, setNewRuleSampleNo] = useState('');
  const [newRulePrice, setNewRulePrice] = useState('0');

  const [toasts, setToasts] = useState([]);
  const [resizingColIdx, setResizingColIdx] = useState(null);

  const fileInputRef = useRef(null);

  const samplePool = useMemo(
    () => generateSamplePool(seqConfig.startSample, seqConfig.count),
    [seqConfig.startSample, seqConfig.count]
  );

  const showToast = (message, type = 'info') => {
    const id = `${Date.now()}_${Math.random()}`;
    setToasts((prev) => [...prev, { id, message, type }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3400);
  };

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY_RULES, JSON.stringify(measurementRules));
    } catch (_) {
      // Ignore sandbox storage error
    }
  }, [measurementRules]);

  useEffect(() => {
    try {
      localStorage.setItem(STORAGE_KEY_SEQ, JSON.stringify(seqConfig));
    } catch (_) {
      // Ignore sandbox storage error
    }
  }, [seqConfig]);

  const getSourceExactQty = (item, source = qtySource) => {
    if (source === 'order') {
      const ord = Number(item._rawOrderQty);
      if (!isNaN(ord) && ord > 0) return ord;
    }
    const poly = Number(item._rawPolyQty);
    if (!isNaN(poly) && poly > 0) return poly;
    const ord = Number(item._rawOrderQty);
    if (!isNaN(ord) && ord > 0) return ord;
    return Number(item.BreakDownQTY || 0);
  };

  const makeEmptyRow = (overrides = {}, usePartyCustomer = fillPartyCustomer) => {
    const initialPoly = overrides._rawPolyQty ?? overrides.BreakDownQTY ?? 0;
    const initialOrder = overrides._rawOrderQty ?? overrides.BreakDownQTY ?? 0;
    return {
      id:
        typeof crypto !== 'undefined' && crypto.randomUUID
          ? crypto.randomUUID()
          : String(Date.now() + Math.random()),
      CompanyName: '',
      CustomerName: usePartyCustomer ? PARTY_NAME : '',
      Production: '',
      BuyerName: '',
      BrandName: '',
      ProductCategoryName: '',
      ProductSubCategoryName: '',
      CustomerReferenceNo: '',
      SampleName: '',
      SampleNo: '',
      KeyEntry1: '',
      KeyEntry2: '',
      KeyEntry3: '',
      KeyEntry4: '',
      KeyEntry5: '',
      KeyEntry6: '',
      KeyEntry7: '',
      KeyEntry8: '',
      KeyEntry9: '',
      BreakDownQTY: 0,
      _rawPolyQty: Number(initialPoly) || 0,
      _rawOrderQty: Number(initialOrder) || 0,
      _manualSampleNo: false,
      _manualPrice: false,
      _manualDesc: false,
      _manualQty: false,
      Base: 'PC',
      PriceValue: 0,
      PriceUnit: '/DZ',
      ...overrides,
    };
  };

  // Build output rows from unmerged source rows according to Qty Source, Row Mode & Rounding Mode
  const buildShapedRows = (
    sourceList,
    mode = rowMode,
    roundMode = roundingMode,
    activeRules = measurementRules,
    activeSeq = seqConfig,
    forceOverwriteAutoSamples = false,
    sourceType = qtySource
  ) => {
    let workingList = sourceList.map((item) => {
      const polyExact =
        item._rawPolyQty !== undefined && item._rawPolyQty !== null
          ? Number(item._rawPolyQty)
          : Number(item.BreakDownQTY || 0);
      const orderExact =
        item._rawOrderQty !== undefined && item._rawOrderQty !== null
          ? Number(item._rawOrderQty)
          : polyExact;
      return {
        ...item,
        _rawPolyQty: polyExact,
        _rawOrderQty: orderExact,
        _activeExactQty: getSourceExactQty({ ...item, _rawPolyQty: polyExact, _rawOrderQty: orderExact }, sourceType),
      };
    });

    if (mode === 'merge') {
      const grouped = new Map();
      for (const item of workingList) {
        const key = [
          canonicalMeasureKey(item.KeyEntry9),
          String(item.KeyEntry6 || '').trim().toUpperCase(),
          String(item.KeyEntry1 || '').trim().toUpperCase(),
          String(item.BuyerName || '').trim().toUpperCase(),
        ].join('||');

        if (!grouped.has(key)) {
          grouped.set(key, {
            ...item,
            _activeExactQty: Number(item._activeExactQty || 0),
          });
        } else {
          const existing = grouped.get(key);
          existing._activeExactQty += Number(item._activeExactQty || 0);
          if (!existing.SampleNo && item.SampleNo) existing.SampleNo = item.SampleNo;
          if (!existing.PriceValue && item.PriceValue) existing.PriceValue = item.PriceValue;
        }
      }
      workingList = Array.from(grouped.values());
    }

    const pool = generateSamplePool(activeSeq.startSample, activeSeq.count);
    const usedSamples = new Set(
      activeRules.map((r) => String(r.sampleNo || '').trim().toUpperCase()).filter(Boolean)
    );
    const availablePool = pool.filter((code) => !usedSamples.has(code.toUpperCase()));

    const descToAutoSample = new Map();
    let poolCursor = 0;

    return workingList.map((r) => {
      const desc = (r.KeyEntry9 || '').trim();
      const matchedRule = findRuleInList(activeRules, desc, r.BuyerName || '');
      let sampleNo = r.SampleNo || '';
      let priceVal = Number(r.PriceValue ?? 0);

      if (matchedRule && matchedRule.sampleNo) {
        sampleNo = matchedRule.sampleNo;
        priceVal = Number(matchedRule.price ?? priceVal);
      } else if (
        !r._manualSampleNo &&
        (forceOverwriteAutoSamples || !sampleNo || String(sampleNo).trim().length === 0)
      ) {
        const canon = canonicalMeasureKey(desc) || desc.toLowerCase();
        if (!descToAutoSample.has(canon)) {
          const nextCode = availablePool[poolCursor] || '';
          if (nextCode) poolCursor += 1;
          descToAutoSample.set(canon, nextCode);
        }
        sampleNo = descToAutoSample.get(canon) || '';
      }

      const qtyVal =
        mode === 'individual' && r._manualQty
          ? Number(r.BreakDownQTY || 0)
          : formatQtyByMode(r._activeExactQty, roundMode);

      return {
        ...r,
        SampleNo: sampleNo,
        PriceValue: priceVal,
        BreakDownQTY: qtyVal,
      };
    });
  };

  const syncRawAndDisplay = (
    nextRawList,
    mode = rowMode,
    roundMode = roundingMode,
    activeRules = measurementRules,
    activeSeq = seqConfig,
    forceOverwriteAutoSamples = false,
    sourceType = qtySource
  ) => {
    setRawRows(nextRawList);
    const shaped = buildShapedRows(
      nextRawList,
      mode,
      roundMode,
      activeRules,
      activeSeq,
      forceOverwriteAutoSamples,
      sourceType
    );
    setRows(shaped);
    return shaped;
  };

  // STRATEGY A: Header-Guided Vertical Booking Table Extraction
  const extractStrategyA = (matrix, meta, activeRules) => {
    const extracted = [];
    let headerRowIdx = -1;
    let colMap = {
      measCol: -1,
      descCol: -1,
      sizeCol: -1,
      gmtQtyCol: -1,
      orderQtyCol: -1,
      polyQtyCol: -1,
      packRatioCol: -1,
      buyerCol: -1,
      styleCol: -1,
    };

    for (let r = 0; r < Math.min(matrix.length, 45); r++) {
      const rowA = matrix[r] || [];
      const rowB = matrix[r + 1] || [];
      const lowerA = rowA.map((c) => String(c ?? '').toLowerCase().replace(/\s+/g, ' ').trim());
      const lowerB = rowB.map((c) => String(c ?? '').toLowerCase().replace(/\s+/g, ' ').trim());

      const maxCols = Math.max(lowerA.length, lowerB.length);
      const combined = Array.from({ length: maxCols }, (_, i) =>
        [lowerA[i] || '', lowerB[i] || ''].filter(Boolean).join(' ').trim()
      );

      const sIdx = combined.findIndex(
        (c) =>
          c === 'size' ||
          c === 'sizes' ||
          c === 'sz' ||
          c.includes('garment size') ||
          c === 'keyentry6'
      );
      const mIdx = combined.findIndex(
        (c) =>
          c.includes('measurement') ||
          c.includes('dimension') ||
          c.includes('size spec') ||
          c.includes('poly size')
      );
      const dIdx = combined.findIndex(
        (c) =>
          c === 'description' ||
          c === 'item' ||
          c === 'particulars' ||
          c.includes('poly description')
      );

      const polyBookingIdx = combined.findIndex(
        (c) =>
          c.includes('poly b qty') ||
          c.includes('poly qty') ||
          c.includes('booking qty') ||
          c.includes('breakdownqty')
      );
      const orderIdx = combined.findIndex(
        (c) => c === 'order' || c.includes('order qty')
      );
      const gmtIdx = combined.findIndex(
        (c) => c.includes('gmt qty') || c.includes('garment qty') || c.includes('req qty') || c === 'gmt'
      );
      const genericQtyIdx = combined.findIndex(
        (c) => c === 'qty' || c === 'quantity' || c === 'pcs' || c.includes('total qty')
      );
      const packIdx = combined.findIndex(
        (c) => c.includes('pcs/poly') || c.includes('blister') || c.includes('pack') || c.includes('ratio')
      );

      const hasQtyHeader =
        polyBookingIdx !== -1 || orderIdx !== -1 || gmtIdx !== -1 || genericQtyIdx !== -1;

      if ((sIdx !== -1 || mIdx !== -1 || dIdx !== -1) && hasQtyHeader) {
        const nextRowIsSubHeader = rowB.some((cell) =>
          /dimension|pcs\/poly|poly\s*b\s*qty|poly\s*qty/i.test(String(cell ?? ''))
        );
        headerRowIdx = nextRowIsSubHeader ? r + 1 : r;
        colMap.sizeCol = sIdx;
        colMap.measCol = mIdx;
        colMap.descCol = dIdx;
        colMap.polyQtyCol = polyBookingIdx;
        colMap.orderQtyCol = orderIdx !== -1 ? orderIdx : genericQtyIdx;
        colMap.gmtQtyCol = gmtIdx;
        colMap.packRatioCol = packIdx;
        colMap.buyerCol = combined.findIndex((c) => c.includes('buyer'));
        colMap.styleCol = combined.findIndex(
          (c) => c.includes('style') || c.includes('stlyle') || c.includes('order no') || c.includes('ref')
        );
        break;
      }
    }

    if (headerRowIdx === -1) return [];

    if (colMap.sizeCol === -1) {
      const colScores = new Map();
      for (let r = headerRowIdx + 1; r < Math.min(matrix.length, headerRowIdx + 25); r++) {
        const row = matrix[r] || [];
        row.forEach((cell, cIdx) => {
          if (cIdx === colMap.measCol || cIdx === colMap.orderQtyCol || cIdx === colMap.polyQtyCol || cIdx === colMap.gmtQtyCol) return;
          if (parseValidGarmentSize(cell)) {
            colScores.set(cIdx, (colScores.get(cIdx) || 0) + 1);
          }
        });
      }
      let bestCol = -1;
      let bestScore = 0;
      colScores.forEach((score, cIdx) => {
        if (score > bestScore) {
          bestScore = score;
          bestCol = cIdx;
        }
      });
      if (bestScore >= 1) colMap.sizeCol = bestCol;
    }

    if (colMap.measCol === -1) {
      for (let r = headerRowIdx + 1; r < Math.min(matrix.length, headerRowIdx + 25); r++) {
        const row = matrix[r] || [];
        const foundIdx = row.findIndex(
          (cell, cIdx) =>
            cIdx !== colMap.sizeCol &&
            cIdx !== colMap.orderQtyCol &&
            cIdx !== colMap.polyQtyCol &&
            cIdx !== colMap.gmtQtyCol &&
            looksLikeMeasurement(cell)
        );
        if (foundIdx !== -1) {
          colMap.measCol = foundIdx;
          break;
        }
      }
    }

    const parseNum = (val) => {
      if (typeof val === 'number') return isNaN(val) ? NaN : val;
      if (val === undefined || val === null) return NaN;
      const cleaned = String(val).replace(/,/g, '').trim();
      if (!cleaned) return NaN;
      return parseFloat(cleaned);
    };

    let lastMeasureText = '';

    for (let r = headerRowIdx + 1; r < matrix.length; r++) {
      const row = matrix[r] || [];
      if (isSummaryOrFooterRow(row)) continue;

      let rawMeasure = colMap.measCol !== -1 ? String(row[colMap.measCol] ?? '').trim() : '';
      if (!looksLikeMeasurement(rawMeasure)) {
        const altMeasure = row.find(
          (cell, idx) =>
            idx !== colMap.sizeCol &&
            idx !== colMap.orderQtyCol &&
            idx !== colMap.polyQtyCol &&
            idx !== colMap.gmtQtyCol &&
            looksLikeMeasurement(cell)
        );
        if (altMeasure) rawMeasure = String(altMeasure).trim();
      }

      if (looksLikeMeasurement(rawMeasure)) {
        lastMeasureText = rawMeasure;
      } else if (!rawMeasure && lastMeasureText) {
        rawMeasure = lastMeasureText;
      }

      let validSize = colMap.sizeCol !== -1 ? parseValidGarmentSize(row[colMap.sizeCol]) : '';
      if (!validSize && colMap.sizeCol === -1) {
        for (let c = 0; c < row.length; c++) {
          if (
            c === colMap.measCol ||
            c === colMap.orderQtyCol ||
            c === colMap.polyQtyCol ||
            c === colMap.gmtQtyCol ||
            c === colMap.packRatioCol
          )
            continue;
          const candidate = parseValidGarmentSize(row[c]);
          if (candidate) {
            validSize = candidate;
            break;
          }
        }
      }

      const polyColQty = colMap.polyQtyCol !== -1 ? parseNum(row[colMap.polyQtyCol]) : NaN;
      const orderColQty = colMap.orderQtyCol !== -1 ? parseNum(row[colMap.orderQtyCol]) : NaN;
      const gmtColQty = colMap.gmtQtyCol !== -1 ? parseNum(row[colMap.gmtQtyCol]) : NaN;

      let ratio = 1;
      if (colMap.packRatioCol !== -1) {
        const rVal = parseNum(row[colMap.packRatioCol]);
        if (!isNaN(rVal) && rVal > 0 && rVal <= 60) ratio = rVal;
      }

      const rawOrderQty =
        !isNaN(orderColQty) && orderColQty > 0
          ? orderColQty
          : !isNaN(gmtColQty) && gmtColQty > 0
          ? gmtColQty
          : !isNaN(polyColQty) && polyColQty > 0
          ? polyColQty
          : 0;

      const rawPolyQty =
        !isNaN(polyColQty) && polyColQty > 0
          ? polyColQty
          : !isNaN(orderColQty) && orderColQty > 0
          ? orderColQty
          : !isNaN(gmtColQty) && gmtColQty > 0
          ? (gmtColQty / ratio) * 1.03
          : 0;

      if (!validSize || (rawPolyQty <= 0 && rawOrderQty <= 0)) continue;

      const descFallback = colMap.descCol !== -1 ? String(row[colMap.descCol] ?? '').trim() : '';
      const effectiveMeasure = rawMeasure || descFallback || 'PE Poly';
      const normalizedDesc = normalizeMeasurementString(effectiveMeasure);
      const matchedRule = findRuleInList(activeRules, normalizedDesc, meta.buyerName || '');

      const rowBuyer =
        (colMap.buyerCol !== -1 && String(row[colMap.buyerCol] ?? '').trim()) || meta.buyerName;
      const rowStyle =
        (colMap.styleCol !== -1 && String(row[colMap.styleCol] ?? '').trim()) || meta.styleRef;

      extracted.push(
        makeEmptyRow({
          BuyerName: rowBuyer,
          SampleNo: matchedRule ? matchedRule.sampleNo : '',
          KeyEntry1: rowStyle,
          KeyEntry6: validSize,
          KeyEntry9: normalizedDesc,
          _rawPolyQty: rawPolyQty > 0 ? rawPolyQty : rawOrderQty,
          _rawOrderQty: rawOrderQty > 0 ? rawOrderQty : rawPolyQty,
          Base: 'PC',
          PriceValue: matchedRule ? Number(matchedRule.price || 0) : 0,
          PriceUnit: '/DZ',
        })
      );
    }

    return extracted;
  };

  // STRATEGY B: Horizontal Size-Matrix Sheet Fallback
  const extractStrategyB = (matrix, meta, activeRules) => {
    let bestHeaderRow = -1;
    let sizeCols = [];

    for (let r = 0; r < Math.min(matrix.length, 25); r++) {
      const row = matrix[r] || [];
      const foundSizes = [];
      row.forEach((cell, cIdx) => {
        const sz = parseValidGarmentSize(cell);
        if (sz) foundSizes.push({ col: cIdx, size: sz });
      });
      if (foundSizes.length >= 3 && foundSizes.length > sizeCols.length) {
        bestHeaderRow = r;
        sizeCols = foundSizes;
      }
    }

    if (bestHeaderRow === -1 || sizeCols.length < 3) return [];

    const sizeTotals = new Map();
    sizeCols.forEach((sc) => sizeTotals.set(sc.size, 0));

    let detectedMeasure = '';
    for (let r = bestHeaderRow + 1; r < matrix.length; r++) {
      const row = matrix[r] || [];
      if (isSummaryOrFooterRow(row)) continue;

      if (!detectedMeasure) {
        const mCell = row.find((c) => looksLikeMeasurement(c));
        if (mCell) detectedMeasure = String(mCell).trim();
      }

      let rowHasQty = false;
      for (const sc of sizeCols) {
        const rawVal = row[sc.col];
        const num =
          typeof rawVal === 'number' ? rawVal : parseFloat(String(rawVal ?? '').replace(/,/g, ''));
        if (!isNaN(num) && num > 0) {
          sizeTotals.set(sc.size, (sizeTotals.get(sc.size) || 0) + num);
          rowHasQty = true;
        }
      }
      if (!rowHasQty && Array.from(sizeTotals.values()).some((v) => v > 0)) {
        const nextRow = matrix[r + 1] || [];
        if (isSummaryOrFooterRow(nextRow)) break;
      }
    }

    const normalizedDesc = normalizeMeasurementString(detectedMeasure || 'PE Poly');
    const matchedRule = findRuleInList(activeRules, normalizedDesc, meta.buyerName || '');
    const extracted = [];

    sizeTotals.forEach((qty, size) => {
      if (qty > 0) {
        extracted.push(
          makeEmptyRow({
            BuyerName: meta.buyerName,
            SampleNo: matchedRule ? matchedRule.sampleNo : '',
            KeyEntry1: meta.styleRef,
            KeyEntry6: size,
            KeyEntry9: normalizedDesc,
            _rawPolyQty: qty,
            _rawOrderQty: qty,
            Base: 'PC',
            PriceValue: matchedRule ? Number(matchedRule.price || 0) : 0,
            PriceUnit: '/DZ',
          })
        );
      }
    });

    return extracted;
  };

  // STRATEGY C: Universal Row Pattern Scanner (PDF, Text, CSV, or Unstructured Sheets)
  const extractStrategyC = (matrix, meta, activeRules) => {
    const extracted = [];
    let lastMeasure = '';

    for (let r = 0; r < matrix.length; r++) {
      const row = matrix[r] || [];
      if (isSummaryOrFooterRow(row)) continue;

      const line = row
        .map((c) => String(c ?? '').trim())
        .filter(Boolean)
        .join('  ');
      if (!line) continue;
      if (/\b(?:sub\s*-?\s*ttl|sub\s*-?\s*total|grand\s*total|total\s*(?:qty|poly|order|pcs)?|ttl)\b/i.test(line)) {
        continue;
      }

      const dimMatch = line.match(
        /((?:PE\s*Poly\s*\([^)]+\)\s*CM)|(?:Length\s*\d+(?:\.\d+)?\s*(?:cm|m)?(?:\s*\+\s*\d+(?:\.\d+)?\s*(?:cm|m)?)?\s*[x×*]\s*Width\s*\d+(?:\.\d+)?\s*(?:cm|m)?)|(?:\d+(?:\.\d+)?(?:\s*\+\s*\d+(?:\.\d+)?)?\s*[x×*]\s*\d+(?:\.\d+)?\s*(?:cm|m)?))/i
      );
      let rawMeasure = '';
      let remainderText = line;

      if (dimMatch) {
        rawMeasure = dimMatch[1];
        lastMeasure = rawMeasure;
        remainderText = line.slice(line.indexOf(rawMeasure) + rawMeasure.length).trim();
      } else if (lastMeasure) {
        rawMeasure = lastMeasure;
      }

      if (!rawMeasure) continue;

      let sizeToken = '';
      const multiWordSizeMatch = remainderText.match(
        /\b(all\s*sizes?|assorted|free\s*size|one\s*size)\b/i
      );
      if (multiWordSizeMatch) {
        sizeToken = parseValidGarmentSize(multiWordSizeMatch[1]);
        remainderText = remainderText.replace(multiWordSizeMatch[0], ' ');
      }

      const tokens = remainderText.split(/\s+/).filter(Boolean);
      const numericTokens = [];

      for (const tok of tokens) {
        const cleanStr = tok.replace(/,/g, '');
        if (/^\d+(?:\.\d+)?$/.test(cleanStr)) {
          const val = parseFloat(cleanStr);
          if (val > 0) numericTokens.push(val);
        } else if (!sizeToken) {
          const parsedAlpha = parseValidGarmentSize(tok);
          if (parsedAlpha) sizeToken = parsedAlpha;
        }
      }

      let qtyNum = NaN;
      if (sizeToken) {
        if (numericTokens.length > 0) {
          qtyNum = numericTokens[numericTokens.length - 1];
        }
      } else if (numericTokens.length >= 2) {
        const candidateSize = parseValidGarmentSize(String(numericTokens[0]));
        if (candidateSize) {
          sizeToken = candidateSize;
          qtyNum = numericTokens[numericTokens.length - 1];
        }
      }

      if (sizeToken && !isNaN(qtyNum) && qtyNum > 0) {
        const normalizedDesc = normalizeMeasurementString(rawMeasure);
        const matchedRule = findRuleInList(activeRules, normalizedDesc, meta.buyerName || '');
        extracted.push(
          makeEmptyRow({
            BuyerName: meta.buyerName,
            SampleNo: matchedRule ? matchedRule.sampleNo : '',
            KeyEntry1: meta.styleRef,
            KeyEntry6: sizeToken,
            KeyEntry9: normalizedDesc,
            _rawPolyQty: qtyNum,
            _rawOrderQty: qtyNum,
            Base: 'PC',
            PriceValue: matchedRule ? Number(matchedRule.price || 0) : 0,
            PriceUnit: '/DZ',
          })
        );
      }
    }

    return extracted;
  };

  const parseMatrixToRows = (matrix, sourceName = '', activeRules = measurementRules) => {
    const meta = extractMetadataFromMatrix(matrix, sourceName);

    let extracted = extractStrategyA(matrix, meta, activeRules);
    let strategyUsed = 'Header Table';

    if (extracted.length === 0) {
      extracted = extractStrategyC(matrix, meta, activeRules);
      strategyUsed = 'Pattern Scanner';
    }

    if (extracted.length === 0) {
      extracted = extractStrategyB(matrix, meta, activeRules);
      strategyUsed = 'Horizontal Size Matrix';
    }

    return {
      rows: extracted,
      buyer: meta.buyerName || (extracted[0]?.BuyerName ?? '—'),
      ref: meta.styleRef || (extracted[0]?.KeyEntry1 ?? '—'),
      strategyUsed,
    };
  };

  const getDefaultExportFileName = (currentRows = rows, meta = detectedMeta) => {
    const currentRef = (currentRows[0]?.KeyEntry1 || meta.ref || '').trim();
    if (currentRef && currentRef !== '—') {
      return `G-Poly_${currentRef.replace(/[^A-Z0-9_-]/gi, '')}.xlsx`;
    }
    return 'G-Poly_Export.xlsx';
  };

  const handleUploadedFiles = async (fileList) => {
    if (!fileList || fileList.length === 0) return;

    let allNewRows = [];
    const names = [];
    const detectedSources = [];
    const inspectedSheets = [];
    let samplePreviewLines = [];
    let lastBuyer = '—';
    let lastRef = '—';

    for (const file of Array.from(fileList)) {
      names.push(file.name);
      const ext = file.name.split('.').pop().toLowerCase();

      try {
        if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') {
          const arrayBuffer = await file.arrayBuffer();
          const workbook = XLSX.read(arrayBuffer, {
            type: 'array',
            cellFormula: true,
            cellNF: true,
            cellDates: true,
          });

          const hasPrimaryBookingSheet = workbook.SheetNames.some((n) =>
            /booking|poly|order|summary/i.test(n)
          );
          const prioritizedSheets = [...workbook.SheetNames].sort((a, b) => {
            const score = (n) => (/booking|poly|order|summary/i.test(n) ? 0 : 1);
            return score(a) - score(b);
          });

          let fileRowsCount = 0;

          for (const sheetName of prioritizedSheets) {
            const isBookingSheet = /booking|poly|order|summary/i.test(sheetName);
            if (hasPrimaryBookingSheet && !isBookingSheet && fileRowsCount > 0) {
              continue;
            }

            inspectedSheets.push(`${file.name} [${sheetName}]`);
            const matrix = worksheetToResolvedMatrix(workbook, sheetName);

            if (samplePreviewLines.length < 8) {
              const nonEmpty = matrix
                .map((r, idx) => ({
                  idx: idx + 1,
                  txt: r
                    .map((c) => String(c ?? '').trim())
                    .filter(Boolean)
                    .join(' | '),
                }))
                .filter((x) => x.txt.length > 0)
                .slice(0, 6)
                .map((x) => `Row ${x.idx}: ${x.txt}`);
              if (nonEmpty.length > 0) {
                samplePreviewLines.push(`--- ${sheetName} ---\n` + nonEmpty.join('\n'));
              }
            }

            const parsed = parseMatrixToRows(matrix, file.name);
            if (parsed.rows.length > 0) {
              if (fileRowsCount === 0 || isBookingSheet) {
                allNewRows = allNewRows.concat(parsed.rows);
                fileRowsCount += parsed.rows.length;
                detectedSources.push(
                  `"${sheetName}" (${parsed.rows.length} rows via ${parsed.strategyUsed})`
                );
                if (parsed.buyer !== '—') lastBuyer = parsed.buyer;
                if (parsed.ref !== '—') lastRef = parsed.ref;
              }
            }
          }
        } else if (ext === 'pdf') {
          const arrayBuffer = await file.arrayBuffer();
          const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
          const matrix = [];

          for (let p = 1; p <= pdf.numPages; p++) {
            const page = await pdf.getPage(p);
            const textContent = await page.getTextContent();
            const lineMap = new Map();
            for (const item of textContent.items) {
              const y = Math.round(item.transform[5] / 4) * 4;
              if (!lineMap.has(y)) lineMap.set(y, []);
              lineMap.get(y).push({ x: item.transform[4], str: item.str });
            }
            const sortedYs = Array.from(lineMap.keys()).sort((a, b) => b - a);
            for (const y of sortedYs) {
              const lineItems = lineMap.get(y).sort((a, b) => a.x - b.x);
              matrix.push(lineItems.map((i) => i.str));
            }
          }

          inspectedSheets.push(`${file.name} (${pdf.numPages} PDF pages)`);
          samplePreviewLines = matrix
            .map((r, idx) => `Line ${idx + 1}: ${r.join(' ').trim()}`)
            .filter((s) => s.length > 8)
            .slice(0, 8);

          const parsed = parseMatrixToRows(matrix, file.name);
          if (parsed.rows.length > 0) {
            allNewRows = allNewRows.concat(parsed.rows);
            detectedSources.push(
              `${file.name} (${parsed.rows.length} rows via ${parsed.strategyUsed})`
            );
            if (parsed.buyer !== '—') lastBuyer = parsed.buyer;
            if (parsed.ref !== '—') lastRef = parsed.ref;
          }
        } else {
          const text = await file.text();
          const matrix = text.split(/\r?\n/).map((line) => line.split(/\t|\s{2,}/));
          inspectedSheets.push(file.name);
          samplePreviewLines = text.split(/\r?\n/).filter(Boolean).slice(0, 8);

          const parsed = parseMatrixToRows(matrix, file.name);
          if (parsed.rows.length > 0) {
            allNewRows = allNewRows.concat(parsed.rows);
            detectedSources.push(
              `${file.name} (${parsed.rows.length} rows via ${parsed.strategyUsed})`
            );
            if (parsed.buyer !== '—') lastBuyer = parsed.buyer;
            if (parsed.ref !== '—') lastRef = parsed.ref;
          }
        }
      } catch (err) {
        console.error('Error parsing file:', file.name, err);
        setDiagnostic({
          status: 'error',
          title: `Failed to parse ${file.name}`,
          detail: err.message || 'Unexpected file read error',
          previewText: '',
        });
        showToast(`Error reading ${file.name}: ${err.message}`, 'error');
        return;
      }
    }

    if (allNewRows.length > 0) {
      const shapedRows = syncRawAndDisplay(
        allNewRows,
        rowMode,
        roundingMode,
        measurementRules,
        seqConfig,
        false,
        qtySource
      );
      const nextMeta = {
        fileNames: names,
        buyer: lastBuyer,
        ref: lastRef,
      };
      setDetectedMeta(nextMeta);
      setIsFileNameManuallyEdited(false);
      setExportFileName(getDefaultExportFileName(shapedRows, nextMeta));

      const uniqueDescs = new Set(shapedRows.map((r) => r.KeyEntry9)).size;
      const sumQty = shapedRows.reduce((s, r) => s + Number(r.BreakDownQTY || 0), 0);
      setDiagnostic({
        status: 'success',
        title: `Detected ${shapedRows.length} rows across ${uniqueDescs} measurement(s) from ${detectedSources.join(', ')}`,
        detail: `Style/Ref: ${lastRef} | Buyer: ${lastBuyer} | Total QTY (${qtySource === 'poly' ? 'Poly Qty' : 'Order Qty'}): ${sumQty.toLocaleString()}`,
        previewText: '',
      });
      showToast(`Detected ${shapedRows.length} booking line items!`, 'success');
    } else {
      setDiagnostic({
        status: 'warning',
        title: `0 booking rows detected in ${names.join(', ')}`,
        detail: `Scanned: ${inspectedSheets.join(', ') || 'None'}. Ensure columns have Size and Order/Poly Qty > 0, or inspect detected rows below:`,
        previewText: samplePreviewLines.join('\n') || '(No readable text cells found)',
      });
      showToast('No valid booking rows found. Check the diagnostic banner for details.', 'warning');
    }
  };

  const handleParsePasted = () => {
    const text = rawTextInput.trim();
    if (!text) return;
    const matrix = text.split(/\r?\n/).map((line) => line.split(/\t|\s{2,}/));
    const parsed = parseMatrixToRows(matrix, 'Pasted_Text');
    if (parsed.rows.length > 0) {
      const shapedRows = syncRawAndDisplay(
        parsed.rows,
        rowMode,
        roundingMode,
        measurementRules,
        seqConfig,
        false,
        qtySource
      );
      const nextMeta = {
        fileNames: ['Pasted Buyer Text'],
        buyer: parsed.buyer,
        ref: parsed.ref,
      };
      setDetectedMeta(nextMeta);
      setIsFileNameManuallyEdited(false);
      setExportFileName(getDefaultExportFileName(shapedRows, nextMeta));

      const uniqueDescs = new Set(shapedRows.map((r) => r.KeyEntry9)).size;
      const sumQty = shapedRows.reduce((s, r) => s + Number(r.BreakDownQTY || 0), 0);
      setDiagnostic({
        status: 'success',
        title: `Detected ${shapedRows.length} rows across ${uniqueDescs} measurement(s) from Pasted Text (${parsed.strategyUsed})`,
        detail: `Style/Ref: ${parsed.ref} | Buyer: ${parsed.buyer} | Total QTY (${qtySource === 'poly' ? 'Poly Qty' : 'Order Qty'}): ${sumQty.toLocaleString()}`,
        previewText: '',
      });
      showToast(`Parsed ${shapedRows.length} rows from pasted text`, 'success');
    } else {
      setDiagnostic({
        status: 'warning',
        title: '0 booking rows detected in pasted text',
        detail:
          'Ensure each line includes a measurement (e.g. 57+5 x 33), size (S, M, L, 44, or all size), and positive quantity.',
        previewText: text.split(/\r?\n/).slice(0, 6).join('\n'),
      });
      showToast('Could not detect measurement & quantity rows in pasted text.', 'warning');
    }
  };

  const handleQtySourceChange = (nextSource) => {
    setQtySource(nextSource);
    if (rawRows.length > 0) {
      const clearedManualQty = rawRows.map((r) => ({ ...r, _manualQty: false }));
      setRawRows(clearedManualQty);
      setRows(
        buildShapedRows(
          clearedManualQty,
          rowMode,
          roundingMode,
          measurementRules,
          seqConfig,
          false,
          nextSource
        )
      );
    }
  };

  const handleRowModeChange = (nextMode) => {
    setRowMode(nextMode);
    if (rawRows.length > 0) {
      setRows(
        buildShapedRows(
          rawRows,
          nextMode,
          roundingMode,
          measurementRules,
          seqConfig,
          false,
          qtySource
        )
      );
    }
  };

  const handleRoundingModeChange = (nextRounding) => {
    setRoundingMode(nextRounding);
    if (rawRows.length > 0) {
      setRows(
        buildShapedRows(
          rawRows,
          rowMode,
          nextRounding,
          measurementRules,
          seqConfig,
          false,
          qtySource
        )
      );
    }
  };

  const handleReapplySampleSequence = () => {
    if (rawRows.length === 0) {
      showToast(
        `Sample pool updated: ${samplePool[0]} → ${samplePool[samplePool.length - 1]}`,
        'info'
      );
      return;
    }
    const clearedFlags = rawRows.map((r) => ({ ...r, _manualSampleNo: false }));
    syncRawAndDisplay(clearedFlags, rowMode, roundingMode, measurementRules, seqConfig, true, qtySource);
    showToast(
      `Re-assigned auto samples starting from ${seqConfig.startSample.toUpperCase()}!`,
      'success'
    );
  };

  // Group unique descriptions (KeyEntry9) for Summary & Bulk Sync
  const uniqueGroups = useMemo(() => {
    const map = new Map();
    rows.forEach((row, idx) => {
      const desc = (row.KeyEntry9 || '(Unspecified Measurement)').trim();
      if (!map.has(desc)) {
        map.set(desc, {
          description: desc,
          sizes: new Set(),
          totalQty: 0,
          sampleNo: row.SampleNo || '',
          price: Number(row.PriceValue || 0),
          rowIndices: [],
        });
      }
      const g = map.get(desc);
      if (row.KeyEntry6) g.sizes.add(row.KeyEntry6);
      g.totalQty += Number(row.BreakDownQTY || 0);
      if (!g.sampleNo && row.SampleNo) g.sampleNo = row.SampleNo;
      g.rowIndices.push(idx);
    });
    return Array.from(map.values()).map((g) => ({
      ...g,
      totalQty:
        roundingMode === 'actual' ? Math.round(g.totalQty * 10000) / 10000 : g.totalQty,
    }));
  }, [rows, roundingMode]);

  const unmatchedCount = useMemo(
    () => uniqueGroups.filter((g) => !(g.sampleNo && g.sampleNo.trim().length > 0)).length,
    [uniqueGroups]
  );

  const totalQty = useMemo(() => {
    const sum = rows.reduce((acc, r) => acc + Number(r.BreakDownQTY || 0), 0);
    return roundingMode === 'actual' ? Math.round(sum * 10000) / 10000 : sum;
  }, [rows, roundingMode]);

  const handleGroupDescChange = (prevDesc, newDesc) => {
    const updatedRaw = rawRows.map((r) =>
      (r.KeyEntry9 || '(Unspecified Measurement)').trim() === prevDesc
        ? { ...r, KeyEntry9: newDesc, _manualDesc: true }
        : r
    );
    syncRawAndDisplay(updatedRaw, rowMode, roundingMode, measurementRules, seqConfig, false, qtySource);
  };

  const handleGroupSampleChange = (targetDesc, newVal) => {
    const trimmed = newVal.trim();
    const updatedRaw = rawRows.map((r) =>
      (r.KeyEntry9 || '(Unspecified Measurement)').trim() === targetDesc
        ? { ...r, SampleNo: trimmed, _manualSampleNo: true }
        : r
    );
    syncRawAndDisplay(updatedRaw, rowMode, roundingMode, measurementRules, seqConfig, false, qtySource);
  };

  const handleGroupPriceChange = (targetDesc, rawPrice) => {
    const numPrice = parseFloat(rawPrice) || 0;
    const updatedRaw = rawRows.map((r) =>
      (r.KeyEntry9 || '(Unspecified Measurement)').trim() === targetDesc
        ? { ...r, PriceValue: numPrice, _manualPrice: true }
        : r
    );
    syncRawAndDisplay(updatedRaw, rowMode, roundingMode, measurementRules, seqConfig, false, qtySource);
  };

  const upsertMasterRule = (measurement, sampleNo, price = 0) => {
    const normalized = normalizeMeasurementString(measurement);
    setMeasurementRules((prev) => {
      const existingIdx = prev.findIndex(
        (r) => canonicalMeasureKey(r.measurement) === canonicalMeasureKey(normalized)
      );
      const nextRule = {
        measurement: normalized,
        sampleNo: sampleNo.trim(),
        price: Number(price || 0),
      };
      if (existingIdx !== -1) {
        const copy = [...prev];
        copy[existingIdx] = nextRule;
        return copy;
      }
      return [...prev, nextRule];
    });
  };

  const handleSaveSummaryRule = (desc) => {
    const matchingRow = rows.find((r) => (r.KeyEntry9 || '').trim() === desc);
    if (!matchingRow || !matchingRow.SampleNo) {
      showToast('Please enter a Sample No before saving to Master Rules.', 'warning');
      return;
    }
    upsertMasterRule(desc, matchingRow.SampleNo, Number(matchingRow.PriceValue || 0));
    showToast(`Saved rule: ${desc} -> ${matchingRow.SampleNo}`, 'success');
  };

  const handleCellChange = (rowIndex, key, value, isNumber) => {
    const targetRow = rows[rowIndex];
    if (!targetRow) return;

    const parsedNum = parseFloat(value) || 0;
    const patch = {
      [key]: isNumber ? parsedNum : value,
      ...(key === 'SampleNo' ? { _manualSampleNo: true } : {}),
      ...(key === 'PriceValue' ? { _manualPrice: true } : {}),
      ...(key === 'KeyEntry9' ? { _manualDesc: true } : {}),
      ...(key === 'BreakDownQTY'
        ? {
            ...(qtySource === 'poly' ? { _rawPolyQty: parsedNum } : { _rawOrderQty: parsedNum }),
            _manualQty: true,
          }
        : {}),
    };

    if (rowMode === 'individual') {
      const updatedRaw = rawRows.map((r) => (r.id === targetRow.id ? { ...r, ...patch } : r));
      const shaped = syncRawAndDisplay(
        updatedRaw,
        rowMode,
        roundingMode,
        measurementRules,
        seqConfig,
        false,
        qtySource
      );
      if (key === 'KeyEntry1' && !isFileNameManuallyEdited) {
        setExportFileName(getDefaultExportFileName(shaped, detectedMeta));
      }
    } else {
      const updatedRaw = rawRows.map((r) => {
        const sameGroup =
          canonicalMeasureKey(r.KeyEntry9) === canonicalMeasureKey(targetRow.KeyEntry9) &&
          String(r.KeyEntry6 || '').trim().toUpperCase() ===
            String(targetRow.KeyEntry6 || '').trim().toUpperCase() &&
          String(r.KeyEntry1 || '').trim().toUpperCase() ===
            String(targetRow.KeyEntry1 || '').trim().toUpperCase() &&
          String(r.BuyerName || '').trim().toUpperCase() ===
            String(targetRow.BuyerName || '').trim().toUpperCase();
        if (!sameGroup) return r;
        if (key === 'BreakDownQTY') return r;
        return { ...r, ...patch };
      });

      const shaped = syncRawAndDisplay(
        updatedRaw,
        rowMode,
        roundingMode,
        measurementRules,
        seqConfig,
        false,
        qtySource
      );
      if (key === 'BreakDownQTY') {
        setRows((prev) => {
          const copy = [...prev];
          copy[rowIndex] = { ...copy[rowIndex], BreakDownQTY: parsedNum };
          return copy;
        });
      }
      if (key === 'KeyEntry1' && !isFileNameManuallyEdited) {
        setExportFileName(getDefaultExportFileName(shaped, detectedMeta));
      }
    }
  };

  const handleDeleteRow = (rowIndex) => {
    const targetRow = rows[rowIndex];
    if (!targetRow) return;

    const updatedRaw =
      rowMode === 'individual'
        ? rawRows.filter((r) => r.id !== targetRow.id)
        : rawRows.filter(
            (r) =>
              !(
                canonicalMeasureKey(r.KeyEntry9) === canonicalMeasureKey(targetRow.KeyEntry9) &&
                String(r.KeyEntry6 || '').trim().toUpperCase() ===
                  String(targetRow.KeyEntry6 || '').trim().toUpperCase() &&
                String(r.KeyEntry1 || '').trim().toUpperCase() ===
                  String(targetRow.KeyEntry1 || '').trim().toUpperCase() &&
                String(r.BuyerName || '').trim().toUpperCase() ===
                  String(targetRow.BuyerName || '').trim().toUpperCase()
              )
          );

    const shaped = syncRawAndDisplay(
      updatedRaw,
      rowMode,
      roundingMode,
      measurementRules,
      seqConfig,
      false,
      qtySource
    );
    if (shaped.length === 0) {
      setIsFileNameManuallyEdited(false);
      setExportFileName('');
    }
  };

  const handleTogglePartyCustomer = (checked) => {
    setFillPartyCustomer(checked);
    const updatedRaw = rawRows.map((r) => ({
      ...r,
      CustomerName: checked ? PARTY_NAME : '',
    }));
    syncRawAndDisplay(updatedRaw, rowMode, roundingMode, measurementRules, seqConfig, false, qtySource);
  };

  const initColumnResize = (e, colIdx) => {
    e.preventDefault();
    const startX = e.pageX;
    const startWidth = columnWidths[colIdx];
    setResizingColIdx(colIdx);

    const onMouseMove = (moveEvent) => {
      const delta = moveEvent.pageX - startX;
      const nextWidth = Math.max(55, startWidth + delta);
      setColumnWidths((prev) => {
        const copy = [...prev];
        copy[colIdx] = nextWidth;
        return copy;
      });
    };

    const onMouseUp = () => {
      setResizingColIdx(null);
      document.removeEventListener('mousemove', onMouseMove);
      document.removeEventListener('mouseup', onMouseUp);
    };

    document.addEventListener('mousemove', onMouseMove);
    document.addEventListener('mouseup', onMouseUp);
  };

  const downloadExactGPolyExcel = () => {
    if (rows.length === 0) {
      showToast('Please upload a buyer file or add rows before downloading.', 'warning');
      return;
    }

    const wb = XLSX.utils.book_new();

    // Row 1: 23 headers
    const headerRow = G_POLY_COLUMNS.map((c) => c.label);
    // Row 2: Blank spacer row (exact match to G-Poly.xlsx Row 2)
    const blankRow = new Array(G_POLY_COLUMNS.length).fill(null);

    // Row 3+: Data rows
    const dataRows = rows.map((r) => [
      r.CompanyName || null,
      r.CustomerName || null,
      r.Production || null,
      r.BuyerName || null,
      r.BrandName || null,
      r.ProductCategoryName || null,
      r.ProductSubCategoryName || null,
      r.CustomerReferenceNo || null,
      r.SampleName || null,
      r.SampleNo || null,
      r.KeyEntry1 || null,
      r.KeyEntry2 || null,
      r.KeyEntry3 || null,
      r.KeyEntry4 || null,
      r.KeyEntry5 || null,
      r.KeyEntry6 !== '' ? String(r.KeyEntry6) : null,
      r.KeyEntry7 || null,
      r.KeyEntry8 || null,
      r.KeyEntry9 || null,
      Number(r.BreakDownQTY || 0),
      r.Base || 'PC',
      Number(r.PriceValue || 0),
      r.PriceUnit || '/DZ',
    ]);

    const aoaSheet1 = [headerRow, blankRow, ...dataRows];
    const ws1 = XLSX.utils.aoa_to_sheet(aoaSheet1);

    for (let i = 0; i < dataRows.length; i++) {
      const excelRowIdx = i + 2; // Row 3 is index 2
      const sizeCellRef = XLSX.utils.encode_cell({ r: excelRowIdx, c: 15 }); // KeyEntry6
      if (ws1[sizeCellRef]) {
        ws1[sizeCellRef].t = 's';
        ws1[sizeCellRef].z = '@';
      }
      const qtyCellRef = XLSX.utils.encode_cell({ r: excelRowIdx, c: 19 }); // BreakDownQTY
      if (ws1[qtyCellRef]) {
        ws1[qtyCellRef].t = 'n';
        ws1[qtyCellRef].z = roundingMode === 'actual' ? '0.####' : '0';
      }
    }

    ws1['!cols'] = G_POLY_COLUMNS.map((c) => ({ wch: Math.max(12, Math.round(c.width / 7)) }));
    XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');

    const ws2 = XLSX.utils.aoa_to_sheet([G_POLY_SHEET2_HEADERS]);
    ws2['!cols'] = G_POLY_SHEET2_HEADERS.map(() => ({ wch: 18 }));
    XLSX.utils.book_append_sheet(wb, ws2, 'Sheet2');

    let rawName = exportFileName.trim();
    if (!rawName) {
      rawName = getDefaultExportFileName();
    }
    if (!/\.xlsx$/i.test(rawName)) {
      rawName += '.xlsx';
    }

    XLSX.writeFile(wb, rawName);
    showToast(`Downloaded ${rawName} in exact G-Poly format!`, 'success');
  };

  const handleAddMasterRuleSubmit = (e) => {
    e.preventDefault();
    if (!newRuleMeasurement.trim() || !newRuleSampleNo.trim()) return;
    const priceNum = parseFloat(newRulePrice) || 0;
    const normalized = normalizeMeasurementString(newRuleMeasurement);

    const nextRules = (() => {
      const existingIdx = measurementRules.findIndex(
        (r) => canonicalMeasureKey(r.measurement) === canonicalMeasureKey(normalized)
      );
      const nextRule = {
        measurement: normalized,
        sampleNo: newRuleSampleNo.trim(),
        price: priceNum,
      };
      if (existingIdx !== -1) {
        const copy = [...measurementRules];
        copy[existingIdx] = nextRule;
        return copy;
      }
      return [...measurementRules, nextRule];
    })();

    setMeasurementRules(nextRules);
    setRows(
      buildShapedRows(rawRows, rowMode, roundingMode, nextRules, seqConfig, false, qtySource)
    );

    setNewRuleMeasurement('');
    setNewRuleSampleNo('');
    setNewRulePrice('0');
    showToast('Measurement rule added & applied!', 'success');
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased">
      <div className="max-w-[1600px] mx-auto px-4 sm:px-6 py-6 space-y-5">
        {/* HERO HEADER CARD */}
        <header className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-start justify-between gap-4">
            <div className="space-y-2.5">
              <Link
                to="/buyer/ma"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-200 hover:text-white transition"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to MA Workspace
              </Link>

              <div className="flex flex-wrap items-center gap-3">
                <div className="w-11 h-11 rounded-2xl bg-indigo-500/20 border border-indigo-400/30 text-indigo-200 flex items-center justify-center shrink-0">
                  <FileSpreadsheet className="w-6 h-6" />
                </div>
                <div>
                  <div className="flex flex-wrap items-center gap-2.5">
                    <h1 className="text-xl sm:text-2xl font-bold tracking-tight text-white">
                      DENIM VENTURE & FASHION INT'L
                    </h1>
                    <span className="inline-flex items-center gap-1.5 px-3 py-0.5 rounded-full text-xs font-semibold bg-indigo-500/25 text-indigo-200 border border-indigo-400/30">
                      <span className="w-1.5 h-1.5 rounded-full bg-emerald-400" />
                      Poly Booking ERP Formatter
                    </span>
                  </div>
                  <p className="text-xs sm:text-sm text-slate-300 mt-1">
                    Auto-detect buyer Excel, PDF, CSV or raw text → exact 23-column{' '}
                    <span className="font-mono text-indigo-200">G-Poly.xlsx</span> format
                  </p>
                </div>
              </div>
            </div>

            {/* Header Actions */}
            <div className="flex flex-wrap items-center gap-2.5 self-end sm:self-center">
              <button
                type="button"
                onClick={() => setRulesDrawerOpen(true)}
                className="inline-flex items-center gap-2 px-3.5 py-2.5 rounded-xl text-xs font-semibold bg-white/10 hover:bg-white/20 text-white border border-white/15 transition cursor-pointer"
              >
                <SlidersHorizontal className="w-4 h-4 text-indigo-300" />
                Master Rules (
                <span className="font-mono text-indigo-200">{measurementRules.length}</span>)
              </button>

              {rows.length > 0 && (
                <div className="flex flex-wrap items-center gap-2">
                  <input
                    type="text"
                    value={exportFileName}
                    onChange={(e) => {
                      setIsFileNameManuallyEdited(true);
                      setExportFileName(e.target.value);
                    }}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') {
                        e.preventDefault();
                        downloadExactGPolyExcel();
                      }
                    }}
                    placeholder="G-Poly_Export.xlsx"
                    title="Rename output Excel filename"
                    className="w-44 sm:w-52 rounded-xl bg-white/10 border border-white/20 focus:bg-white focus:text-slate-900 px-3 py-2 text-xs font-mono text-white placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-emerald-400"
                  />
                  <button
                    type="button"
                    onClick={downloadExactGPolyExcel}
                    className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-sm transition cursor-pointer"
                  >
                    <Download className="w-4 h-4" />
                    Download Excel (.xlsx)
                  </button>
                </div>
              )}
            </div>
          </div>
        </header>

        {/* TOP ROW: File Uploader + Unique Description Summary */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-5">
          {/* Left 4 Cols: Multi-Format File Dropzone */}
          <section className="lg:col-span-4 bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs flex flex-col justify-between">
            <div>
              <div className="flex items-center justify-between mb-3.5">
                <h2 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
                  <span className="w-6 h-6 rounded-lg bg-indigo-50 text-indigo-600 flex items-center justify-center text-xs font-bold font-mono">
                    1
                  </span>
                  Upload Buyer Booking File
                </h2>
                <button
                  type="button"
                  onClick={() => setShowPasteBox((v) => !v)}
                  className="text-xs font-medium text-indigo-600 hover:text-indigo-700 underline cursor-pointer"
                >
                  {showPasteBox ? 'Hide Raw Text' : 'Paste Raw Text'}
                </button>
              </div>

              <div
                onClick={() => fileInputRef.current?.click()}
                onDragOver={(e) => {
                  e.preventDefault();
                  setIsDragging(true);
                }}
                onDragLeave={() => setIsDragging(false)}
                onDrop={(e) => {
                  e.preventDefault();
                  setIsDragging(false);
                  handleUploadedFiles(e.dataTransfer.files);
                }}
                className={`border-2 border-dashed rounded-xl p-5 text-center transition cursor-pointer group ${
                  isDragging
                    ? 'border-indigo-500 bg-indigo-50/60'
                    : 'border-slate-300 hover:border-indigo-500 hover:bg-indigo-50/40'
                }`}
              >
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls,.csv,.pdf,.txt"
                  multiple
                  className="hidden"
                  onChange={(e) => {
                    handleUploadedFiles(e.target.files);
                    e.target.value = '';
                  }}
                />
                <div className="w-11 h-11 rounded-full bg-indigo-50 text-indigo-600 group-hover:scale-105 transition mx-auto flex items-center justify-center mb-2.5">
                  <Upload className="w-5 h-5" />
                </div>
                <p className="text-sm font-semibold text-slate-800">
                  Drop buyer Excel, PDF, or CSV here
                </p>
                <p className="text-xs text-slate-500 mt-1">
                  Supports <span className="font-mono text-slate-700">.xlsx, .xls, .pdf, .csv, .txt</span>{' '}
                  (single or multiple files)
                </p>
                <span className="inline-block mt-3 px-3.5 py-1.5 rounded-xl bg-slate-900 text-white text-xs font-medium group-hover:bg-indigo-600 transition">
                  Browse Files
                </span>
              </div>

              {showPasteBox && (
                <div className="mt-3 space-y-2">
                  <textarea
                    rows={4}
                    value={rawTextInput}
                    onChange={(e) => setRawTextInput(e.target.value)}
                    placeholder="Paste buyer booking table or text here (e.g., Length 57cm +5cm X Width 33cm  S  1489.2)..."
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 p-2.5 text-xs font-mono focus:outline-none"
                  />
                  <div className="flex justify-end">
                    <button
                      type="button"
                      onClick={handleParsePasted}
                      className="px-3.5 py-1.5 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold cursor-pointer"
                    >
                      Detect & Convert Text
                    </button>
                  </div>
                </div>
              )}
            </div>

            {/* Detected File Metadata Pills */}
            <div className="mt-4 pt-3.5 border-t border-slate-100 space-y-2">
              <div className="flex items-center justify-between text-xs gap-2">
                <span className="text-slate-500 shrink-0">Party Name:</span>
                <span className="font-semibold text-slate-900 font-mono truncate">
                  {PARTY_NAME}
                </span>
              </div>
              <div className="flex items-center justify-between text-xs gap-2">
                <span className="text-slate-500 shrink-0">Detected File(s):</span>
                <span className="font-medium text-slate-800 truncate max-w-[210px]">
                  {detectedMeta.fileNames.join(', ') || 'None loaded'}
                </span>
              </div>
              <div className="grid grid-cols-3 gap-2 pt-1">
                <div className="bg-slate-50 rounded-xl p-2.5 border border-slate-200/70">
                  <div className="text-[10px] uppercase tracking-wider text-slate-400 font-semibold">
                    Buyer
                  </div>
                  <div className="text-xs font-bold text-slate-800 truncate mt-0.5">
                    {rows[0]?.BuyerName || detectedMeta.buyer || '—'}
                  </div>
                </div>
                <div className="bg-slate-50 rounded-xl p-2.5 border border-slate-200/70">
                  <div className="text-[10px] uppercase tracking-wider text-slate-400 font-semibold">
                    Ref / KeyEntry1
                  </div>
                  <div className="text-xs font-bold font-mono text-indigo-600 truncate mt-0.5">
                    {rows[0]?.KeyEntry1 || detectedMeta.ref || '—'}
                  </div>
                </div>
                <div className="bg-slate-50 rounded-xl p-2.5 border border-slate-200/70">
                  <div className="text-[10px] uppercase tracking-wider text-slate-400 font-semibold">
                    Total QTY ({qtySource === 'poly' ? 'Poly' : 'Order'})
                  </div>
                  <div className="text-xs font-bold font-mono text-emerald-700 truncate mt-0.5">
                    {totalQty.toLocaleString()}
                  </div>
                </div>
              </div>
            </div>
          </section>

          {/* Right 8 Cols: Unique Description Summary & Sample No / Price Mapping */}
          <section className="lg:col-span-8 bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs flex flex-col">
            {diagnostic && (
              <div
                className={`mb-3.5 rounded-xl border px-3.5 py-2.5 text-xs flex flex-col gap-1.5 ${
                  diagnostic.status === 'success'
                    ? 'bg-emerald-50/90 border-emerald-200 text-emerald-900'
                    : diagnostic.status === 'warning'
                    ? 'bg-amber-50/90 border-amber-300 text-amber-900'
                    : 'bg-rose-50/90 border-rose-300 text-rose-900'
                }`}
              >
                <div className="flex items-start justify-between gap-2">
                  <div className="flex items-start gap-2">
                    {diagnostic.status === 'success' && (
                      <CheckCircle2 className="w-4 h-4 mt-0.5 shrink-0 text-emerald-600" />
                    )}
                    {diagnostic.status === 'warning' && (
                      <AlertTriangle className="w-4 h-4 mt-0.5 shrink-0 text-amber-600" />
                    )}
                    {diagnostic.status === 'error' && (
                      <XCircle className="w-4 h-4 mt-0.5 shrink-0 text-rose-600" />
                    )}
                    <div>
                      <div className="font-semibold">{diagnostic.title}</div>
                      <div className="text-[11px] opacity-90 mt-0.5 font-mono">
                        {diagnostic.detail}
                      </div>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={() => setDiagnostic(null)}
                    className="text-current opacity-60 hover:opacity-100 p-0.5 rounded cursor-pointer"
                  >
                    <X className="w-4 h-4" />
                  </button>
                </div>
                {diagnostic.previewText && (
                  <pre className="mt-1 p-2 rounded-lg bg-white/70 border border-current/15 text-[10px] font-mono overflow-x-auto max-h-24 whitespace-pre-wrap">
                    {diagnostic.previewText}
                  </pre>
                )}
              </div>
            )}

            <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
              <div>
                <h2 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
                  <span className="w-6 h-6 rounded-lg bg-indigo-50 text-indigo-600 flex items-center justify-center text-xs font-bold font-mono">
                    2
                  </span>
                  Unique Description Summary — Sample No & Price Assignment
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Matched from Master Rules first; new measurements auto-fill sequentially from{' '}
                  <span className="font-mono font-semibold text-indigo-600">
                    {seqConfig.startSample}
                  </span>
                  . Edit any Sample No or Price directly.
                </p>
              </div>

              {rows.length > 0 && (
                <div
                  className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-full text-xs font-semibold border ${
                    unmatchedCount === 0
                      ? 'bg-emerald-50 text-emerald-700 border-emerald-200'
                      : 'bg-amber-50 text-amber-800 border-amber-300'
                  }`}
                >
                  <span
                    className={`w-1.5 h-1.5 rounded-full ${
                      unmatchedCount === 0 ? 'bg-emerald-600' : 'bg-amber-500'
                    }`}
                  />
                  {unmatchedCount === 0
                    ? `${uniqueGroups.length} Unique Descriptions Assigned`
                    : `${unmatchedCount} Need Sample No`}
                </div>
              )}
            </div>

            {/* Editable Auto-Sample Sequence Bar */}
            <div className="mb-3 px-3 py-2 rounded-xl bg-indigo-50/70 border border-indigo-200/80 flex flex-wrap items-center justify-between gap-2 text-xs">
              <div className="flex flex-wrap items-center gap-2">
                <span className="inline-flex items-center gap-1 font-semibold text-indigo-900">
                  <Hash className="w-3.5 h-3.5 text-indigo-600" />
                  Auto-Sample Pool:
                </span>
                <label className="inline-flex items-center gap-1 text-slate-600">
                  Start:
                  <input
                    type="text"
                    value={seqConfig.startSample}
                    onChange={(e) =>
                      setSeqConfig((prev) => ({
                        ...prev,
                        startSample: e.target.value.toUpperCase(),
                      }))
                    }
                    className="w-28 rounded-lg bg-white border border-indigo-200 px-2 py-1 text-xs font-mono font-semibold uppercase text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </label>
                <label className="inline-flex items-center gap-1 text-slate-600">
                  Count:
                  <input
                    type="number"
                    min="1"
                    max="100"
                    value={seqConfig.count}
                    onChange={(e) =>
                      setSeqConfig((prev) => ({
                        ...prev,
                        count: Math.max(1, Math.min(100, parseInt(e.target.value, 10) || 1)),
                      }))
                    }
                    className="w-16 rounded-lg bg-white border border-indigo-200 px-2 py-1 text-xs font-mono text-center text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </label>
                <span className="font-mono text-[11px] text-indigo-700 bg-white/80 px-2 py-0.5 rounded border border-indigo-100">
                  {samplePool[0]} → {samplePool[samplePool.length - 1]}
                </span>
              </div>

              <button
                type="button"
                onClick={handleReapplySampleSequence}
                className="px-2.5 py-1 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white text-[11px] font-semibold transition cursor-pointer"
              >
                Re-Apply Sequence
              </button>
            </div>

            <div className="flex-1 overflow-x-auto border border-slate-200 rounded-xl">
              <table className="w-full text-left border-collapse">
                <thead>
                  <tr className="bg-slate-50/90 border-b border-slate-200 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                    <th className="py-2.5 px-3">Unique Description (KeyEntry9)</th>
                    <th className="py-2.5 px-3 text-center">Sizes</th>
                    <th className="py-2.5 px-3 text-right">
                      Total QTY ({qtySource === 'poly' ? 'Poly' : 'Order'})
                    </th>
                    <th className="py-2.5 px-3 w-44">Sample No</th>
                    <th className="py-2.5 px-3 w-32">Price (/DZ)</th>
                    <th className="py-2.5 px-3 text-center w-24">Rule</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-xs">
                  {uniqueGroups.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="py-10 text-center text-slate-400">
                        Upload a buyer file (Excel, PDF, CSV) or paste raw text to auto-detect
                        unique measurements & auto-place samples ({samplePool[0]} –{' '}
                        {samplePool[samplePool.length - 1]}).
                      </td>
                    </tr>
                  ) : (
                    uniqueGroups.map((g, idx) => {
                      const isMatched = Boolean(g.sampleNo && g.sampleNo.trim().length > 0);
                      const inMaster = Boolean(
                        findRuleInList(
                          measurementRules,
                          g.description,
                          rows[0]?.BuyerName || detectedMeta.buyer || ''
                        )
                      );
                      return (
                        <tr
                          key={idx}
                          className={`${
                            isMatched ? 'bg-white' : 'bg-amber-50/60'
                          } hover:bg-slate-50 transition`}
                        >
                          <td className="py-2.5 px-3">
                            <input
                              type="text"
                              value={g.description}
                              onChange={(e) => handleGroupDescChange(g.description, e.target.value)}
                              placeholder="Enter Unique Description..."
                              className="w-full rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 px-2.5 py-1.5 text-xs font-mono font-semibold text-slate-900 focus:outline-none"
                            />
                            <div className="text-[11px] text-slate-500 mt-1">
                              Sizes:{' '}
                              <span className="font-mono text-slate-700">
                                {Array.from(g.sizes).join(', ') || '—'}
                              </span>
                            </div>
                          </td>
                          <td className="py-2.5 px-3 text-center font-mono text-slate-700">
                            {g.sizes.size || g.rowIndices.length}
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-semibold text-slate-900">
                            {g.totalQty.toLocaleString()}
                          </td>
                          <td className="py-2.5 px-3">
                            <input
                              type="text"
                              value={g.sampleNo}
                              onChange={(e) =>
                                handleGroupSampleChange(g.description, e.target.value)
                              }
                              placeholder="Enter Sample No..."
                              className={`w-full rounded-xl border px-2.5 py-1.5 text-xs font-mono uppercase font-semibold text-slate-900 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none ${
                                isMatched
                                  ? 'border-slate-200 bg-slate-50'
                                  : 'border-amber-400 bg-amber-50'
                              }`}
                            />
                          </td>
                          <td className="py-2.5 px-3">
                            <input
                              type="number"
                              step="any"
                              min="0"
                              value={g.price}
                              onChange={(e) =>
                                handleGroupPriceChange(g.description, e.target.value)
                              }
                              className="w-full rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 px-2.5 py-1.5 text-xs font-mono text-right text-slate-900 focus:outline-none"
                            />
                          </td>
                          <td className="py-2.5 px-3 text-center">
                            <button
                              type="button"
                              onClick={() => handleSaveSummaryRule(g.description)}
                              className={`px-2.5 py-1 rounded-lg text-[11px] font-medium cursor-pointer border transition ${
                                inMaster
                                  ? 'bg-emerald-50 text-emerald-700 border-emerald-200'
                                  : 'bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border-indigo-200'
                              }`}
                              title="Save this Description, Sample No & Price into Measurement Master Rules"
                            >
                              {inMaster ? 'Saved' : '+ Save'}
                            </button>
                          </td>
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>
          </section>
        </div>

        {/* BOTTOM SECTION: FULL EDITABLE & RESIZABLE G-FORMAT OUTPUT GRID */}
        <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs flex flex-col overflow-hidden">
          <div className="px-5 py-3.5 border-b border-slate-200 flex flex-wrap items-center justify-between gap-3 bg-slate-50/70">
            <div className="flex flex-wrap items-center gap-2.5">
              <h2 className="text-sm font-semibold text-slate-900 flex items-center gap-2">
                <span className="w-6 h-6 rounded-lg bg-emerald-50 text-emerald-700 flex items-center justify-center text-xs font-bold font-mono">
                  3
                </span>
                G-Poly ERP Output Grid
              </h2>
              <span className="px-2.5 py-0.5 rounded-full text-xs font-mono font-medium bg-slate-200/70 text-slate-700">
                {rows.length} rows × 23 cols
              </span>

              {/* Poly Qty / Order Qty Selector (Default: Poly Qty) */}
              <div className="inline-flex items-center rounded-xl bg-white border border-slate-200 p-0.5 text-xs">
                <button
                  type="button"
                  onClick={() => handleQtySourceChange('poly')}
                  className={`px-2.5 py-1 rounded-lg font-medium transition cursor-pointer ${
                    qtySource === 'poly'
                      ? 'bg-slate-900 text-white shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Poly Qty
                </button>
                <button
                  type="button"
                  onClick={() => handleQtySourceChange('order')}
                  className={`px-2.5 py-1 rounded-lg font-medium transition cursor-pointer ${
                    qtySource === 'order'
                      ? 'bg-slate-900 text-white shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Order Qty
                </button>
              </div>

              {/* Individual / Merge Selector (Default: Individual) */}
              <div className="inline-flex items-center rounded-xl bg-white border border-slate-200 p-0.5 text-xs">
                <button
                  type="button"
                  onClick={() => handleRowModeChange('individual')}
                  className={`px-2.5 py-1 rounded-lg font-medium transition cursor-pointer ${
                    rowMode === 'individual'
                      ? 'bg-indigo-600 text-white shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Individual
                </button>
                <button
                  type="button"
                  onClick={() => handleRowModeChange('merge')}
                  className={`px-2.5 py-1 rounded-lg font-medium transition cursor-pointer ${
                    rowMode === 'merge'
                      ? 'bg-indigo-600 text-white shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Merge
                </button>
              </div>

              {/* Nearest / Rounded / Actual Selector (Default: Nearest) */}
              <div className="inline-flex items-center rounded-xl bg-white border border-slate-200 p-0.5 text-xs">
                <button
                  type="button"
                  onClick={() => handleRoundingModeChange('nearest')}
                  className={`px-2.5 py-1 rounded-lg font-medium transition cursor-pointer ${
                    roundingMode === 'nearest'
                      ? 'bg-emerald-600 text-white shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Nearest
                </button>
                <button
                  type="button"
                  onClick={() => handleRoundingModeChange('rounded')}
                  className={`px-2.5 py-1 rounded-lg font-medium transition cursor-pointer ${
                    roundingMode === 'rounded'
                      ? 'bg-emerald-600 text-white shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Rounded
                </button>
                <button
                  type="button"
                  onClick={() => handleRoundingModeChange('actual')}
                  className={`px-2.5 py-1 rounded-lg font-medium transition cursor-pointer ${
                    roundingMode === 'actual'
                      ? 'bg-emerald-600 text-white shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Actual
                </button>
              </div>

              <label className="inline-flex items-center gap-1.5 text-xs text-slate-600 bg-white px-2.5 py-1 rounded-xl border border-slate-200 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={fillPartyCustomer}
                  onChange={(e) => handleTogglePartyCustomer(e.target.checked)}
                  className="rounded text-indigo-600 focus:ring-indigo-500"
                />
                <span>
                  Fill Party in <code className="font-mono text-indigo-600">CustomerName</code>
                </span>
              </label>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => {
                  const newRow = makeEmptyRow({
                    BuyerName: rawRows[0]?.BuyerName || '',
                    KeyEntry1: rawRows[0]?.KeyEntry1 || '',
                  });
                  syncRawAndDisplay(
                    [...rawRows, newRow],
                    rowMode,
                    roundingMode,
                    measurementRules,
                    seqConfig,
                    false,
                    qtySource
                  );
                }}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-medium bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 cursor-pointer"
              >
                <Plus className="w-3.5 h-3.5" />
                Add Row
              </button>
              <button
                type="button"
                onClick={() => setColumnWidths(G_POLY_COLUMNS.map((c) => c.width))}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-medium bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 cursor-pointer"
                title="Reset resized column widths"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Reset Col Widths
              </button>
              <button
                type="button"
                onClick={() => {
                  setRawRows([]);
                  setRows([]);
                  setDetectedMeta({ fileNames: [], buyer: '—', ref: '—' });
                  setDiagnostic(null);
                  setIsFileNameManuallyEdited(false);
                  setExportFileName('');
                }}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-medium bg-white hover:bg-rose-50 text-rose-600 border border-slate-200 cursor-pointer"
              >
                <Trash2 className="w-3.5 h-3.5" />
                Clear All
              </button>
            </div>
          </div>

          <div className="px-5 py-1.5 bg-indigo-50/50 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600">
            <span>
              Source: <strong>{qtySource === 'poly' ? 'Poly Qty' : 'Order Qty'}</strong> •
              Mode: <strong className="capitalize">{rowMode}</strong> • QTY:{' '}
              <strong className="capitalize">{roundingMode}</strong>. Drag column borders to resize.
            </span>
            <span className="font-mono text-slate-500">
              Export Format: Sheet1 (Row 1 Headers, Row 2 Spacer, Row 3+ Data) + Sheet2
            </span>
          </div>

          <div className="overflow-x-auto max-h-[540px] relative">
            <table
              className="border-collapse text-xs table-fixed"
              style={{ width: 'max-content' }}
            >
              <thead className="sticky top-0 z-20 bg-slate-50/95 border-b border-slate-300 text-slate-700 font-semibold">
                <tr>
                  <th className="w-10 py-2.5 px-2 text-center border-r border-slate-200 bg-slate-50/95 select-none font-mono">
                    #
                  </th>
                  {G_POLY_COLUMNS.map((col, colIdx) => {
                    const w = columnWidths[colIdx];
                    return (
                      <th
                        key={col.key}
                        style={{ width: `${w}px`, minWidth: `${w}px`, maxWidth: `${w}px` }}
                        className="relative py-2.5 px-2.5 text-left border-r border-slate-200 bg-slate-50/95 select-none overflow-hidden text-ellipsis whitespace-nowrap"
                      >
                        <span>{col.label}</span>
                        <div
                          onMouseDown={(e) => initColumnResize(e, colIdx)}
                          title="Drag to resize column"
                          className={`absolute top-0 right-0 w-1.5 h-full cursor-col-resize select-none z-20 hover:bg-indigo-500 ${
                            resizingColIdx === colIdx ? 'bg-indigo-600' : ''
                          }`}
                        />
                      </th>
                    );
                  })}
                  <th className="w-12 py-2.5 px-2 text-center bg-slate-50/95 select-none">Del</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100 bg-white">
                {rows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={G_POLY_COLUMNS.length + 2}
                      className="py-12 text-center text-slate-400"
                    >
                      No rows in output grid yet. Upload a buyer file or click "+ Add
                      Row".
                    </td>
                  </tr>
                ) : (
                  rows.map((row, rIdx) => (
                    <tr key={row.id || rIdx} className="hover:bg-indigo-50/30 transition">
                      <td className="py-1.5 px-2 text-center font-mono text-[11px] text-slate-400 border-r border-slate-200 bg-slate-50/60 select-none">
                        {rIdx + 1}
                      </td>
                      {G_POLY_COLUMNS.map((col, cIdx) => {
                        const w = columnWidths[cIdx];
                        const val = row[col.key] ?? '';
                        const isHighlight =
                          col.key === 'SampleNo' && !val ? 'bg-amber-50/80' : '';
                        const alignClass = col.isNumber
                          ? 'text-right font-mono'
                          : col.key === 'SampleNo' ||
                            col.key === 'KeyEntry1' ||
                            col.key === 'KeyEntry6' ||
                            col.key === 'KeyEntry9'
                          ? 'font-mono'
                          : '';

                        return (
                          <td
                            key={col.key}
                            style={{ width: `${w}px`, minWidth: `${w}px`, maxWidth: `${w}px` }}
                            className={`p-0 border-r border-slate-200 ${isHighlight}`}
                          >
                            <input
                              type={col.isNumber ? 'number' : 'text'}
                              step={col.isNumber ? 'any' : undefined}
                              value={val}
                              onChange={(e) =>
                                handleCellChange(rIdx, col.key, e.target.value, col.isNumber)
                              }
                              className={`w-full h-full px-2.5 py-2 bg-transparent text-xs text-slate-800 ${alignClass} truncate focus:outline-none focus:bg-indigo-50 focus:ring-2 focus:ring-inset focus:ring-indigo-500`}
                            />
                          </td>
                        );
                      })}
                      <td className="py-1 px-2 text-center bg-slate-50/40">
                        <button
                          type="button"
                          onClick={() => handleDeleteRow(rIdx)}
                          className="text-slate-400 hover:text-rose-600 p-1 rounded cursor-pointer font-bold"
                          title="Delete row"
                        >
                          ×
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

      {/* SLIDE-OVER DRAWER: MEASUREMENT MASTER RULES */}
      {rulesDrawerOpen && (
        <div className="fixed inset-0 z-50">
          <div
            onClick={() => setRulesDrawerOpen(false)}
            className="fixed inset-0 bg-slate-900/40 backdrop-blur-xs transition-opacity"
          />
          <div className="fixed inset-y-0 right-0 max-w-xl w-full bg-white shadow-2xl border-l border-slate-200 flex flex-col z-10">
            <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-base font-bold text-slate-900">Measurement Master Rules</h3>
                <p className="text-xs text-slate-500">
                  Pre-configured defaults + custom rules saved in your browser
                </p>
              </div>
              <button
                type="button"
                onClick={() => setRulesDrawerOpen(false)}
                className="p-2 rounded-xl text-slate-400 hover:text-slate-700 hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form
              onSubmit={handleAddMasterRuleSubmit}
              className="p-4 bg-slate-50 border-b border-slate-200 space-y-3"
            >
              <div className="text-xs font-semibold text-slate-700 uppercase tracking-wider">
                Add New Measurement Mapping
              </div>
              <div className="grid grid-cols-1 sm:grid-cols-12 gap-2">
                <div className="sm:col-span-6">
                  <input
                    type="text"
                    required
                    value={newRuleMeasurement}
                    onChange={(e) => setNewRuleMeasurement(e.target.value)}
                    placeholder="e.g. PE Poly (L-57 + 5 × W-33) CM"
                    className="w-full rounded-xl bg-white border border-slate-200 px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </div>
                <div className="sm:col-span-3">
                  <input
                    type="text"
                    required
                    value={newRuleSampleNo}
                    onChange={(e) => setNewRuleSampleNo(e.target.value)}
                    placeholder="POLY004764"
                    className="w-full rounded-xl bg-white border border-slate-200 px-3 py-2 text-xs font-mono uppercase focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </div>
                <div className="sm:col-span-3">
                  <input
                    type="number"
                    step="any"
                    min="0"
                    value={newRulePrice}
                    onChange={(e) => setNewRulePrice(e.target.value)}
                    placeholder="Price"
                    className="w-full rounded-xl bg-white border border-slate-200 px-3 py-2 text-xs font-mono focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </div>
              </div>
              <div className="flex items-center justify-between">
                <button
                  type="button"
                  onClick={() => {
                    const resetRules = JSON.parse(JSON.stringify(DEFAULT_MEASUREMENTS));
                    setMeasurementRules(resetRules);
                    setRows(
                      buildShapedRows(
                        rawRows,
                        rowMode,
                        roundingMode,
                        resetRules,
                        seqConfig,
                        false,
                        qtySource
                      )
                    );
                    showToast('Reset to code default measurements', 'info');
                  }}
                  className="text-xs text-slate-500 hover:text-rose-600 underline cursor-pointer"
                >
                  Reset to Code Defaults
                </button>
                <button
                  type="submit"
                  className="px-3.5 py-1.5 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold cursor-pointer"
                >
                  + Save Rule
                </button>
              </div>
            </form>

            <div className="flex-1 overflow-y-auto p-4 space-y-4">
              <table className="w-full text-left border-collapse text-xs">
                <thead>
                  <tr className="bg-slate-50/90 border-b border-slate-200 text-slate-500 uppercase text-[11px]">
                    <th className="py-2 px-2">Measurement Description</th>
                    <th className="py-2 px-2">Sample No</th>
                    <th className="py-2 px-2 text-right">Price</th>
                    <th className="py-2 px-2 text-center w-12">Del</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {measurementRules.map((rule, idx) => (
                    <tr key={idx} className="hover:bg-slate-50">
                      <td className="py-2 px-2 font-mono text-slate-800">{rule.measurement}</td>
                      <td className="py-2 px-2 font-mono font-semibold text-indigo-700">
                        {rule.sampleNo}
                      </td>
                      <td className="py-2 px-2 text-right font-mono">
                        {Number(rule.price || 0)}
                      </td>
                      <td className="py-2 px-2 text-center">
                        <button
                          type="button"
                          onClick={() => {
                            const updatedRules = measurementRules.filter((_, i) => i !== idx);
                            setMeasurementRules(updatedRules);
                            setRows(
                              buildShapedRows(
                                rawRows,
                                rowMode,
                                roundingMode,
                                updatedRules,
                                seqConfig,
                                false,
                                qtySource
                              )
                            );
                          }}
                          className="text-slate-400 hover:text-rose-600 font-bold cursor-pointer"
                        >
                          ×
                        </button>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>

              <div className="rounded-xl bg-slate-50 border border-slate-200 p-3">
                <div className="text-[11px] font-semibold uppercase tracking-wider text-slate-500 mb-2">
                  Active Auto-Placement Sample Pool ({samplePool.length} Samples)
                </div>
                <div className="flex flex-wrap gap-1.5">
                  {samplePool.map((code) => (
                    <span
                      key={code}
                      className="px-2 py-0.5 rounded-md bg-white border border-slate-200 font-mono text-[11px] text-slate-700"
                    >
                      {code}
                    </span>
                  ))}
                </div>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* TOAST NOTIFICATIONS */}
      <div className="fixed bottom-4 right-4 z-50 flex flex-col gap-2 pointer-events-none">
        {toasts.map((t) => {
          const colors = {
            success: 'bg-emerald-900 text-white border-emerald-700',
            warning: 'bg-amber-900 text-white border-amber-700',
            error: 'bg-rose-900 text-white border-rose-700',
            info: 'bg-slate-900 text-white border-slate-700',
          };
          return (
            <div
              key={t.id}
              className={`pointer-events-auto px-4 py-2.5 rounded-xl border shadow-lg text-xs font-medium transition-all duration-300 ${
                colors[t.type] || colors.info
              }`}
            >
              {t.message}
            </div>
          );
        })}
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/denim-venture-poly-erp'],
};
