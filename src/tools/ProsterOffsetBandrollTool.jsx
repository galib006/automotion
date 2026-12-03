import React, { useState, useEffect, useMemo, useRef } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  FileSpreadsheet,
  FileText,
  Undo2,
  Download,
  Upload,
  Sparkles,
  Printer,
  X,
  Search,
  Plus,
  Trash2,
  Copy,
  CheckCircle2,
  AlertCircle,
  Info,
} from 'lucide-react';

// =========================================================================
// 1. G-OFFSET ERP SCHEMA & COUNTRY COLOR PALETTE
// =========================================================================
const INITIAL_SHEET1_COLUMNS = [
  { key: 'CompanyName', label: 'CompanyName', colLetter: 'A', width: 145, redMarker: false },
  { key: 'CustomerName', label: 'CustomerName', colLetter: 'B', width: 140, redMarker: false },
  { key: 'Production', label: 'Production', colLetter: 'C', width: 135, redMarker: false },
  { key: 'BuyerName', label: 'BuyerName', colLetter: 'D', width: 115, redMarker: false },
  { key: 'BrandName', label: 'BrandName', colLetter: 'E', width: 115, redMarker: false },
  { key: 'ProductCategoryName', label: 'ProductCategoryName', colLetter: 'F', width: 165, redMarker: false },
  { key: 'ProductSubCategoryName', label: 'ProductSubCategoryName', colLetter: 'G', width: 185, redMarker: false },
  { key: 'CustomerReferenceNo', label: 'CustomerReferenceNo', colLetter: 'H', width: 165, redMarker: false },
  { key: 'SampleName', label: 'SampleName', colLetter: 'I', width: 120, redMarker: false },
  { key: 'SampleNo', label: 'SampleNo', colLetter: 'J', width: 125, redMarker: false },
  { key: 'KeyEntry1', label: 'KeyEntry1', colLetter: 'K', width: 135, redMarker: true },
  { key: 'KeyEntry2', label: 'KeyEntry2', colLetter: 'L', width: 120, redMarker: false },
  { key: 'KeyEntry3', label: 'KeyEntry3', colLetter: 'M', width: 130, redMarker: true },
  { key: 'KeyEntry4', label: 'KeyEntry4', colLetter: 'N', width: 110, redMarker: true },
  { key: 'KeyEntry5', label: 'KeyEntry5', colLetter: 'O', width: 110, redMarker: true },
  { key: 'KeyEntry6', label: 'KeyEntry6', colLetter: 'P', width: 95, redMarker: true },
  { key: 'KeyEntry7', label: 'KeyEntry7', colLetter: 'Q', width: 185, redMarker: false },
  { key: 'KeyEntry8', label: 'KeyEntry8', colLetter: 'R', width: 110, redMarker: true },
  { key: 'KeyEntry9', label: 'KeyEntry9', colLetter: 'S', width: 145, redMarker: false },
  { key: 'BreakDownQTY', label: 'BreakDownQTY', colLetter: 'T', width: 125, redMarker: true, type: 'number' },
  { key: 'Base', label: 'Base', colLetter: 'U', width: 85, redMarker: false },
  { key: 'PriceVal', label: 'Price', colLetter: 'V', width: 95, redMarker: false, type: 'number' },
  { key: 'PriceUnit', label: 'Price', colLetter: 'W', width: 85, redMarker: false },
];

const SHEET2_HEADERS = [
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

const COUNTRY_COLOR_THEMES = [
  { name: 'Indigo', bg: 'bg-indigo-50', border: 'border-indigo-300', headerBg: 'bg-indigo-600', badge: 'bg-indigo-100 text-indigo-800', accentText: 'text-indigo-900', dot: 'bg-indigo-600' },
  { name: 'Emerald', bg: 'bg-emerald-50', border: 'border-emerald-300', headerBg: 'bg-emerald-600', badge: 'bg-emerald-100 text-emerald-800', accentText: 'text-emerald-900', dot: 'bg-emerald-600' },
  { name: 'Amber', bg: 'bg-amber-50', border: 'border-amber-300', headerBg: 'bg-amber-600', badge: 'bg-amber-100 text-amber-800', accentText: 'text-amber-900', dot: 'bg-amber-600' },
  { name: 'Rose', bg: 'bg-rose-50', border: 'border-rose-300', headerBg: 'bg-rose-600', badge: 'bg-rose-100 text-rose-800', accentText: 'text-rose-900', dot: 'bg-rose-600' },
  { name: 'Cyan', bg: 'bg-cyan-50', border: 'border-cyan-300', headerBg: 'bg-cyan-600', badge: 'bg-cyan-100 text-cyan-800', accentText: 'text-cyan-900', dot: 'bg-cyan-600' },
  { name: 'Violet', bg: 'bg-violet-50', border: 'border-violet-300', headerBg: 'bg-violet-600', badge: 'bg-violet-100 text-violet-800', accentText: 'text-violet-900', dot: 'bg-violet-600' },
  { name: 'Teal', bg: 'bg-teal-50', border: 'border-teal-300', headerBg: 'bg-teal-600', badge: 'bg-teal-100 text-teal-800', accentText: 'text-teal-900', dot: 'bg-teal-600' },
  { name: 'Orange', bg: 'bg-orange-50', border: 'border-orange-300', headerBg: 'bg-orange-600', badge: 'bg-orange-100 text-orange-800', accentText: 'text-orange-900', dot: 'bg-orange-600' },
  { name: 'Sky', bg: 'bg-sky-50', border: 'border-sky-300', headerBg: 'bg-sky-600', badge: 'bg-sky-100 text-sky-800', accentText: 'text-sky-900', dot: 'bg-sky-600' },
  { name: 'Fuchsia', bg: 'bg-fuchsia-50', border: 'border-fuchsia-300', headerBg: 'bg-fuchsia-600', badge: 'bg-fuchsia-100 text-fuchsia-800', accentText: 'text-fuchsia-900', dot: 'bg-fuchsia-600' },
  { name: 'Lime', bg: 'bg-lime-50', border: 'border-lime-300', headerBg: 'bg-lime-600', badge: 'bg-lime-100 text-lime-800', accentText: 'text-lime-900', dot: 'bg-lime-600' },
  { name: 'Slate', bg: 'bg-slate-100', border: 'border-slate-300', headerBg: 'bg-slate-700', badge: 'bg-slate-200 text-slate-800', accentText: 'text-slate-900', dot: 'bg-slate-700' },
];

const HIDDEN_A_TO_I_LETTERS = ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I'];

function uid() {
  return 'row_' + Math.random().toString(36).slice(2, 10) + Date.now().toString(36);
}

function createBlankERPRow(overrides = {}) {
  return {
    _id: uid(),
    _height: 44,
    CompanyName: '',
    CustomerName: '',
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
    Base: '',
    PriceVal: '',
    PriceUnit: '',
    ...overrides,
  };
}

function formatCombinedCountryBlock(cbRaw, destRaw) {
  const cb = String(cbRaw || '').trim();
  const dest = String(destRaw || '')
    .replace(/\s*,\s*/g, ', ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!cb && !dest) return '';
  if (!cb) return dest;
  if (!dest || dest.toUpperCase() === 'ALL') return cb;
  if (cb.includes(`(${dest})`)) return cb;
  return `${cb} (${dest})`;
}

function splitBlockAndDestination(cbRaw, destRaw) {
  let cb = String(cbRaw || '').trim();
  let dest = String(destRaw || '')
    .replace(/\s*,\s*/g, ', ')
    .replace(/\s+/g, ' ')
    .trim();
  const match = cb.match(/^(.*?)\s*\(([^)]+)\)\s*$/);
  if (match) {
    cb = match[1].trim();
    if (!dest) dest = match[2].trim();
  }
  return { cb, dest };
}

function getCountryBlockKey(row) {
  const cb = String(row.KeyEntry7 || '').trim();
  const dest = String(row.KeyEntry8 || '').trim();
  if (!cb && !dest) return 'UNASSIGNED';
  return formatCombinedCountryBlock(cb, dest) || cb || dest;
}

function extractDestinationDisplay(row) {
  const dest = String(row.KeyEntry8 || '').trim();
  if (dest) return dest;
  const cb = String(row.KeyEntry7 || '').trim();
  const match = cb.match(/\(([^)]+)\)/);
  return match ? match[1].trim() : '';
}

function colorSwatchCSS(name) {
  const words = String(name || '')
    .toLowerCase()
    .replace(/[^a-z\s]/g, ' ')
    .split(/\s+/)
    .filter(Boolean);
  for (const w of words) {
    if (w.length > 2 && typeof window !== 'undefined' && window.CSS && CSS.supports('color', w)) {
      return w;
    }
  }
  return '#94a3b8';
}

function parseNumericCell(rawCell) {
  if (rawCell === null || rawCell === undefined || rawCell === '') return NaN;
  if (typeof rawCell === 'number') return rawCell;
  const cleaned = String(rawCell).replace(/,/g, '').replace(/\bpcs?\b/gi, '').trim();
  return cleaned === '' ? NaN : Number(cleaned);
}

function looksLikeCountryBlockCode(val) {
  return /^CB\s*\d+/i.test(String(val || '').trim());
}

function buildDynamicSampleBookingModel() {
  return {
    fileName: 'Sticker Booking Demo.pdf',
    company: 'Prostar Apparels Ltd',
    address1: 'Potka, Kapasia Road, Gosingga',
    address2: 'Sreepur, Gazipur, Bangladesh',
    phone: '+880 9609000505',
    cell: '+88-01710-146547',
    email: 'zhu.junao@jnjdhaka.com',
    attn: 'Mr. Maud',
    from: 'Zhu Jun Ao',
    subject: 'Solid Carton sticker Booking for LIDL BUYER (Style -541855)',
    poNo: 'PO8261110',
    bookingDate: '24-Sep',
    deliveryPlace: 'Prostar Apparels Ltd',
    deliveryDate: '26-Sep',
    headers: [
      'SL',
      'Style NO',
      'PO NO',
      'Country Block',
      'Destination',
      'Packing Details',
      'MMT',
      'Color',
      'Size',
      'QTY',
      'Assortment Qty',
      'Carton qty',
      'CTN Sticker Qty',
      'Booking Qty pcs',
      'Remark',
    ],
    rows: [
      ['1', '541855', 'PO8261110', 'CB8', 'OSAT/ OSBE/ OSCZ/OSDE/OSES/OSFR/ OSNL/ OSPL/OSPT/OSSK/', 'Solid Packing', 'L-17XH-11CM', 'Black', 'S', 170, 10, 17, 68, 88, 'PAL'],
      ['', '', '', '', '', '', '', 'Black', 'M', 500, 10, 50, 200, 220, ''],
      ['', '', '', '', '', '', '', 'Black', 'L', 710, 10, 71, 284, 304, ''],
      ['', '', '', '', '', '', '', 'Black', 'XL', 620, 10, 62, 248, 268, ''],
      ['', '', '', '', '', '', '', 'Black', 'XXL', 460, 10, 46, 184, 204, ''],
      ['', '', '', '', '', '', '', 'Brown', 'S', 130, 10, 13, 52, 72, ''],
      ['', '', '', '', '', '', '', 'Brown', 'M', 330, 10, 33, 132, 152, ''],
      ['', '', '', '', '', '', '', 'Brown', 'L', 500, 10, 50, 200, 220, ''],
      ['', '', '', '', '', '', '', 'Brown', 'XL', 460, 10, 46, 184, 204, ''],
      ['', '', '', '', '', '', '', 'Brown', 'XXL', 290, 10, 29, 116, 136, ''],
    ],
  };
}

export default function ProsterOffsetBandrollTool() {
  // Core Data & UI State
  const [rows, setRows] = useState([]);
  const [sheet2Rows] = useState([]);
  const [columns, setColumns] = useState(INITIAL_SHEET1_COLUMNS);
  const [activeTab, setActiveTab] = useState('sheet1');
  const [activeCountryFilter, setActiveCountryFilter] = useState(null);
  const [hideColsAtoI, setHideColsAtoI] = useState(true);
  const [hideEmptyCols, setHideEmptyCols] = useState(false);
  const [separateDestination, setSeparateDestination] = useState(false);
  const [summaryDensity, setSummaryDensity] = useState('auto');
  const [smartGroupMode, setSmartGroupMode] = useState('flat');
  const [gridSearchInput, setGridSearchInput] = useState('');
  const [undoStack, setUndoStack] = useState([]);

  // File & Source Metadata
  const [exportFileName, setExportFileName] = useState('G- Offset');
  const [activeSourceName, setActiveSourceName] = useState('No file inserted yet');
  const [uploadStatusText, setUploadStatusText] = useState(
    'Waiting for buyer booking file (.xlsx, .xls, .csv) or click Demo PDF...'
  );
  const [isSourceLoaded, setIsSourceLoaded] = useState(false);
  const [isDragging, setIsDragging] = useState(false);
  const [isAiScanning, setIsAiScanning] = useState(false);

  // Global Defaults & Batch Override
  const [globalSampleNo, setGlobalSampleNo] = useState('');
  const [globalUnitPrice, setGlobalUnitPrice] = useState('');
  const [globalItemName, setGlobalItemName] = useState('');
  const [globalBase, setGlobalBase] = useState('');
  const [globalPriceUnit, setGlobalPriceUnit] = useState('');

  // Toolbar Bulk / Find & Replace Controls
  const [bulkColSelect, setBulkColSelect] = useState(INITIAL_SHEET1_COLUMNS[0].key);
  const [bulkFillValue, setBulkFillValue] = useState('');
  const [findTextInput, setFindTextInput] = useState('');
  const [replaceTextInput, setReplaceTextInput] = useState('');

  // Demo PDF Modal & Toasts
  const [isDemoModalOpen, setIsDemoModalOpen] = useState(false);
  const [toasts, setToasts] = useState([]);

  // Refs for raw workbook, file input & theme persistence
  const lastRawWorkbookRef = useRef(null);
  const lastFileNameRef = useRef('');
  const fileInputRef = useRef(null);
  const countryColorMapRef = useRef({});

  const getCountryTheme = (blockKey) => {
    if (!countryColorMapRef.current[blockKey]) {
      const idx = Object.keys(countryColorMapRef.current).length % COUNTRY_COLOR_THEMES.length;
      countryColorMapRef.current[blockKey] = COUNTRY_COLOR_THEMES[idx];
    }
    return countryColorMapRef.current[blockKey];
  };

  // Escape key closes Demo PDF modal
  useEffect(() => {
    const onKeyDown = (e) => {
      if (e.key === 'Escape') setIsDemoModalOpen(false);
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, []);

  // Lock body scroll when modal is open
  useEffect(() => {
    document.body.style.overflow = isDemoModalOpen ? 'hidden' : '';
    return () => {
      document.body.style.overflow = '';
    };
  }, [isDemoModalOpen]);

  // =========================================================================
  // TOASTS & UNDO HISTORY
  // =========================================================================
  const showToast = (title, message, type = 'info') => {
    const id = uid();
    setToasts((prev) => [...prev, { id, title, message, type }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3600);
  };

  const pushUndoSnapshot = (currentRows = rows, currentSepDest = separateDestination) => {
    setUndoStack((prev) => {
      const next = [
        ...prev,
        JSON.stringify({ rows: currentRows, separateDestination: currentSepDest }),
      ];
      return next.length > 25 ? next.slice(next.length - 25) : next;
    });
  };

  const undoLastAction = () => {
    if (undoStack.length === 0) return;
    const prevSnapshot = JSON.parse(undoStack[undoStack.length - 1]);
    setUndoStack((prev) => prev.slice(0, -1));
    setRows(prevSnapshot.rows || []);
    if (typeof prevSnapshot.separateDestination === 'boolean') {
      setSeparateDestination(prevSnapshot.separateDestination);
    }
    showToast('Undone', 'Reverted last modification.', 'info');
  };

  // =========================================================================
  // DESTINATION SPLIT / COMBINE MODE
  // =========================================================================
  const handleSetSeparateDestinationMode = (nextMode) => {
    if (separateDestination === nextMode) return;
    if (rows.length > 0) {
      pushUndoSnapshot(rows, separateDestination);
      setRows((prev) =>
        prev.map((r) => {
          const { cb, dest } = splitBlockAndDestination(r.KeyEntry7, r.KeyEntry8);
          return nextMode
            ? { ...r, KeyEntry7: cb, KeyEntry8: dest }
            : { ...r, KeyEntry7: formatCombinedCountryBlock(cb, dest), KeyEntry8: '' };
        })
      );
    }
    setSeparateDestination(nextMode);
    showToast(
      nextMode ? 'Destination Separated' : 'Destination Combined',
      nextMode
        ? 'Country Block is in KeyEntry7 and Destination is now separated into KeyEntry8.'
        : 'Country Block and Destination are now combined in KeyEntry7.',
      'info'
    );
  };

  // =========================================================================
  // MASTER SUMMARY COMPUTATION
  // =========================================================================
  const summaryData = useMemo(() => {
    const groups = {};
    let totalQty = 0;
    let totalValue = 0;

    rows.forEach((row) => {
      const key = getCountryBlockKey(row);
      if (!groups[key]) {
        groups[key] = {
          key,
          destination: extractDestinationDisplay(row),
          rows: [],
          qty: 0,
          value: 0,
          sampleNos: new Set(),
          prices: new Set(),
          colors: {},
        };
      }
      const q = Number(row.BreakDownQTY) || 0;
      const colorKey = (row.KeyEntry2 || '').toString().trim() || '(No Color)';
      const styleKey = (row.KeyEntry1 || '').toString().trim();
      const cKey = `${styleKey}||${colorKey}`;
      if (!groups[key].colors[cKey]) {
        groups[key].colors[cKey] = { color: colorKey, style: styleKey, qty: 0 };
      }
      groups[key].colors[cKey].qty += q;

      const p = Number(row.PriceVal) || 0;
      groups[key].rows.push(row);
      groups[key].qty += q;
      groups[key].value += q * p;
      if (row.SampleNo) groups[key].sampleNos.add(row.SampleNo);
      if (row.PriceVal !== '' && row.PriceVal !== null) groups[key].prices.add(row.PriceVal);

      totalQty += q;
      totalValue += q * p;
    });

    const blockKeys = Object.keys(groups);
    return { groups, blockKeys, totalQty, totalValue };
  }, [rows]);

  // =========================================================================
  // PARSER & DYNAMIC DEMO PDF LOADER
  // =========================================================================
  const parseBuyerWorkbookToGOffset = (
    workbook,
    fileName,
    sepDestOverride = separateDestination
  ) => {
    const allOutputRows = [];
    const sizeRegex =
      /^(xxs|xs|s|m|l|xl|xxl|xxxl|2xl|3xl|4xl|\d{2,3}(\/\d{2,3})?|(xs|s|m|l|xl)\/(xs|s|m|l|xl))$/i;

    for (const sheetName of workbook.SheetNames) {
      const ws = workbook.Sheets[sheetName];
      if (!ws || !ws['!ref']) continue;
      const range = XLSX.utils.decode_range(ws['!ref']);

      const grid = [];
      for (let r = 0; r <= range.e.r; r++) {
        const rowArr = [];
        for (let c = 0; c <= range.e.c; c++) {
          const cellRef = XLSX.utils.encode_cell({ r, c });
          const cell = ws[cellRef];
          rowArr.push(cell && cell.v !== undefined ? cell.v : null);
        }
        grid.push(rowArr);
      }

      if (ws['!merges']) {
        ws['!merges'].forEach((m) => {
          const topVal = grid[m.s.r] ? grid[m.s.r][m.s.c] : null;
          if (topVal !== null) {
            for (let r = m.s.r; r <= m.e.r; r++) {
              for (let c = m.s.c; c <= m.e.c; c++) {
                if (grid[r]) grid[r][c] = topVal;
              }
            }
          }
        });
      }

      let detectedItem = globalItemName.trim();
      let headerPO = '';
      let detectedSampleNo = globalSampleNo.trim();

      for (let r = 0; r < Math.min(grid.length, 25); r++) {
        for (let c = 0; c < grid[r].length; c++) {
          const val = String(grid[r][c] || '').trim();
          if (!val) continue;
          if (!detectedItem) {
            const subMatch = val.match(/Sub\s*:\s*(.+?)(?:\s+for\b|\s+Booking\b|\s*\(|$)/i);
            if (subMatch && subMatch[1]) {
              detectedItem = subMatch[1].trim();
            }
          }
          if (!headerPO && /^PO\d+/i.test(val)) {
            headerPO = val;
          }
          if (!detectedSampleNo && /^OFF\d+/i.test(val)) {
            detectedSampleNo = val;
          }
        }
      }
      if (!detectedItem) {
        const cleanFileBase = String(fileName || '')
          .replace(/\.[^/.]+$/, '')
          .replace(/[-_]+/g, ' ')
          .trim();
        detectedItem = cleanFileBase || '';
      }

      let headerRowIdx = -1;
      for (let r = 0; r < Math.min(grid.length, 40); r++) {
        const rowStr = grid[r].map((v) => String(v || '').toLowerCase()).join('|');
        const hasEntity =
          rowStr.includes('style') ||
          rowStr.includes('color') ||
          rowStr.includes('colour') ||
          rowStr.includes('article') ||
          rowStr.includes('ian');
        const hasMetric =
          rowStr.includes('qty') ||
          rowStr.includes('quantity') ||
          rowStr.includes('size') ||
          rowStr.includes('country') ||
          rowStr.includes('block') ||
          rowStr.includes('po');
        if (hasEntity && hasMetric) {
          headerRowIdx = r;
          break;
        }
      }
      if (headerRowIdx === -1) continue;

      let colSL = -1,
        colStyle = -1,
        colPO = -1,
        colBlock = -1,
        colDest = -1;
      let colPacking = -1,
        colMMT = -1,
        colColor = -1,
        colSize = -1;
      let colQty = -1,
        colOrderQty = -1,
        colAssortmentQty = -1,
        colCartonQty = -1;
      let colCtnStickerQty = -1,
        colBookingQty = -1,
        colRemark = -1;
      const sizeCols = [];
      const headerRow = grid[headerRowIdx];
      const subHeaderRow = grid[headerRowIdx + 1] || [];

      for (let c = 0; c < headerRow.length; c++) {
        const h1 = String(headerRow[c] || '').toLowerCase().replace(/\s+/g, ' ').trim();
        const h2 = String(subHeaderRow[c] || '').toLowerCase().replace(/\s+/g, ' ').trim();
        const combined = `${h1} ${h2}`.trim();

        if (colSL === -1 && (h1 === 'sl' || h1 === 'sl.' || h1 === 'no' || h1 === 'sr'))
          colSL = c;
        else if (colStyle === -1 && (h1.includes('style') || h1.includes('article') || h1.includes('ian')))
          colStyle = c;
        else if (
          colPO === -1 &&
          (h1 === 'po no' ||
            h1 === 'po' ||
            h1.includes('po no') ||
            h1.includes('order no') ||
            combined.includes('po no'))
        )
          colPO = c;
        else if (
          colBlock === -1 &&
          ((h1.includes('country') && h1.includes('block')) || h1 === 'block' || h1 === 'cb') &&
          !h1.includes('symbol')
        )
          colBlock = c;
        else if (
          colDest === -1 &&
          (h1.includes('destination') || h1 === 'dest' || h1 === 'country' || h1.includes('country name'))
        )
          colDest = c;
        else if (colPacking === -1 && h1.includes('packing')) colPacking = c;
        else if (colMMT === -1 && (h1 === 'mmt' || h1.includes('mmt') || h1.includes('measurement')))
          colMMT = c;
        else if (colColor === -1 && (h1 === 'color' || h1.includes('colour') || h1.includes('color name')))
          colColor = c;
        else if (colSize === -1 && (h1 === 'size' || h1 === 'sizes' || h1.includes('size name')))
          colSize = c;
        else if (
          colBookingQty === -1 &&
          (h1.includes('booking qty') ||
            h1.includes('booking sticker qty') ||
            h1 === 'total' ||
            h1 === 'total qty')
        )
          colBookingQty = c;
        else if (colCtnStickerQty === -1 && (h1.includes('ctn sticker') || h1 === 'sticker qty'))
          colCtnStickerQty = c;
        else if (colCartonQty === -1 && h1.includes('carton qty')) colCartonQty = c;
        else if (colAssortmentQty === -1 && h1.includes('assortment')) colAssortmentQty = c;
        else if (colOrderQty === -1 && (h1.includes('order qty') || h1 === 'po qty'))
          colOrderQty = c;
        else if (colQty === -1 && (h1 === 'qty' || h1 === 'quantity')) colQty = c;
        else if (colRemark === -1 && h1.includes('remark')) colRemark = c;
      }

      // Detect swapped Country (CB1/CB10/CB3) and Country block columns
      if (colBlock >= 0 && colDest >= 0) {
        let destHasCB = false;
        let blockHasCB = false;
        for (let r = headerRowIdx + 1; r < Math.min(grid.length, headerRowIdx + 12); r++) {
          const rRow = grid[r];
          if (!rRow) continue;
          if (looksLikeCountryBlockCode(rRow[colDest])) destHasCB = true;
          if (looksLikeCountryBlockCode(rRow[colBlock])) blockHasCB = true;
        }
        if (destHasCB && !blockHasCB) {
          const tmp = colBlock;
          colBlock = colDest;
          colDest = tmp;
        }
      }

      const reservedCols = [
        colSL,
        colStyle,
        colPO,
        colBlock,
        colDest,
        colPacking,
        colMMT,
        colColor,
        colSize,
        colQty,
        colOrderQty,
        colAssortmentQty,
        colCartonQty,
        colCtnStickerQty,
        colBookingQty,
        colRemark,
      ].filter((idx) => idx >= 0);

      const subRowHasEntityData =
        (colSL >= 0 && subHeaderRow[colSL] !== null && String(subHeaderRow[colSL]).trim() !== '') ||
        (colStyle >= 0 && subHeaderRow[colStyle] !== null && String(subHeaderRow[colStyle]).trim() !== '') ||
        (colColor >= 0 && subHeaderRow[colColor] !== null && String(subHeaderRow[colColor]).trim() !== '') ||
        (colBlock >= 0 && subHeaderRow[colBlock] !== null && String(subHeaderRow[colBlock]).trim() !== '') ||
        (colDest >= 0 && subHeaderRow[colDest] !== null && String(subHeaderRow[colDest]).trim() !== '');

      const hasSubSizes =
        colSize === -1 &&
        !subRowHasEntityData &&
        subHeaderRow.some(
          (v, idx) => !reservedCols.includes(idx) && sizeRegex.test(String(v || '').trim())
        );
      const dataStartRow = hasSubSizes ? headerRowIdx + 2 : headerRowIdx + 1;
      const sizeHeaderSource = hasSubSizes ? subHeaderRow : headerRow;

      if (colSize === -1) {
        for (let c = 0; c < sizeHeaderSource.length; c++) {
          if (reservedCols.includes(c)) continue;
          const label = String(sizeHeaderSource[c] || '').trim();
          if (sizeRegex.test(label)) {
            sizeCols.push({ colIdx: c, sizeLabel: label });
          }
        }
      }

      const defaultSample = detectedSampleNo;
      const rawPrice = globalUnitPrice.trim();
      const defaultPrice = rawPrice !== '' ? parseFloat(rawPrice) || 0 : '';
      const defaultBase = globalBase.trim() || 'PC';
      const defaultPriceUnit = globalPriceUnit.trim() || '/PC';

      const fileStyleMatch = String(fileName || '').match(/(\d{5,7})/);
      let lastStyle = fileStyleMatch ? fileStyleMatch[1] : '';
      let lastPO = headerPO;
      let lastBlock = '';
      let lastDest = '';
      let lastColor = '';
      let lastMMT = '';
      let lastPacking = '';

      for (let r = dataStartRow; r < grid.length; r++) {
        const row = grid[r];
        const rowJoined = row.map((v) => String(v || '').toLowerCase().trim()).join(' ');
        if (!rowJoined) continue;
        const firstCellLower = String(row[0] || '').toLowerCase().trim();
        if (/^(grand\s*)?total\b|booking order|delivery\s*date|remarks\s*:/.test(firstCellLower)) {
          break;
        }
        if (
          rowJoined.includes('sub total') ||
          rowJoined.includes('subtotal') ||
          rowJoined.includes('grand total')
        ) {
          continue;
        }

        if (colStyle >= 0 && row[colStyle] !== null && String(row[colStyle]).trim() !== '') {
          lastStyle = String(row[colStyle]).trim();
        }
        if (colPO >= 0 && row[colPO] !== null && String(row[colPO]).trim() !== '') {
          lastPO = String(row[colPO]).trim();
        }
        if (colBlock >= 0 && row[colBlock] !== null && String(row[colBlock]).trim() !== '') {
          lastBlock = String(row[colBlock]).trim();
        }
        if (colDest >= 0 && row[colDest] !== null && String(row[colDest]).trim() !== '') {
          lastDest = String(row[colDest]).trim();
        }
        if (colMMT >= 0 && row[colMMT] !== null && String(row[colMMT]).trim() !== '') {
          lastMMT = String(row[colMMT]).trim();
        }
        if (colPacking >= 0 && row[colPacking] !== null && String(row[colPacking]).trim() !== '') {
          lastPacking = String(row[colPacking]).trim();
        }

        const rawColor = colColor >= 0 && row[colColor] !== null ? String(row[colColor]).trim() : '';
        if (rawColor !== '') {
          lastColor = rawColor;
        }
        const activeColor = colSize >= 0 ? rawColor || lastColor : rawColor;

        if (!lastStyle && !activeColor && !lastBlock) continue;
        if (colColor >= 0 && !activeColor) continue;

        const cleanBlock = lastBlock
          .replace(/^(CB)\s+(\d+)$/i, '$1$2')
          .toUpperCase()
          .replace(/^CB(\d+)$/, 'CB$1');
        const normalizedBlock =
          cleanBlock === 'CB2/CB2'
            ? 'CB2/CB2 2'
            : cleanBlock ||
              (sheetName && /^cb\d+/i.test(sheetName.trim()) ? sheetName.trim() : 'DEFAULT');
        const cleanDest = String(lastDest || '')
          .replace(/\s*,\s*/g, ', ')
          .replace(/\s+/g, ' ')
          .trim();
        const rowKeyEntry7 = sepDestOverride
          ? normalizedBlock
          : formatCombinedCountryBlock(normalizedBlock, cleanDest);
        const rowKeyEntry8 = sepDestOverride
          ? cleanDest && cleanDest.toUpperCase() !== 'ALL'
            ? cleanDest
            : ''
          : '';

        if (colSize >= 0) {
          const rawSize = row[colSize] !== null ? String(row[colSize]).trim() : '';
          if (!rawSize) continue;
          const normalizedSize = rawSize.toUpperCase();

          let qty = NaN;
          if (colBookingQty >= 0) qty = parseNumericCell(row[colBookingQty]);
          if ((isNaN(qty) || qty <= 0) && colCtnStickerQty >= 0)
            qty = parseNumericCell(row[colCtnStickerQty]);
          if ((isNaN(qty) || qty <= 0) && colQty >= 0) qty = parseNumericCell(row[colQty]);

          if (!isNaN(qty) && qty > 0) {
            allOutputRows.push(
              createBlankERPRow({
                SampleNo: defaultSample,
                KeyEntry1: lastStyle,
                KeyEntry2: activeColor,
                KeyEntry3: lastPO,
                KeyEntry4: lastMMT || lastPacking,
                KeyEntry6: normalizedSize,
                KeyEntry7: rowKeyEntry7,
                KeyEntry8: rowKeyEntry8,
                KeyEntry9: detectedItem,
                BreakDownQTY: qty,
                Base: defaultBase,
                PriceVal: defaultPrice,
                PriceUnit: defaultPriceUnit,
              })
            );
          }
        } else if (sizeCols.length > 0) {
          sizeCols.forEach((sc) => {
            const qty = parseNumericCell(row[sc.colIdx]);
            if (!isNaN(qty) && qty > 0) {
              allOutputRows.push(
                createBlankERPRow({
                  SampleNo: defaultSample,
                  KeyEntry1: lastStyle,
                  KeyEntry2: activeColor,
                  KeyEntry3: lastPO,
                  KeyEntry4: lastMMT || lastPacking,
                  KeyEntry6: sc.sizeLabel,
                  KeyEntry7: rowKeyEntry7,
                  KeyEntry8: rowKeyEntry8,
                  KeyEntry9: detectedItem,
                  BreakDownQTY: qty,
                  Base: defaultBase,
                  PriceVal: defaultPrice,
                  PriceUnit: defaultPriceUnit,
                })
              );
            }
          });
        } else {
          let qty = NaN;
          if (colBookingQty >= 0) qty = parseNumericCell(row[colBookingQty]);
          if ((isNaN(qty) || qty <= 0) && colCtnStickerQty >= 0)
            qty = parseNumericCell(row[colCtnStickerQty]);
          if ((isNaN(qty) || qty <= 0) && colQty >= 0) qty = parseNumericCell(row[colQty]);

          if (!isNaN(qty) && qty > 0) {
            allOutputRows.push(
              createBlankERPRow({
                SampleNo: defaultSample,
                KeyEntry1: lastStyle,
                KeyEntry2: activeColor,
                KeyEntry3: lastPO,
                KeyEntry4: lastMMT || lastPacking,
                KeyEntry6: '',
                KeyEntry7: rowKeyEntry7,
                KeyEntry8: rowKeyEntry8,
                KeyEntry9: detectedItem,
                BreakDownQTY: qty,
                Base: defaultBase,
                PriceVal: defaultPrice,
                PriceUnit: defaultPriceUnit,
              })
            );
          }
        }
      }
    }
    return allOutputRows;
  };

  const loadDemoPdfIntoERP = () => {
    let wb = lastRawWorkbookRef.current;
    let fName = lastFileNameRef.current;

    if (!wb) {
      const model = buildDynamicSampleBookingModel();
      const aoa = [
        [model.company],
        [model.address1],
        [`Sub: ${model.subject}`],
        [],
        model.headers,
        ...model.rows,
        ['TOTAL='],
      ];
      const ws = XLSX.utils.aoa_to_sheet(aoa);
      wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, ws, 'Carton Booking');
      lastRawWorkbookRef.current = wb;
      lastFileNameRef.current = model.fileName;
      fName = model.fileName;
    }

    const parsedRows = parseBuyerWorkbookToGOffset(wb, fName);
    if (parsedRows.length > 0) {
      pushUndoSnapshot();
      countryColorMapRef.current = {};
      setActiveCountryFilter(null);
      setRows(parsedRows);

      const firstRow = parsedRows[0];
      setGlobalSampleNo(firstRow.SampleNo || '');
      setGlobalUnitPrice(firstRow.PriceVal !== '' ? String(firstRow.PriceVal) : '');
      setGlobalItemName(firstRow.KeyEntry9 || '');
      setGlobalBase(firstRow.Base || '');
      setGlobalPriceUnit(firstRow.PriceUnit || '');
      setActiveSourceName(fName);
      setUploadStatusText(`Loaded document: ${fName}`);
      setIsSourceLoaded(true);

      setIsDemoModalOpen(false);
      showToast(
        'Document Loaded!',
        `Converted "${fName}" into ${parsedRows.length} G-Offset ERP rows.`,
        'success'
      );
    }
  };

  const resetWorkspace = () => {
    setRows([]);
    countryColorMapRef.current = {};
    setActiveCountryFilter(null);
    setUndoStack([]);
    lastRawWorkbookRef.current = null;
    lastFileNameRef.current = '';
    setGlobalSampleNo('');
    setGlobalUnitPrice('');
    setGlobalItemName('');
    setGlobalBase('');
    setGlobalPriceUnit('');
    setActiveSourceName('No file inserted yet');
    setUploadStatusText(
      'Waiting for buyer booking file (.xlsx, .xls, .csv) or click Demo PDF...'
    );
    setIsSourceLoaded(false);
    showToast(
      'Workspace Cleared',
      'All data removed. Upload a buyer file or open Demo PDF to begin.',
      'info'
    );
  };

  // =========================================================================
  // COUNTRY BLOCK & GLOBAL BATCH ACTIONS
  // =========================================================================
  const updateBlockField = (blockKey, field, rawVal) => {
    pushUndoSnapshot();
    const val =
      field === 'PriceVal' ? (rawVal === '' ? '' : parseFloat(rawVal) || 0) : rawVal.trim();
    setRows((prev) =>
      prev.map((r) => (getCountryBlockKey(r) === blockKey ? { ...r, [field]: val } : r))
    );
    showToast('Country Block Updated', `Updated ${field} for ${blockKey}.`, 'success');
  };

  const removeCountryBlock = (key) => {
    const count = rows.filter((r) => getCountryBlockKey(r) === key).length;
    if (!count) return;
    pushUndoSnapshot();
    setRows((prev) => prev.filter((r) => getCountryBlockKey(r) !== key));
    if (activeCountryFilter === key) setActiveCountryFilter(null);
    showToast(
      'Block Removed',
      `Removed ${key} (${count} rows) from the data. Use Undo to restore.`,
      'success'
    );
  };

  const removeBlockColor = (key, style, color) => {
    const isMatch = (r) =>
      getCountryBlockKey(r) === key &&
      String(r.KeyEntry1 || '').trim() === style &&
      (String(r.KeyEntry2 || '').trim() || '(No Color)') === color;
    const count = rows.filter(isMatch).length;
    if (!count) return;
    pushUndoSnapshot();
    const nextRows = rows.filter((r) => !isMatch(r));
    setRows(nextRows);
    if (
      activeCountryFilter &&
      !nextRows.some((r) => getCountryBlockKey(r) === activeCountryFilter)
    ) {
      setActiveCountryFilter(null);
    }
    showToast(
      'Color Removed',
      `Removed ${color} from ${key} (${count} rows). Use Undo to restore.`,
      'success'
    );
  };

  const toggleCountryFilter = (blockKey) => {
    setActiveCountryFilter((prev) => (prev === blockKey ? null : blockKey));
  };

  const applyGlobalDefaultsToAll = () => {
    if (rows.length === 0) return;
    pushUndoSnapshot();
    const sample = globalSampleNo.trim();
    const priceStr = globalUnitPrice.trim();
    const item = globalItemName.trim();
    const base = globalBase.trim();
    const priceUnit = globalPriceUnit.trim();

    setRows((prev) =>
      prev.map((r) => ({
        ...r,
        ...(sample !== '' ? { SampleNo: sample } : {}),
        ...(priceStr !== '' ? { PriceVal: parseFloat(priceStr) || 0 } : {}),
        ...(item !== '' ? { KeyEntry9: item } : {}),
        ...(base !== '' ? { Base: base } : {}),
        ...(priceUnit !== '' ? { PriceUnit: priceUnit } : {}),
      }))
    );
    showToast('Batch Defaults Applied', `Updated ${rows.length} ERP rows.`, 'success');
  };

  // =========================================================================
  // GRID FILTERING, CELL EDITS, BULK OPS & RESIZING
  // =========================================================================
  const visibleCols = useMemo(() => {
    let cols = hideColsAtoI
      ? columns.filter((c) => !HIDDEN_A_TO_I_LETTERS.includes(c.colLetter))
      : columns;

    if (hideEmptyCols && rows.length > 0) {
      cols = cols.filter((col) =>
        rows.some((r) => r[col.key] !== '' && r[col.key] !== null && r[col.key] !== undefined)
      );
    }
    return cols;
  }, [hideColsAtoI, hideEmptyCols, rows, columns]);

  const filteredRows = useMemo(() => {
    const q = gridSearchInput.toLowerCase().trim();
    return rows.filter((r) => {
      if (activeCountryFilter && getCountryBlockKey(r) !== activeCountryFilter) {
        return false;
      }
      if (!q) return true;
      return Object.entries(r).some(
        ([k, v]) => !k.startsWith('_') && String(v ?? '').toLowerCase().includes(q)
      );
    });
  }, [rows, activeCountryFilter, gridSearchInput]);

  const renderItems = useMemo(() => {
    if (smartGroupMode === 'flat') {
      return filteredRows.map((row, idx) => ({ type: 'row', row, displayIdx: idx + 3 }));
    }
    const grouped = {};
    filteredRows.forEach((r) => {
      const gKey =
        smartGroupMode === 'country'
          ? getCountryBlockKey(r)
          : `${r.KeyEntry1 || 'NO-STYLE'} • ${r.KeyEntry2 || 'NO-COLOR'}`;
      if (!grouped[gKey]) grouped[gKey] = [];
      grouped[gKey].push(r);
    });
    const out = [];
    let rowCounter = 3;
    Object.entries(grouped).forEach(([gKey, groupRows]) => {
      const subQty = groupRows.reduce((s, x) => s + (Number(x.BreakDownQTY) || 0), 0);
      out.push({ type: 'group', title: gKey, count: groupRows.length, subQty });
      groupRows.forEach((r) => out.push({ type: 'row', row: r, displayIdx: rowCounter++ }));
    });
    return out;
  }, [filteredRows, smartGroupMode]);

  const updateCellValue = (rowId, key, rawVal) => {
    const colMeta = columns.find((c) => c.key === key);
    const parsedVal =
      colMeta?.type === 'number' ? (rawVal === '' ? '' : parseFloat(rawVal) || 0) : rawVal;

    setRows((prev) => {
      const target = prev.find((r) => r._id === rowId);
      if (!target || target[key] === parsedVal) return prev;
      pushUndoSnapshot(prev);
      return prev.map((r) => (r._id === rowId ? { ...r, [key]: parsedVal } : r));
    });
  };

  const clearColumnData = (colKey) => {
    if (rows.length === 0) return;
    pushUndoSnapshot();
    setRows((prev) => prev.map((r) => ({ ...r, [colKey]: '' })));
    showToast('Column Cleared', `Cleared all values in ${colKey}. Click Undo to restore.`, 'info');
  };

  const bulkFillSelectedColumn = () => {
    if (!bulkColSelect || rows.length === 0) return;
    pushUndoSnapshot();
    const colMeta = columns.find((c) => c.key === bulkColSelect);
    const targetIds = new Set(filteredRows.map((r) => r._id));
    const parsedVal =
      colMeta?.type === 'number'
        ? bulkFillValue === ''
          ? ''
          : parseFloat(bulkFillValue) || 0
        : bulkFillValue;

    setRows((prev) =>
      prev.map((r) => (targetIds.has(r._id) ? { ...r, [bulkColSelect]: parsedVal } : r))
    );
    showToast('Column Filled', `Updated ${targetIds.size} rows in ${bulkColSelect}.`, 'success');
  };

  const findAndReplaceAll = () => {
    if (!findTextInput || rows.length === 0) return;
    pushUndoSnapshot();
    let count = 0;
    const nextRows = rows.map((r) => {
      const copy = { ...r };
      columns.forEach((c) => {
        if (typeof copy[c.key] === 'string' && copy[c.key].includes(findTextInput)) {
          copy[c.key] = copy[c.key].split(findTextInput).join(replaceTextInput);
          count++;
        }
      });
      return copy;
    });
    setRows(nextRows);
    showToast(
      'Find & Replace Complete',
      `Replaced ${count} occurrences of "${findTextInput}".`,
      'success'
    );
  };

  const addNewERPRow = () => {
    pushUndoSnapshot();
    const last = rows[rows.length - 1];
    setRows((prev) => [
      ...prev,
      createBlankERPRow({
        SampleNo: last?.SampleNo || globalSampleNo.trim(),
        KeyEntry1: last?.KeyEntry1 || '',
        KeyEntry2: last?.KeyEntry2 || '',
        KeyEntry3: last?.KeyEntry3 || '',
        KeyEntry7: last?.KeyEntry7 || '',
        KeyEntry8: last?.KeyEntry8 || '',
        KeyEntry9: last?.KeyEntry9 || globalItemName.trim(),
        Base: last?.Base || globalBase.trim(),
        PriceVal: last?.PriceVal ?? '',
        PriceUnit: last?.PriceUnit || globalPriceUnit.trim(),
      }),
    ]);
  };

  const duplicateERPRow = (rowId) => {
    const idx = rows.findIndex((r) => r._id === rowId);
    if (idx === -1) return;
    pushUndoSnapshot();
    const copy = { ...rows[idx], _id: uid() };
    setRows((prev) => {
      const next = [...prev];
      next.splice(idx + 1, 0, copy);
      return next;
    });
  };

  const deleteERPRow = (rowId) => {
    pushUndoSnapshot();
    setRows((prev) => prev.filter((r) => r._id !== rowId));
  };

  const setAllRowHeights = (px) => {
    setRows((prev) => prev.map((r) => ({ ...r, _height: px })));
  };

  const startRowResize = (e, rowId) => {
    e.preventDefault();
    const row = rows.find((r) => r._id === rowId);
    if (!row) return;
    const startY = e.clientY;
    const startH = row._height || 44;

    const onMove = (ev) => {
      const nextH = Math.max(28, Math.min(180, startH + (ev.clientY - startY)));
      setRows((prev) => prev.map((r) => (r._id === rowId ? { ...r, _height: nextH } : r)));
    };
    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      window.removeEventListener('pointercancel', onUp);
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    window.addEventListener('pointercancel', onUp);
  };

  const startColResize = (e, colKey) => {
    e.preventDefault();
    const col = columns.find((c) => c.key === colKey);
    if (!col) return;
    const startX = e.clientX;
    const startW = col.width;

    const onMove = (ev) => {
      const nextW = Math.max(70, Math.min(420, startW + (ev.clientX - startX)));
      setColumns((prev) => prev.map((c) => (c.key === colKey ? { ...c, width: nextW } : c)));
    };
    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      window.removeEventListener('pointercancel', onUp);
    };
    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    window.addEventListener('pointercancel', onUp);
  };

  // =========================================================================
  // GEMINI AI PARSER & FILE UPLOAD
  // =========================================================================
  const analyzeWithGeminiAI = async (silentFallback = false) => {
    if (!lastRawWorkbookRef.current) {
      if (!silentFallback) {
        showToast(
          'No Buyer File Loaded',
          'Please upload a buyer Excel or CSV file first before running AI Smart Detect.',
          'info'
        );
      }
      return;
    }

    setIsAiScanning(true);
    try {
      const sheetName = lastRawWorkbookRef.current.SheetNames[0];
      const ws = lastRawWorkbookRef.current.Sheets[sheetName];
      const csvSnapshot = XLSX.utils.sheet_to_csv(ws).slice(0, 12000);

      const defaultSample = globalSampleNo.trim();
      const rawPrice = globalUnitPrice.trim();
      const defaultPrice = rawPrice !== '' ? parseFloat(rawPrice) || 0 : '';
      const defaultBase = globalBase.trim() || 'PC';
      const defaultPriceUnit = globalPriceUnit.trim() || '/PC';
      const fallbackItem = globalItemName.trim();

      const prompt = `Extract all garment trim/bandrole/sticker/offset booking breakdown rows from this buyer spreadsheet CSV and return a JSON array of objects.
Each object must have:
- "styleNo": string (e.g. "541855")
- "color": string (e.g. "Black")
- "poNo": string (e.g. "PO8261110")
- "mmt": string (e.g. "L-17XH-11CM")
- "size": string (e.g. "S")
- "countryBlock": string (e.g. "CB1")
- "destination": string (e.g. "IT, IT")
- "item": string (e.g. "Solid Carton sticker")
- "qty": number (integer booking breakdown quantity > 0)
Propagate merged or omitted Style NO, PO NO, Country Block, Destination, MMT, and Color values down to all child rows.
CSV Data:
${csvSnapshot}`;

      const payload = {
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: {
          responseMimeType: 'application/json',
          responseSchema: {
            type: 'ARRAY',
            items: {
              type: 'OBJECT',
              properties: {
                styleNo: { type: 'STRING' },
                color: { type: 'STRING' },
                poNo: { type: 'STRING' },
                mmt: { type: 'STRING' },
                size: { type: 'STRING' },
                countryBlock: { type: 'STRING' },
                destination: { type: 'STRING' },
                item: { type: 'STRING' },
                qty: { type: 'NUMBER' },
              },
            },
          },
        },
      };

      const apiKey = '';
      const apiUrl = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3-flash-preview:generateContent?key=${apiKey}`;

      let response = null;
      for (let attempt = 0; attempt < 3; attempt++) {
        response = await fetch(apiUrl, {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify(payload),
        });
        if (response.ok) break;
        await new Promise((res) => setTimeout(res, 1000 * Math.pow(2, attempt)));
      }

      if (!response || !response.ok) throw new Error('Gemini API unavailable');

      const result = await response.json();
      const rawText = result?.candidates?.[0]?.content?.parts?.[0]?.text;
      const extracted = JSON.parse(rawText || '[]');

      if (Array.isArray(extracted) && extracted.length > 0) {
        pushUndoSnapshot();
        countryColorMapRef.current = {};
        setActiveCountryFilter(null);
        const mappedRows = extracted
          .filter((item) => Number(item.qty) > 0)
          .map((item) => {
            const cleanCb = item.countryBlock || 'DEFAULT';
            const cleanDest = String(item.destination || '')
              .replace(/\s*,\s*/g, ', ')
              .replace(/\s+/g, ' ')
              .trim();
            const ke7 = separateDestination
              ? cleanCb
              : formatCombinedCountryBlock(cleanCb, cleanDest);
            const ke8 = separateDestination
              ? cleanDest && cleanDest.toUpperCase() !== 'ALL'
                ? cleanDest
                : ''
              : '';

            return createBlankERPRow({
              SampleNo: defaultSample,
              KeyEntry1: item.styleNo || '',
              KeyEntry2: item.color || '',
              KeyEntry3: item.poNo || '',
              KeyEntry4: item.mmt || '',
              KeyEntry6: item.size || '',
              KeyEntry7: ke7,
              KeyEntry8: ke8,
              KeyEntry9: item.item || fallbackItem,
              BreakDownQTY: Number(item.qty) || 0,
              Base: defaultBase,
              PriceVal: defaultPrice,
              PriceUnit: defaultPriceUnit,
            });
          });

        setRows(mappedRows);
        const firstRow = mappedRows[0];
        setGlobalSampleNo(firstRow.SampleNo || '');
        setGlobalUnitPrice(firstRow.PriceVal !== '' ? String(firstRow.PriceVal) : '');
        setGlobalItemName(firstRow.KeyEntry9 || '');
        setGlobalBase(firstRow.Base || '');
        setGlobalPriceUnit(firstRow.PriceUnit || '');
        setIsSourceLoaded(true);

        showToast(
          'AI Smart Detection Complete',
          `Extracted ${mappedRows.length} G-Offset ERP rows via Gemini AI.`,
          'success'
        );
      } else {
        showToast(
          'No Rows Extracted',
          'Could not extract structured breakdown rows from this file.',
          'error'
        );
      }
    } catch (err) {
      console.error(err);
      showToast(
        'AI Detection Notice',
        'AI extraction could not complete. Please verify your buyer file format.',
        'error'
      );
    } finally {
      setIsAiScanning(false);
    }
  };

  const processBuyerFile = (file) => {
    lastFileNameRef.current = file.name;
    setActiveSourceName(file.name);
    setUploadStatusText(`Detected file: ${file.name}`);

    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        lastRawWorkbookRef.current = workbook;

        const parsedRows = parseBuyerWorkbookToGOffset(workbook, file.name);
        if (parsedRows.length > 0) {
          pushUndoSnapshot();
          countryColorMapRef.current = {};
          setActiveCountryFilter(null);
          setRows(parsedRows);

          const firstRow = parsedRows[0];
          setGlobalSampleNo(firstRow.SampleNo || '');
          setGlobalUnitPrice(firstRow.PriceVal !== '' ? String(firstRow.PriceVal) : '');
          setGlobalItemName(firstRow.KeyEntry9 || '');
          setGlobalBase(firstRow.Base || '');
          setGlobalPriceUnit(firstRow.PriceUnit || '');
          setIsSourceLoaded(true);

          showToast(
            'Buyer File Auto-Detected!',
            `Converted "${file.name}" into ${parsedRows.length} G-Offset ERP rows.`,
            'success'
          );
        } else {
          showToast(
            'Complex Layout Detected',
            'Standard parser found 0 rows. Trying Gemini AI Smart Detection...',
            'info'
          );
          analyzeWithGeminiAI(true);
        }
      } catch (err) {
        console.error(err);
        showToast(
          'File Read Error',
          'Could not parse file. Ensure it is a valid .xlsx, .xls, or .csv.',
          'error'
        );
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const handleFileUpload = (e) => {
    if (e.target.files && e.target.files.length > 0) {
      processBuyerFile(e.target.files[0]);
      e.target.value = '';
    }
  };

  const handleDrop = (e) => {
    e.preventDefault();
    e.stopPropagation();
    setIsDragging(false);
    if (e.dataTransfer.files && e.dataTransfer.files.length > 0) {
      processBuyerFile(e.dataTransfer.files[0]);
    }
  };

  // =========================================================================
  // 9. EXPORT TO EXACT 2-SHEET G-OFFSET EXCEL (.XLSX)
  // =========================================================================
  const exportGOffsetExcel = () => {
    if (rows.length === 0) {
      showToast('No Data to Export', 'Please upload a buyer booking file first.', 'info');
      return;
    }

    const wb = XLSX.utils.book_new();
    const sheet1Headers = columns.map((c) => c.label);
    const sheet1BlankRow2 = new Array(columns.length).fill('');
    const sheet1DataRows = rows.map((row) =>
      columns.map((col) => {
        const val = row[col.key];
        if (col.type === 'number') {
          return val === '' || val === null || val === undefined ? '' : Number(val);
        }
        return val ?? '';
      })
    );

    const ws1 = XLSX.utils.aoa_to_sheet([sheet1Headers, sheet1BlankRow2, ...sheet1DataRows]);
    ws1['!cols'] = columns.map((c) => ({ wch: Math.max(10, Math.round(c.width / 8)) }));
    XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');

    const sheet2DataRows = sheet2Rows.map((r) => SHEET2_HEADERS.map((h) => r[h] ?? ''));
    const ws2 = XLSX.utils.aoa_to_sheet([SHEET2_HEADERS, ...sheet2DataRows]);
    ws2['!cols'] = SHEET2_HEADERS.map(() => ({ wch: 18 }));
    XLSX.utils.book_append_sheet(wb, ws2, 'Sheet2');

    const rawName = (exportFileName || 'G- Offset').trim();
    const finalFileName = rawName.toLowerCase().endsWith('.xlsx') ? rawName : `${rawName}.xlsx`;
    XLSX.writeFile(wb, finalFileName);

    showToast(
      'Excel Exported!',
      `Downloaded "${finalFileName}" in exact G-Offset 2-sheet ERP format.`,
      'success'
    );
  };

  // =========================================================================
  // DYNAMIC PDF PREVIEW DATA (UPLOADED WORKBOOK OR SAMPLE MODEL)
  // =========================================================================
  const uploadedPreviewSheet = useMemo(() => {
    if (!isDemoModalOpen || !lastRawWorkbookRef.current) return null;
    const sheetName = lastRawWorkbookRef.current.SheetNames[0];
    const ws = lastRawWorkbookRef.current.Sheets[sheetName];
    const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' }).filter((r) =>
      r.some((c) => String(c).trim() !== '')
    );
    return {
      fileName: lastFileNameRef.current || 'Uploaded Booking',
      sheetName,
      aoa,
    };
  }, [isDemoModalOpen, isSourceLoaded]);

  const sampleBookingModel = useMemo(() => buildDynamicSampleBookingModel(), []);

  const densityClasses = {
    auto: 'grid grid-cols-1 min-[480px]:grid-cols-2 md:grid-cols-3 xl:grid-cols-4 2xl:grid-cols-5 gap-3',
    5: 'grid grid-cols-1 min-[480px]:grid-cols-2 md:grid-cols-3 lg:grid-cols-4 xl:grid-cols-5 gap-2.5',
    8: 'grid grid-cols-2 sm:grid-cols-3 md:grid-cols-4 lg:grid-cols-6 xl:grid-cols-8 gap-2',
    10: 'grid grid-cols-2 sm:grid-cols-3 md:grid-cols-5 lg:grid-cols-7 xl:grid-cols-8 2xl:grid-cols-10 gap-1.5',
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased flex flex-col selection:bg-indigo-100 selection:text-indigo-900">
      <style>{`
        .row-resize-handle {
          position: absolute;
          bottom: 0;
          left: 0;
          right: 0;
          height: 5px;
          cursor: row-resize;
          z-index: 20;
          touch-action: none;
          transition: background-color 0.15s ease;
        }
        .row-resize-handle:hover { background-color: #4f46e5; }
        .col-resize-handle {
          position: absolute;
          top: 0;
          right: 0;
          bottom: 0;
          width: 5px;
          cursor: col-resize;
          z-index: 25;
          touch-action: none;
          transition: background-color 0.15s ease;
        }
        .col-resize-handle:hover { background-color: #4f46e5; }
        .erp-table thead th { position: sticky; top: 0; z-index: 15; }
        .erp-table tbody td.sticky-col,
        .erp-table thead th.sticky-col { position: sticky; left: 0; z-index: 16; }
        .erp-table thead th.sticky-col { z-index: 25; }
        .cell-input:focus {
          outline: none;
          background-color: #eef2ff;
          box-shadow: inset 0 0 0 2px #4f46e5;
        }
        @media print {
          body * { visibility: hidden; }
          #demoPdfPrintableSheet, #demoPdfPrintableSheet * { visibility: visible; }
          #demoPdfPrintableSheet {
            position: fixed;
            left: 0;
            top: 0;
            width: 100%;
            box-shadow: none !important;
            margin: 0 !important;
            padding: 12mm !important;
          }
        }
      `}</style>

      <main className="flex-1 max-w-[1680px] w-full mx-auto px-3 sm:px-6 py-4 sm:py-6 space-y-5">
        {/* HERO HEADER CARD */}
        <header className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-5">
            <div className="space-y-3">
              <Link
                to="/buyer/proster"
                className="inline-flex items-center gap-2 text-xs sm:text-sm font-semibold text-indigo-200 hover:text-white transition"
              >
                <ArrowLeft className="w-4 h-4" />
                Back to Proster Workspace
              </Link>

              <div className="flex items-start sm:items-center gap-3.5">
                <div className="w-11 h-11 sm:w-12 sm:h-12 shrink-0 rounded-2xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center text-indigo-300 shadow-inner">
                  <FileSpreadsheet className="w-6 h-6" />
                </div>
                <div>
                  <div className="flex items-center gap-2.5 flex-wrap">
                    <h1 className="text-xl sm:text-2xl font-extrabold tracking-tight text-white">
                      Proster Offset (Bandroll)
                    </h1>
                    <span className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-xs font-semibold bg-emerald-500/20 text-emerald-200 border border-emerald-400/30">
                      <span className="w-2 h-2 rounded-full bg-emerald-400"></span>
                      Skill Active: G-Offset Format
                    </span>
                  </div>
                  <p className="text-xs sm:text-sm text-slate-300 mt-0.5">
                    OffsetFlow ERP &bull; Buyer Booking Auto-Detector &rarr; Editable G-Offset ERP Automation
                  </p>
                </div>
              </div>
            </div>

            {/* Action Controls: Demo PDF, Filename Renamer, Undo & Export */}
            <div className="flex flex-wrap items-stretch gap-2 sm:gap-3 w-full lg:w-auto">
              <button
                type="button"
                onClick={() => setIsDemoModalOpen(true)}
                className="inline-flex items-center justify-center gap-2 px-4 py-2.5 rounded-xl text-sm font-extrabold text-amber-950 bg-gradient-to-r from-amber-300 via-amber-400 to-orange-400 hover:from-amber-400 hover:to-orange-500 border border-amber-500/40 shadow-md active:scale-[0.99] transition"
              >
                <FileText className="w-4 h-4 text-amber-950" />
                Demo PDF
              </button>

              <div className="flex items-center w-full sm:w-auto bg-white/10 border border-white/20 rounded-xl px-3 py-2 focus-within:border-indigo-400 focus-within:bg-white/15 transition">
                <span className="text-xs font-semibold uppercase tracking-wider text-indigo-200 mr-1.5">
                  File Name:
                </span>
                <input
                  type="text"
                  value={exportFileName}
                  onChange={(e) => setExportFileName(e.target.value)}
                  aria-label="Output Excel File Name"
                  className="bg-transparent text-sm sm:text-base font-bold text-white flex-1 min-w-0 sm:w-40 sm:flex-none focus:outline-none placeholder:text-slate-400"
                  placeholder="G- Offset"
                />
                <span className="text-sm font-mono font-semibold text-indigo-200 ml-1">.xlsx</span>
              </div>

              <button
                type="button"
                onClick={undoLastAction}
                disabled={undoStack.length === 0}
                title="Undo last edit"
                className="inline-flex items-center justify-center gap-1.5 px-3.5 py-2.5 rounded-xl text-sm font-semibold bg-white/10 border border-white/20 text-white hover:bg-white/20 disabled:opacity-40 disabled:cursor-not-allowed transition"
              >
                <Undo2 className="w-4 h-4" />
                Undo
              </button>

              <button
                type="button"
                onClick={exportGOffsetExcel}
                className="inline-flex flex-1 sm:flex-none items-center justify-center gap-2 px-4 sm:px-5 py-2.5 rounded-xl text-sm sm:text-base font-bold text-white bg-emerald-600 hover:bg-emerald-700 shadow-md active:scale-[0.99] transition"
              >
                <Download className="w-5 h-5" />
                Export G-Offset Excel
              </button>
            </div>
          </div>
        </header>

        {/* SECTION 1: BUYER FILE UPLOADER & GLOBAL DEFAULTS */}
        <section
          className={`grid grid-cols-1 ${rows.length > 0 ? 'xl:grid-cols-2' : ''} gap-4 sm:gap-5 items-start`}
        >
          {/* Card 1: Upload Zone */}
          <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs flex flex-col justify-between">
            <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
              <div>
                <h2 className="text-lg font-bold text-slate-900 flex items-center gap-2">
                  <span className="w-2.5 h-2.5 rounded-full bg-indigo-600"></span>
                  1. Buyer Booking File Auto-Detection
                </h2>
                <p className="text-sm text-slate-500">
                  Upload any buyer Excel (
                  <code className="font-mono text-xs bg-slate-100 px-1.5 py-0.5 rounded">
                    .xlsx, .xls, .csv
                  </code>
                  ) — unmerges cells, extracts sizes, and maps to G-Offset automatically.
                </p>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setIsDemoModalOpen(true)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-bold bg-amber-100 text-amber-900 border border-amber-300 hover:bg-amber-200 transition"
                >
                  Demo PDF
                </button>
                <button
                  type="button"
                  disabled={isAiScanning}
                  onClick={() => analyzeWithGeminiAI(false)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-bold bg-slate-900 hover:bg-indigo-600 text-white disabled:opacity-50 transition"
                >
                  <Sparkles className="w-3.5 h-3.5 text-amber-400" />
                  {isAiScanning ? 'AI Scanning...' : 'AI Smart Detect'}
                </button>
              </div>
            </div>

            <div
              onDragOver={(e) => {
                e.preventDefault();
                e.stopPropagation();
                setIsDragging(true);
              }}
              onDragLeave={(e) => {
                e.preventDefault();
                e.stopPropagation();
                setIsDragging(false);
              }}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
              className={`group relative border-2 border-dashed rounded-xl p-5 text-center cursor-pointer transition flex flex-col sm:flex-row items-center justify-between gap-4 ${
                isDragging
                  ? 'border-indigo-500 bg-indigo-50/70'
                  : 'border-slate-300 hover:border-indigo-500 bg-slate-50/70 hover:bg-indigo-50/40'
              }`}
            >
              <input
                ref={fileInputRef}
                type="file"
                accept=".xlsx,.xls,.csv"
                className="hidden"
                onChange={handleFileUpload}
              />
              <div className="flex items-center gap-4 text-left">
                <div className="w-12 h-12 rounded-xl bg-white border border-slate-200 shadow-xs flex items-center justify-center text-indigo-600 group-hover:scale-105 transition shrink-0">
                  <Upload className="w-6 h-6" />
                </div>
                <div>
                  <p className="text-base font-bold text-slate-800">
                    Drop Buyer Booking Excel here or{' '}
                    <span className="text-indigo-600 underline">Browse File</span>
                  </p>
                  <p className="text-sm text-slate-500 mt-0.5">{uploadStatusText}</p>
                </div>
              </div>
              <span className="px-4 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-sm font-bold shadow-xs transition shrink-0">
                Select Buyer File
              </span>
            </div>

            {/* Active Source Status Pill */}
            <div className="mt-3 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600 bg-slate-100/80 px-3.5 py-2 rounded-xl border border-slate-200">
              <span className="font-medium flex items-center gap-2">
                <span
                  className={`w-2 h-2 rounded-full ${
                    isSourceLoaded ? 'bg-emerald-500' : 'bg-amber-400'
                  }`}
                ></span>
                Source File: <strong className="text-slate-900">{activeSourceName}</strong>
              </span>
              <span className="font-mono font-semibold text-indigo-700">
                {rows.length} Rows &bull; {summaryData.blockKeys.length} Country Blocks
              </span>
            </div>
          </div>

          {/* Card 2: Global ERP Defaults & Batch Override */}
          {rows.length > 0 && (
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs flex flex-col justify-between">
              <div>
                <h2 className="text-lg font-bold text-slate-900 flex items-center gap-2 mb-1">
                  <span className="w-2.5 h-2.5 rounded-full bg-emerald-500"></span>
                  2. Global ERP Defaults &amp; Batch Override
                </h2>
                <p className="text-sm text-slate-500 mb-4">
                  Update Sample No, Price, Item Name, or Unit across all rows or selected country blocks.
                </p>
              </div>

              <div className="grid grid-cols-1 min-[420px]:grid-cols-2 md:grid-cols-3 gap-3">
                <div>
                  <label className="block text-xs font-bold uppercase tracking-wider text-slate-500 mb-1">
                    Global Sample No
                  </label>
                  <input
                    type="text"
                    value={globalSampleNo}
                    onChange={(e) => setGlobalSampleNo(e.target.value)}
                    placeholder="Sample No"
                    className="w-full px-3 py-2 text-sm font-mono font-bold text-slate-900 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold uppercase tracking-wider text-slate-500 mb-1">
                    Unit Price ($)
                  </label>
                  <input
                    type="number"
                    step="0.01"
                    value={globalUnitPrice}
                    onChange={(e) => setGlobalUnitPrice(e.target.value)}
                    placeholder="0.00"
                    className="w-full px-3 py-2 text-sm font-mono font-bold text-slate-900 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold uppercase tracking-wider text-slate-500 mb-1">
                    Item (KeyEntry9)
                  </label>
                  <input
                    type="text"
                    value={globalItemName}
                    onChange={(e) => setGlobalItemName(e.target.value)}
                    placeholder="Item Name"
                    className="w-full px-3 py-2 text-sm font-bold text-slate-900 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold uppercase tracking-wider text-slate-500 mb-1">
                    Base Unit
                  </label>
                  <input
                    type="text"
                    value={globalBase}
                    onChange={(e) => setGlobalBase(e.target.value)}
                    placeholder="PC"
                    className="w-full px-3 py-2 text-sm font-mono font-bold text-slate-900 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                  />
                </div>
                <div>
                  <label className="block text-xs font-bold uppercase tracking-wider text-slate-500 mb-1">
                    Price Unit
                  </label>
                  <input
                    type="text"
                    value={globalPriceUnit}
                    onChange={(e) => setGlobalPriceUnit(e.target.value)}
                    placeholder="/PC"
                    className="w-full px-3 py-2 text-sm font-mono font-bold text-slate-900 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                  />
                </div>
                <div className="flex items-end">
                  <button
                    type="button"
                    onClick={applyGlobalDefaultsToAll}
                    className="w-full py-2 px-3 rounded-xl text-sm font-bold text-white bg-indigo-600 hover:bg-indigo-700 shadow-xs transition"
                  >
                    Apply to All
                  </button>
                </div>
              </div>
            </div>
          )}
        </section>

        {/* SECTION 2: MASTER SUMMARY DATA (COUNTRY-WISE COLOR BLOCKS) */}
        {rows.length > 0 && (
          <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
            <div className="flex flex-col xl:flex-row xl:items-center justify-between gap-3 sm:gap-4">
              <div>
                <h2 className="text-lg font-bold text-slate-900 flex items-center gap-2">
                  <span className="w-2.5 h-2.5 rounded-full bg-amber-500"></span>
                  3. Master Summary Data — Country-Wise Color Blocks
                </h2>
                <p className="text-sm text-slate-500">
                  Each Country Block &amp; Destination gets a distinct color theme. Edit Sample No &amp; Price directly per country block or click a block to filter the ERP sheet.
                </p>
              </div>

              <div className="flex flex-wrap items-center gap-2 sm:gap-2.5">
                <div className="flex items-center bg-slate-100 p-1 rounded-xl border border-slate-200 text-xs font-bold">
                  <span className="px-2 text-slate-500">Cards/Row:</span>
                  {['auto', '5', '8', '10'].map((mode) => (
                    <button
                      key={mode}
                      type="button"
                      onClick={() => setSummaryDensity(mode)}
                      className={`px-2.5 py-1 rounded-lg capitalize transition ${
                        summaryDensity === mode
                          ? 'bg-white text-indigo-700 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {mode}
                    </button>
                  ))}
                </div>

                <div className="px-3.5 py-1.5 rounded-xl bg-slate-900 text-white text-xs font-bold">
                  Total Rows:{' '}
                  <span className="font-mono text-amber-300 ml-1">
                    {rows.length.toLocaleString()}
                  </span>
                </div>
                <div className="px-3.5 py-1.5 rounded-xl bg-indigo-50 text-indigo-900 border border-indigo-200 text-xs font-bold">
                  Total Qty:{' '}
                  <span className="font-mono text-indigo-700 ml-1">
                    {summaryData.totalQty.toLocaleString()}
                  </span>
                </div>
                <div className="px-3.5 py-1.5 rounded-xl bg-emerald-50 text-emerald-900 border border-emerald-200 text-xs font-bold">
                  Total Value:{' '}
                  <span className="font-mono text-emerald-700 ml-1">
                    ${summaryData.totalValue.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                  </span>
                </div>

                {activeCountryFilter && (
                  <button
                    type="button"
                    onClick={() => setActiveCountryFilter(null)}
                    className="px-3 py-1.5 rounded-xl text-xs font-bold bg-rose-100 text-rose-700 hover:bg-rose-200 transition"
                  >
                    Filter: {activeCountryFilter} ✕
                  </button>
                )}
              </div>
            </div>

            <div className={densityClasses[summaryDensity] || densityClasses.auto}>
              {summaryData.blockKeys.map((key) => {
                const g = summaryData.groups[key];
                const theme = getCountryTheme(key);
                const isFiltered = activeCountryFilter === key;
                const sampleDisplay =
                  g.sampleNos.size === 1
                    ? [...g.sampleNos][0]
                    : g.sampleNos.size > 1
                    ? 'MIXED'
                    : '';
                const priceDisplay = g.prices.size === 1 ? String([...g.prices][0]) : '';

                return (
                  <div
                    key={key}
                    className={`rounded-xl border-2 ${
                      isFiltered ? 'ring-2 ring-slate-900 border-slate-900' : theme.border
                    } ${theme.bg} p-2.5 shadow-xs transition flex flex-col justify-between`}
                  >
                    <div>
                      <div className="flex items-center justify-between gap-1 mb-1.5">
                        <span
                          className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-md text-[11px] font-extrabold text-white ${theme.headerBg} truncate min-w-0 flex-1`}
                          title={key}
                        >
                          {key}
                        </span>
                        <button
                          type="button"
                          onClick={() => toggleCountryFilter(key)}
                          title={`Filter ERP Grid by ${key}`}
                          className="p-1 rounded-md bg-white/80 hover:bg-white text-slate-700 border border-slate-200/80 text-[10px] font-bold"
                        >
                          {isFiltered ? '✓' : 'Filter'}
                        </button>
                        <button
                          type="button"
                          onClick={() => removeCountryBlock(key)}
                          title={`Remove entire ${key} block from data`}
                          aria-label={`Remove block ${key}`}
                          className="px-1.5 py-1 rounded-md bg-rose-50 hover:bg-rose-100 text-rose-600 border border-rose-200 text-[10px] font-black leading-none"
                        >
                          <Trash2 className="w-3 h-3" />
                        </button>
                      </div>

                      <div className={`flex items-baseline justify-between text-xs font-bold ${theme.accentText} mb-2`}>
                        <span>{g.rows.length} rows</span>
                        <span className="font-mono text-sm font-extrabold">
                          {g.qty.toLocaleString()} pcs
                        </span>
                      </div>
                      <div className="text-[10px] font-bold uppercase text-slate-500 mb-1">
                        Country: <span className="text-slate-800">{g.destination || '—'}</span>
                      </div>

                      <div className="mb-2 rounded-lg bg-white/80 border border-black/10 divide-y divide-black/5">
                        {Object.values(g.colors).map((c) => (
                          <div
                            key={`${c.style}||${c.color}`}
                            className="flex items-center justify-between gap-2 px-2 py-1"
                            title={`${c.style} ${c.color}`}
                          >
                            <span className="flex items-center gap-1.5 min-w-0">
                              <span
                                className="inline-block w-2.5 h-2.5 rounded-full border border-black/20 shrink-0"
                                style={{ backgroundColor: colorSwatchCSS(c.color) }}
                              ></span>
                              <span className="text-[11px] font-bold text-slate-800 truncate">
                                {c.color}
                                {c.style && (
                                  <span className="text-slate-400 font-mono font-semibold ml-1">
                                    {c.style}
                                  </span>
                                )}
                              </span>
                            </span>
                            <span className="flex items-center gap-1 shrink-0">
                              <span className="font-mono text-[11px] font-extrabold text-slate-900">
                                {c.qty.toLocaleString()}
                              </span>
                              <button
                                type="button"
                                onClick={() => removeBlockColor(key, c.style, c.color)}
                                title={`Remove ${c.color} from ${key}`}
                                aria-label={`Remove color ${c.color}`}
                                className="w-5 h-5 inline-flex items-center justify-center rounded text-rose-500 hover:bg-rose-100 hover:text-rose-700 text-[11px] font-black leading-none"
                              >
                                ✕
                              </button>
                            </span>
                          </div>
                        ))}
                      </div>
                    </div>

                    <div className="space-y-1.5 pt-1.5 border-t border-black/10">
                      <div>
                        <label className="block text-[10px] font-bold uppercase text-slate-500">
                          Sample No
                        </label>
                        <input
                          key={`${key}_sample_${sampleDisplay}`}
                          type="text"
                          defaultValue={sampleDisplay}
                          placeholder="Sample No"
                          onBlur={(e) => {
                            if (e.target.value !== sampleDisplay) {
                              updateBlockField(key, 'SampleNo', e.target.value);
                            }
                          }}
                          onKeyDown={(e) => {
                            if (e.key === 'Enter') e.currentTarget.blur();
                          }}
                          className="w-full px-2 py-1 text-xs font-mono font-bold bg-white/95 border border-slate-300 rounded-lg focus:border-indigo-600 focus:outline-none"
                        />
                      </div>
                      <div className="flex items-center gap-1.5">
                        <div className="flex-1">
                          <label className="block text-[10px] font-bold uppercase text-slate-500">
                            Price
                          </label>
                          <input
                            key={`${key}_price_${priceDisplay}`}
                            type="number"
                            step="0.01"
                            defaultValue={priceDisplay}
                            placeholder="0.00"
                            onBlur={(e) => {
                              if (e.target.value !== priceDisplay) {
                                updateBlockField(key, 'PriceVal', e.target.value);
                              }
                            }}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') e.currentTarget.blur();
                            }}
                            className="w-full px-2 py-1 text-xs font-mono font-bold bg-white/95 border border-slate-300 rounded-lg focus:border-indigo-600 focus:outline-none"
                          />
                        </div>
                        <div className="text-right pt-3">
                          <span className="font-mono text-[11px] font-extrabold text-slate-700">
                            ${g.value.toFixed(2)}
                          </span>
                        </div>
                      </div>
                    </div>
                  </div>
                );
              })}
            </div>
          </section>
        )}

        {/* SECTION 3: EDITABLE & RESIZABLE G-OFFSET ERP GRID */}
        {rows.length > 0 && (
          <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden flex flex-col">
            {/* Grid Toolbar */}
            <div className="p-4 sm:p-5 border-b border-slate-200 bg-slate-50/90 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-3">
                {/* Sheet Tabs */}
                <div className="flex flex-wrap items-center gap-2 w-full md:w-auto">
                  <button
                    type="button"
                    onClick={() => setActiveTab('sheet1')}
                    className={`px-4 py-2 rounded-xl text-sm font-bold transition ${
                      activeTab === 'sheet1'
                        ? 'bg-indigo-600 text-white shadow-xs'
                        : 'bg-white text-slate-700 border border-slate-200 hover:bg-slate-100'
                    }`}
                  >
                    Sheet1 <span className="hidden sm:inline">(ERP Data — 23 Cols)</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setActiveTab('sheet2')}
                    className={`px-4 py-2 rounded-xl text-sm font-bold transition ${
                      activeTab === 'sheet2'
                        ? 'bg-indigo-600 text-white shadow-xs'
                        : 'bg-white text-slate-700 border border-slate-200 hover:bg-slate-100'
                    }`}
                  >
                    Sheet2 <span className="hidden sm:inline">(Item Master — 21 Cols)</span>
                  </button>
                </div>

                {/* Smart View, Dest Mode, Cols A–I Toggle, Hide Empty Cols, Row Height Presets & Actions */}
                <div className="flex flex-wrap items-center gap-2">
                  <div className="flex items-center bg-white border border-slate-200 rounded-xl px-2.5 py-1.5 text-xs font-bold">
                    <span className="text-slate-500 mr-1.5">View:</span>
                    <select
                      value={smartGroupMode}
                      onChange={(e) => setSmartGroupMode(e.target.value)}
                      className="bg-transparent text-slate-800 focus:outline-none"
                    >
                      <option value="flat">Flat ERP Rows</option>
                      <option value="country">Grouped by Country Block</option>
                      <option value="style">Grouped by Style &amp; Color</option>
                    </select>
                    <span className="mx-2 text-slate-300">|</span>
                    <span className="text-slate-500 mr-1.5">Dest:</span>
                    <select
                      value={separateDestination ? 'separate' : 'combined'}
                      onChange={(e) => handleSetSeparateDestinationMode(e.target.value === 'separate')}
                      className="bg-transparent text-indigo-700 focus:outline-none"
                    >
                      <option value="combined">Block + Dist</option>
                      <option value="separate">Separate Block and Dist</option>
                    </select>
                  </div>

                  <button
                    type="button"
                    onClick={() => setHideColsAtoI((prev) => !prev)}
                    className="px-3 py-1.5 rounded-xl text-xs font-bold bg-indigo-50 border border-indigo-200 text-indigo-800 hover:bg-indigo-100 transition"
                  >
                    {hideColsAtoI ? 'Show Cols A–I' : 'Hide Cols A–I'}
                  </button>

                  <button
                    type="button"
                    onClick={() => setHideEmptyCols((prev) => !prev)}
                    className="px-3 py-1.5 rounded-xl text-xs font-bold bg-white border border-slate-200 text-slate-700 hover:bg-slate-100 transition"
                  >
                    {hideEmptyCols ? 'Show All Cols' : 'Hide Empty Cols'}
                  </button>

                  <div className="flex items-center bg-white border border-slate-200 rounded-xl p-0.5 text-xs font-bold">
                    <span className="px-2 text-slate-500">Row Size:</span>
                    {[
                      { label: 'S', px: 34 },
                      { label: 'M', px: 44 },
                      { label: 'L', px: 58 },
                      { label: 'XL', px: 74 },
                    ].map((preset) => (
                      <button
                        key={preset.label}
                        type="button"
                        onClick={() => setAllRowHeights(preset.px)}
                        className="px-2 py-1 rounded-lg hover:bg-indigo-50 hover:text-indigo-700 transition"
                      >
                        {preset.label}
                      </button>
                    ))}
                  </div>

                  <button
                    type="button"
                    onClick={addNewERPRow}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-bold bg-emerald-600 text-white hover:bg-emerald-700 shadow-xs transition"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Add Row
                  </button>
                  <button
                    type="button"
                    onClick={resetWorkspace}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-bold bg-rose-50 text-rose-700 border border-rose-200 hover:bg-rose-100 transition"
                  >
                    Clear All Data
                  </button>
                </div>
              </div>

              {/* Search, Bulk Column Fill/Clear, and Find & Replace */}
              <div className="grid grid-cols-1 lg:grid-cols-12 gap-2.5 pt-1">
                <div className="lg:col-span-4 relative">
                  <input
                    type="text"
                    value={gridSearchInput}
                    onChange={(e) => setGridSearchInput(e.target.value)}
                    placeholder="Search Style, Color, PO, Size, Country Block..."
                    className="w-full pl-9 pr-3 py-2 text-sm rounded-xl bg-white border border-slate-200 focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                  />
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-2.5" />
                </div>

                <div className="lg:col-span-5 flex flex-wrap sm:flex-nowrap items-center gap-1.5 bg-white border border-slate-200 rounded-xl px-2.5 py-1.5">
                  <span className="text-xs font-bold text-slate-500 shrink-0">Column:</span>
                  <select
                    value={bulkColSelect}
                    onChange={(e) => setBulkColSelect(e.target.value)}
                    className="text-xs font-mono font-bold text-slate-800 bg-transparent focus:outline-none max-w-[140px] min-w-0"
                  >
                    {columns.map((c) => (
                      <option key={c.key} value={c.key}>
                        {c.colLetter}: {c.label}
                      </option>
                    ))}
                  </select>
                  <input
                    type="text"
                    value={bulkFillValue}
                    onChange={(e) => setBulkFillValue(e.target.value)}
                    placeholder="New value..."
                    className="flex-1 min-w-[90px] w-full text-xs px-2 py-1 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={bulkFillSelectedColumn}
                    className="px-2.5 py-1 rounded-lg text-xs font-bold bg-indigo-600 text-white hover:bg-indigo-700 shrink-0"
                  >
                    Fill
                  </button>
                  <button
                    type="button"
                    onClick={() => clearColumnData(bulkColSelect)}
                    className="px-2.5 py-1 rounded-lg text-xs font-bold bg-rose-100 text-rose-700 hover:bg-rose-200 shrink-0"
                  >
                    Clear Col
                  </button>
                </div>

                <div className="lg:col-span-3 flex items-center gap-1.5 bg-white border border-slate-200 rounded-xl px-2.5 py-1.5">
                  <input
                    type="text"
                    value={findTextInput}
                    onChange={(e) => setFindTextInput(e.target.value)}
                    placeholder="Find..."
                    className="w-1/2 min-w-0 text-xs px-2 py-1 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none"
                  />
                  <input
                    type="text"
                    value={replaceTextInput}
                    onChange={(e) => setReplaceTextInput(e.target.value)}
                    placeholder="Replace..."
                    className="w-1/2 min-w-0 text-xs px-2 py-1 bg-slate-50 border border-slate-200 rounded-lg focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={findAndReplaceAll}
                    className="px-2.5 py-1 rounded-lg text-xs font-bold bg-slate-900 hover:bg-indigo-600 text-white shrink-0"
                  >
                    Swap
                  </button>
                </div>
              </div>
            </div>

            {/* Scrollable ERP Table */}
            <div className="overflow-x-auto overflow-y-auto max-h-[65vh] sm:max-h-[620px] relative">
              {activeTab === 'sheet1' ? (
                <table className="erp-table w-full border-collapse text-left">
                  <thead>
                    <tr className="bg-slate-900 text-white text-xs font-bold uppercase tracking-wider">
                      <th className="sticky-col bg-slate-900 px-3 py-3 text-center w-24 border-r border-slate-700">
                        # / Resize
                      </th>
                      {visibleCols.map((col) => (
                        <th
                          key={col.key}
                          style={{ minWidth: `${col.width}px`, width: `${col.width}px` }}
                          className="relative px-3 py-2.5 border-r border-slate-700 select-none"
                        >
                          <div className="flex items-center justify-between gap-1">
                            <div>
                              <span className="text-[10px] font-mono text-indigo-300 block">
                                {col.colLetter}
                              </span>
                              <span>{col.label}</span>
                            </div>
                            <button
                              type="button"
                              onClick={() => clearColumnData(col.key)}
                              title={`Clear all data in ${col.colLetter} (${col.label})`}
                              className="p-1 rounded hover:bg-rose-600/80 text-slate-400 hover:text-white transition"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </div>
                          <div
                            className="col-resize-handle"
                            onPointerDown={(e) => startColResize(e, col.key)}
                          />
                        </th>
                      ))}
                      <th className="px-3 py-2.5 text-center w-24">Actions</th>
                    </tr>
                    <tr className="bg-slate-50/90 border-b border-slate-300 text-[10px] font-mono text-slate-500">
                      <td className="sticky-col bg-slate-100 px-3 py-1 text-center font-bold border-r border-slate-300">
                        Row 2
                      </td>
                      {visibleCols.map((col) => (
                        <td
                          key={col.key}
                          className={`px-3 py-1 border-r border-slate-200 ${
                            col.redMarker ? 'bg-rose-500/20 text-rose-800 font-bold' : ''
                          }`}
                        >
                          {col.redMarker ? 'ERP Key Field' : 'Blank Separator'}
                        </td>
                      ))}
                      <td className="px-2 py-1 text-center">—</td>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 bg-white">
                    {renderItems.map((item) => {
                      if (item.type === 'group') {
                        return (
                          <tr
                            key={`grp_${item.title}`}
                            className="bg-indigo-50/90 border-y border-indigo-200"
                          >
                            <td
                              colSpan={visibleCols.length + 2}
                              className="px-4 py-2 text-xs font-extrabold text-indigo-950"
                            >
                              {item.title} —{' '}
                              <span className="font-mono text-indigo-700">
                                {item.count} rows &bull; {item.subQty.toLocaleString()} pcs
                              </span>
                            </td>
                          </tr>
                        );
                      }

                      const r = item.row;
                      const theme = getCountryTheme(getCountryBlockKey(r));
                      return (
                        <tr
                          key={r._id}
                          style={{ height: `${r._height || 44}px` }}
                          className="hover:bg-slate-50/90 transition-colors"
                        >
                          <td className="sticky-col bg-white px-2 py-1 text-center border-r border-slate-200 relative select-none">
                            <div className="flex items-center justify-center gap-1.5">
                              <span
                                className={`w-2.5 h-2.5 rounded-full ${theme.dot}`}
                                title={getCountryBlockKey(r)}
                              ></span>
                              <span className="font-mono text-xs font-bold text-slate-600">
                                {item.displayIdx}
                              </span>
                            </div>
                            <div
                              className="row-resize-handle"
                              onPointerDown={(e) => startRowResize(e, r._id)}
                            />
                          </td>
                          {visibleCols.map((col) => {
                            const val = r[col.key] ?? '';
                            const isNum = col.type === 'number';
                            return (
                              <td
                                key={`${r._id}_${col.key}`}
                                className="p-0 border-r border-slate-200 align-middle"
                              >
                                <input
                                  key={`${r._id}_${col.key}_${val}`}
                                  type={isNum ? 'number' : 'text'}
                                  step={isNum ? 'any' : undefined}
                                  defaultValue={val}
                                  onBlur={(e) => updateCellValue(r._id, col.key, e.target.value)}
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') e.currentTarget.blur();
                                  }}
                                  className={`cell-input w-full h-full px-2.5 py-1.5 text-sm font-medium text-slate-900 bg-transparent ${
                                    isNum ? 'font-mono text-right font-bold' : ''
                                  }`}
                                />
                              </td>
                            );
                          })}
                          <td className="px-2 py-1 text-center whitespace-nowrap">
                            <button
                              type="button"
                              onClick={() => duplicateERPRow(r._id)}
                              title="Duplicate Row"
                              className="p-1 text-slate-500 hover:text-indigo-600 rounded inline-flex items-center"
                            >
                              <Copy className="w-3.5 h-3.5" />
                            </button>
                            <button
                              type="button"
                              onClick={() => deleteERPRow(r._id)}
                              title="Delete Row"
                              className="p-1 text-slate-500 hover:text-rose-600 rounded inline-flex items-center ml-1"
                            >
                              <X className="w-3.5 h-3.5" />
                            </button>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              ) : (
                <table className="erp-table w-full border-collapse text-left">
                  <thead>
                    <tr className="bg-slate-900 text-white text-xs font-bold uppercase tracking-wider">
                      <th className="sticky-col bg-slate-900 px-3 py-3 text-center w-16 border-r border-slate-700">
                        #
                      </th>
                      {SHEET2_HEADERS.map((h) => (
                        <th key={h} className="px-3 py-3 border-r border-slate-700 min-w-[145px]">
                          {h}
                        </th>
                      ))}
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 bg-white">
                    {sheet2Rows.length === 0 ? (
                      <tr>
                        <td
                          colSpan={SHEET2_HEADERS.length + 1}
                          className="px-6 py-8 text-center text-sm text-slate-500"
                        >
                          Sheet2 preserves the 21-column Item Master header structure for G-Offset ERP upload.
                        </td>
                      </tr>
                    ) : (
                      sheet2Rows.map((row, idx) => (
                        <tr key={idx} className="hover:bg-slate-50">
                          <td className="sticky-col bg-white px-3 py-2 text-center font-mono text-xs font-bold border-r border-slate-200">
                            {idx + 2}
                          </td>
                          {SHEET2_HEADERS.map((h) => (
                            <td key={h} className="px-3 py-2 text-sm border-r border-slate-200">
                              {row[h] ?? ''}
                            </td>
                          ))}
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              )}
            </div>
          </section>
        )}
      </main>

      {/* DYNAMIC DEMO PDF / DOCUMENT VIEWER MODAL */}
      {isDemoModalOpen && (
        <div
          onClick={(e) => {
            if (e.target === e.currentTarget) setIsDemoModalOpen(false);
          }}
          className="fixed inset-0 z-50 bg-slate-950/75 backdrop-blur-xs flex items-center justify-center p-2 sm:p-5 overflow-y-auto"
          role="dialog"
          aria-modal="true"
          aria-labelledby="demoPdfModalTitle"
        >
          <div className="bg-slate-800 border border-slate-700 rounded-2xl shadow-2xl w-full max-w-6xl max-h-[94vh] flex flex-col overflow-hidden my-auto">
            {/* Modal Header */}
            <div className="bg-slate-900 text-white px-3 sm:px-5 py-3 border-b border-slate-700 flex flex-wrap items-center justify-between gap-2.5 shrink-0">
              <div className="flex items-center gap-2.5 min-w-0">
                <span className="px-2 py-0.5 rounded bg-rose-600 text-white text-[11px] font-extrabold uppercase tracking-wider shrink-0">
                  PDF
                </span>
                <h3 id="demoPdfModalTitle" className="text-sm sm:text-base font-bold truncate">
                  {uploadedPreviewSheet
                    ? `${uploadedPreviewSheet.fileName} — Document Preview`
                    : `${sampleBookingModel.fileName} — Buyer Carton Sticker Booking`}
                </h3>
                <span className="hidden md:inline-block text-xs text-slate-400 font-mono">
                  Page 1 of 1
                </span>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={loadDemoPdfIntoERP}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl text-xs sm:text-sm font-extrabold bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs transition"
                >
                  <Upload className="w-4 h-4" />
                  Load into ERP Grid
                </button>

                <button
                  type="button"
                  onClick={() => window.print()}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs sm:text-sm font-bold bg-slate-700 hover:bg-slate-600 text-white transition"
                >
                  <Printer className="w-4 h-4" />
                  Print / Save PDF
                </button>

                <button
                  type="button"
                  onClick={() => setIsDemoModalOpen(false)}
                  aria-label="Close PDF Viewer"
                  className="inline-flex items-center justify-center w-9 h-9 rounded-xl bg-slate-700/80 hover:bg-rose-600 text-slate-200 hover:text-white transition font-bold"
                >
                  <X className="w-4 h-4" />
                </button>
              </div>
            </div>

            {/* Dynamic PDF Document Viewport Canvas */}
            <div className="flex-1 overflow-auto p-3 sm:p-6 bg-slate-700/80">
              <div
                id="demoPdfPrintableSheet"
                className="bg-white text-slate-900 max-w-[1050px] mx-auto rounded-lg shadow-2xl border border-slate-300 p-4 sm:p-8 space-y-4 text-xs sm:text-sm"
              >
                {uploadedPreviewSheet ? (
                  <>
                    <div className="border-b-2 border-slate-900 pb-3 flex flex-wrap justify-between items-center gap-2">
                      <div>
                        <h4 className="text-lg font-extrabold text-slate-900">
                          {uploadedPreviewSheet.fileName}
                        </h4>
                        <p className="text-xs text-slate-500">
                          Sheet: {uploadedPreviewSheet.sheetName} &bull;{' '}
                          {uploadedPreviewSheet.aoa.length} non-empty rows
                        </p>
                      </div>
                      <span className="px-2.5 py-1 rounded bg-slate-100 border border-slate-300 text-xs font-mono font-bold">
                        Dynamic Document Render
                      </span>
                    </div>
                    <div className="overflow-x-auto">
                      <table className="w-full border-collapse border border-slate-400 text-[11px]">
                        <tbody>
                          {uploadedPreviewSheet.aoa.slice(0, 60).map((r, idx) => (
                            <tr key={idx} className={idx === 0 ? 'bg-slate-100 font-bold' : ''}>
                              {r.map((cell, ci) => (
                                <td
                                  key={ci}
                                  className="border border-slate-300 px-2 py-1 whitespace-nowrap"
                                >
                                  {cell}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  </>
                ) : (
                  (() => {
                    const m = sampleBookingModel;
                    const totalQty = m.rows.reduce((s, r) => s + (Number(r[9]) || 0), 0);
                    const totalCtn = m.rows.reduce((s, r) => s + (Number(r[11]) || 0), 0);
                    const totalSticker = m.rows.reduce((s, r) => s + (Number(r[12]) || 0), 0);
                    const totalBooking = m.rows.reduce((s, r) => s + (Number(r[13]) || 0), 0);

                    return (
                      <>
                        <div className="flex flex-wrap justify-between items-start gap-4 border-b-2 border-slate-900 pb-3">
                          <div>
                            <h4 className="text-xl font-extrabold tracking-tight text-slate-900">
                              {m.company}
                            </h4>
                            <p className="text-xs text-slate-600">
                              {m.address1}, {m.address2}
                            </p>
                            <p className="text-xs text-slate-600">
                              Tel: {m.phone} | Cell: {m.cell} | Email: {m.email}
                            </p>
                          </div>
                          <div className="text-right">
                            <span className="inline-block px-3 py-1 rounded bg-slate-900 text-white font-mono font-bold text-xs">
                              {m.poNo}
                            </span>
                            <p className="text-xs text-slate-600 mt-1">
                              Attn: <strong>{m.attn}</strong> | From: <strong>{m.from}</strong>
                            </p>
                          </div>
                        </div>

                        <div className="bg-amber-50 border border-amber-300 rounded px-3 py-2 font-bold text-slate-900 text-xs sm:text-sm">
                          Sub: {m.subject}
                        </div>

                        <div className="overflow-x-auto">
                          <table className="w-full border-collapse border border-slate-400 text-[11px]">
                            <thead>
                              <tr className="bg-slate-200 text-slate-900 font-bold">
                                {m.headers.map((h, i) => (
                                  <th
                                    key={i}
                                    className="border border-slate-400 px-2 py-1.5 text-left"
                                  >
                                    {h}
                                  </th>
                                ))}
                              </tr>
                            </thead>
                            <tbody>
                              {m.rows.map((r, ri) => (
                                <tr key={ri}>
                                  {r.map((cell, ci) => (
                                    <td
                                      key={ci}
                                      className={`border border-slate-300 px-2 py-1 ${
                                        [9, 10, 11, 12, 13].includes(ci)
                                          ? 'text-right font-mono'
                                          : ''
                                      }`}
                                    >
                                      {cell}
                                    </td>
                                  ))}
                                </tr>
                              ))}
                              <tr className="bg-slate-100 font-extrabold">
                                <td
                                  colSpan={9}
                                  className="border border-slate-400 px-2 py-1.5 text-right"
                                >
                                  TOTAL =
                                </td>
                                <td className="border border-slate-400 px-2 py-1.5 text-right font-mono">
                                  {totalQty.toLocaleString()} Pcs
                                </td>
                                <td className="border border-slate-400 px-2 py-1.5"></td>
                                <td className="border border-slate-400 px-2 py-1.5 text-right font-mono">
                                  {totalCtn.toLocaleString()}
                                </td>
                                <td className="border border-slate-400 px-2 py-1.5 text-right font-mono">
                                  {totalSticker.toLocaleString()} Pcs
                                </td>
                                <td className="border border-slate-400 px-2 py-1.5 text-right font-mono text-indigo-800">
                                  {totalBooking.toLocaleString()} Pcs
                                </td>
                                <td className="border border-slate-400 px-2 py-1.5"></td>
                              </tr>
                            </tbody>
                          </table>
                        </div>

                        <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 pt-2 text-xs text-slate-700 border-t border-slate-300">
                          <div>
                            <p>
                              <strong>Booking Order Date:</strong> {m.bookingDate}
                            </p>
                            <p>
                              <strong>Delivery Place:</strong> {m.deliveryPlace}
                            </p>
                            <p>
                              <strong>Delivery Date:</strong> {m.deliveryDate}
                            </p>
                            <p className="mt-2 italic">Plz provide the P/I asap.</p>
                          </div>
                          <div className="sm:text-right">
                            <p>Thanks &amp; Best Regards,</p>
                            <p className="font-bold text-slate-900 mt-1">
                              Mr. Zhu Jun Ao, General Manager, Prostar Apparels Ltd.
                            </p>
                            <p>Cell# +88-01710-146547</p>
                          </div>
                        </div>
                      </>
                    );
                  })()
                )}
              </div>
            </div>
          </div>
        </div>
      )}

      {/* TOAST NOTIFICATIONS */}
      <div className="fixed bottom-3 left-3 right-3 sm:left-auto sm:bottom-5 sm:right-5 z-50 flex flex-col gap-2.5 sm:max-w-md pointer-events-none">
        {toasts.map((t) => {
          const styles = {
            success: 'bg-emerald-950 text-white border-emerald-700',
            error: 'bg-rose-950 text-white border-rose-700',
            info: 'bg-slate-900 text-white border-slate-700',
          };
          const Icon =
            t.type === 'success' ? CheckCircle2 : t.type === 'error' ? AlertCircle : Info;
          return (
            <div
              key={t.id}
              className={`pointer-events-auto rounded-xl border px-4 py-3 shadow-xl flex items-start gap-2.5 ${
                styles[t.type] || styles.info
              }`}
            >
              <Icon className="w-4 h-4 mt-0.5 shrink-0 text-emerald-400" />
              <div>
                <p className="text-sm font-bold">{t.title}</p>
                <p className="text-xs text-slate-300 mt-0.5">{t.message}</p>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/proster-offset-bandroll'],
};