import React, { useState, useRef, useMemo, useEffect } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Eye,
  Download,
  Trash2,
  Plus,
  RotateCcw,
  Columns,
  Search,
  X,
  CheckCircle2,
} from 'lucide-react';

// Configure PDF.js worker via Vite asset URL
pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

// Exact Sheet1 Columns (A to X = 24 columns) matching G-Sewing thread (2).xlsx
const SHEET1_COLUMNS = [
  { key: 'CompanyName', letter: 'A', label: 'CompanyName', width: 120, numFmt: 'General', type: 'text', groupAI: true },
  { key: 'CustomerName', letter: 'B', label: 'CustomerName', width: 130, numFmt: 'General', type: 'text', groupAI: true },
  { key: 'Production', letter: 'C', label: 'Production', width: 110, numFmt: 'General', type: 'text', groupAI: true },
  { key: 'BuyerName', letter: 'D', label: 'BuyerName', width: 110, numFmt: 'General', type: 'text', groupAI: true },
  { key: 'BrandName', letter: 'E', label: 'BrandName', width: 110, numFmt: 'General', type: 'text', groupAI: true },
  { key: 'ProductCategoryName', letter: 'F', label: 'ProductCategoryName', width: 155, numFmt: 'General', type: 'text', groupAI: true },
  { key: 'ProductSubCategoryName', letter: 'G', label: 'ProductSubCategoryName', width: 170, numFmt: 'General', type: 'text', groupAI: true },
  { key: 'CustomerReferenceNo', letter: 'H', label: 'CustomerReferenceNo', width: 155, numFmt: 'General', type: 'text', groupAI: true },
  { key: 'SampleName', letter: 'I', label: 'SampleName', width: 120, numFmt: 'General', type: 'text', groupAI: true },
  { key: 'SampleNo', letter: 'J', label: 'SampleNo', width: 115, numFmt: 'General', type: 'mono' },
  { key: 'KeyEntry1', letter: 'K', label: 'KeyEntry1', width: 145, numFmt: 'General', type: 'mono', redMarker: true },
  { key: 'KeyEntry2', letter: 'L', label: 'KeyEntry2', width: 155, numFmt: 'General', type: 'mono' },
  { key: 'KeyEntry3', letter: 'M', label: 'KeyEntry3', width: 125, numFmt: '@', type: 'mono', redMarker: true },
  { key: 'KeyEntry4', letter: 'N', label: 'KeyEntry4', width: 225, numFmt: 'General', type: 'mono' },
  { key: 'KeyEntry5', letter: 'O', label: 'KeyEntry5', width: 110, numFmt: 'General', type: 'text' },
  { key: 'KeyEntry6', letter: 'P', label: 'KeyEntry6', width: 110, numFmt: '@', type: 'text', redMarker: true },
  { key: 'KeyEntry7', letter: 'Q', label: 'KeyEntry7', width: 105, numFmt: 'General', type: 'text' },
  { key: 'KeyEntry8', letter: 'R', label: 'KeyEntry8', width: 105, numFmt: '0', type: 'text', redMarker: true },
  { key: 'KeyEntry9', letter: 'S', label: 'KeyEntry9', width: 230, numFmt: '@', type: 'text', redMarker: true },
  { key: 'BreakDownQTY', letter: 'T', label: 'BreakDownQTY', width: 125, numFmt: '0', type: 'number', redMarker: true },
  { key: 'Base', letter: 'U', label: 'Base', width: 80, numFmt: 'General', type: 'text' },
  { key: 'Price', letter: 'V', label: 'Price', width: 85, numFmt: 'General', type: 'number' },
  { key: 'PriceUnit', letter: 'W', label: 'Price', width: 85, numFmt: 'General', type: 'text' },
  { key: 'ColX', letter: 'X', label: '', width: 70, numFmt: 'General', type: 'text', redMarker: true },
];

// Buyer + Calculation Columns
const CALC_COLUMNS = [
  { key: 'SampleNo', letter: 'ERP-J', label: 'SampleNo', width: 105, type: 'mono' },
  { key: 'KeyEntry1', letter: 'Style#', label: 'Style # (KeyEntry1)', width: 140, type: 'mono' },
  { key: 'Color', letter: 'Color', label: 'Color (Default)', width: 120, type: 'text' },
  { key: 'BodyColor', letter: 'Body Col', label: 'Body Color', width: 145, type: 'text' },
  { key: 'KeyEntry2', letter: 'ERP-L', label: 'Active KeyEntry2 (Col L)', width: 145, type: 'mono' },
  { key: 'KeyEntry3', letter: 'PO#', label: 'PO Number (KeyEntry3)', width: 120, type: 'mono' },
  { key: 'KeyEntry4', letter: 'L/D#', label: 'Approved L/D (KeyEntry4)', width: 215, type: 'mono' },
  { key: 'ThreadDesc', letter: 'Desc', label: 'Thread Description', width: 140, type: 'text' },
  { key: 'KeyEntry9', letter: 'ERP-S', label: 'ERP Item (KeyEntry9)', width: 220, type: 'text' },
  { key: 'GmtQty', letter: 'GMT', label: 'Order Qty (GMT)', width: 120, type: 'number' },
  { key: 'Consumption', letter: 'Cons.', label: 'Cons. (Mtr/PC)', width: 115, type: 'number' },
  { key: 'WastagePct', letter: 'Wast %', label: 'Wastage %', width: 90, type: 'number' },
  { key: 'RequiredMeters', letter: 'Req Mtr', label: 'Required (Meter)', width: 130, type: 'number' },
  { key: 'QtyPerCone', letter: 'Mtr/Cone', label: 'Qty/Cone (Mtr)', width: 115, type: 'number' },
  { key: 'RawCones', letter: 'Raw Cone', label: 'Exact Cones', width: 110, type: 'number' },
  { key: 'BreakDownQTY', letter: 'ERP-T', label: 'BreakDownQTY (Round)', width: 145, type: 'number' },
  { key: 'Price', letter: 'ERP-V', label: 'Price ($)', width: 90, type: 'number' },
  { key: 'LineAmount', letter: 'Total $', label: 'Total Amount ($)', width: 115, type: 'readonly' },
];

// Exact Sheet2 Headers (A to U = 21 columns)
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

function createRowObject(overrides = {}, idx = 0, activeColorMode = 'color') {
  const gmtQty = Number(overrides.GmtQty) || 0;
  const consumption = Number(overrides.Consumption) || 0;
  const wastagePct = overrides.WastagePct !== undefined ? Number(overrides.WastagePct) : 0;
  const qtyPerCone = Number(overrides.QtyPerCone) || 4000;

  const reqMeters =
    overrides.RequiredMeters !== undefined
      ? Number(overrides.RequiredMeters)
      : Math.round(gmtQty * consumption * (1 + wastagePct / 100));

  const rawCones =
    overrides.RawCones !== undefined
      ? Number(overrides.RawCones)
      : qtyPerCone > 0
      ? Number((reqMeters / qtyPerCone).toFixed(4))
      : 0;

  // BreakDownQTY is ALWAYS rounded to nearest whole integer (no decimals)
  const breakDownQty =
    overrides.BreakDownQTY !== undefined
      ? Math.round(Number(overrides.BreakDownQTY) || 0)
      : Math.round(rawCones);

  const price = overrides.Price !== undefined ? Number(overrides.Price) : 0.42;
  const colorVal = String(overrides.Color ?? '').trim();
  const bodyColorVal = String(overrides.BodyColor ?? colorVal).trim();

  const activeKeyEntry2 =
    overrides.KeyEntry2 !== undefined && overrides.KeyEntry2 !== ''
      ? String(overrides.KeyEntry2).trim()
      : activeColorMode === 'bodyColor'
      ? bodyColorVal || colorVal
      : colorVal;

  return {
    id: `${Date.now()}-${Math.random()}-${idx}`,
    // Exact Sheet1 Columns A - X
    CompanyName: overrides.CompanyName ?? '',
    CustomerName: overrides.CustomerName ?? '',
    Production: overrides.Production ?? '',
    BuyerName: overrides.BuyerName ?? '',
    BrandName: overrides.BrandName ?? '',
    ProductCategoryName: overrides.ProductCategoryName ?? '',
    ProductSubCategoryName: overrides.ProductSubCategoryName ?? '',
    CustomerReferenceNo: overrides.CustomerReferenceNo ?? '',
    SampleName: overrides.SampleName ?? '',
    SampleNo: overrides.SampleNo ?? 'ST002225',
    KeyEntry1: overrides.KeyEntry1 ?? '',
    KeyEntry2: activeKeyEntry2,
    KeyEntry3: overrides.KeyEntry3 ?? '',
    KeyEntry4: overrides.KeyEntry4 ?? '',
    KeyEntry5: overrides.KeyEntry5 ?? '',
    KeyEntry6: overrides.KeyEntry6 ?? '',
    KeyEntry7: overrides.KeyEntry7 ?? '',
    KeyEntry8: overrides.KeyEntry8 ?? '',
    KeyEntry9: overrides.KeyEntry9 ?? `Sewing Thread 50/2 - ${qtyPerCone}Mtr`,
    BreakDownQTY: breakDownQty,
    Base: overrides.Base ?? 'cone',
    Price: price,
    PriceUnit: overrides.PriceUnit ?? '/cone',
    ColX: overrides.ColX ?? '',
    // Buyer Calculation & Color Metadata
    Color: colorVal,
    BodyColor: bodyColorVal,
    ThreadDesc: overrides.ThreadDesc ?? '50/2 Polyester',
    GmtQty: gmtQty,
    Consumption: consumption,
    WastagePct: wastagePct,
    RequiredMeters: reqMeters,
    QtyPerCone: qtyPerCone,
    RawCones: rawCones,
  };
}

function expandAllMergedCells(sheet, matrix) {
  if (!sheet || !sheet['!merges']) return matrix;
  sheet['!merges'].forEach((range) => {
    const topVal =
      matrix[range.s.r] && matrix[range.s.r][range.s.c] !== undefined
        ? matrix[range.s.r][range.s.c]
        : '';
    if (topVal === '' || topVal === null || topVal === undefined) return;
    // Skip full-width banner merges spanning >= 8 columns
    if (range.e.c - range.s.c >= 7) return;

    for (let r = range.s.r; r <= range.e.r; r++) {
      if (!matrix[r]) matrix[r] = [];
      for (let c = range.s.c; c <= range.e.c; c++) {
        if (matrix[r][c] === '' || matrix[r][c] === undefined || matrix[r][c] === null) {
          matrix[r][c] = topVal;
        }
      }
    }
  });
  return matrix;
}

export default function ProsterSewingAutomatorTool() {
  const [rows, setRows] = useState([]);
  const [currentView, setCurrentView] = useState('erp'); // 'erp' | 'calc' | 'sheet2'
  const [showColsAI, setShowColsAI] = useState(false);
  const [colorMode, setColorMode] = useState('color'); // 'color' | 'bodyColor'
  const [searchQuery, setSearchQuery] = useState('');
  const [fileName, setFileName] = useState('');
  const [buyerMeta, setBuyerMeta] = useState({ buyer: '', style: '', po: '' });
  const [colWidths, setColWidths] = useState({});
  const [isDragging, setIsDragging] = useState(false);
  const [previewOpen, setPreviewOpen] = useState(false);
  const [previewSheet, setPreviewSheet] = useState('sheet1');
  const [toastMsg, setToastMsg] = useState('');

  // Local draft states for bulk item card inputs so typing feels natural before committing
  const [bulkDrafts, setBulkDrafts] = useState({});

  const fileInputRef = useRef(null);
  const toastTimerRef = useRef(null);

  const showToast = (msg) => {
    setToastMsg(msg);
    if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
    toastTimerRef.current = setTimeout(() => setToastMsg(''), 3200);
  };

  useEffect(() => {
    return () => {
      if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
    };
  }, []);

  // Parse 2D matrix from Excel / CSV / PDF with strict header & PO extraction
  const parseMatrixToRows = (matrix, uploadedName) => {
    let headerRowIdx = -1;
    const colMap = {};

    for (let r = 0; r < matrix.length; r++) {
      const row = matrix[r] || [];
      const normalized = row.map((c) => String(c || '').toLowerCase().replace(/\s+/g, ' ').trim());
      const hasStyle = normalized.some(
        (c) => c === 'style#' || c === 'style' || c.startsWith('style ') || c === 'keyentry1'
      );

      if (hasStyle) {
        headerRowIdx = r;
        normalized.forEach((cell, idx) => {
          if (!cell) return;
          if (cell === 'sampleno') colMap.sampleNo = idx;
          else if (cell === 'style#' || cell === 'style' || cell.startsWith('style ') || cell === 'keyentry1') colMap.style = idx;
          else if (cell === 'keyentry2') colMap.key2 = idx;
          else if (cell === 'po' || cell === 'po#' || cell === 'po no' || cell === 'po number' || cell === 'keyentry3') colMap.po = idx;
          else if (
            cell.includes('approved l/d') ||
            cell.includes('approved d/s') ||
            cell.includes('l/d number') ||
            cell.includes('d/s number') ||
            cell === 'keyentry4'
          )
            colMap.ds = idx;
          else if (cell === 'body color' || cell === 'keyentry5') colMap.bodyColor = idx;
          else if (cell === 'color') colMap.color = idx;
          else if (
            cell.includes('sewing thread description') ||
            cell.includes('thread description') ||
            cell === 'description' ||
            cell === 'keyentry9'
          )
            colMap.desc = idx;
          else if (cell.includes('color wise order qty') || cell.includes('order qty') || cell === 'gmt') colMap.gmtQty = idx;
          else if (cell.includes('sewing thread consumption') || cell === 'consumption' || cell.startsWith('cons.'))
            colMap.cons = idx;
          else if (cell.includes('wastage')) colMap.wastage = idx;
          else if (cell.includes('required sewing thread (meter)') || (cell.includes('required') && cell.includes('meter')))
            colMap.reqMeters = idx;
          else if (cell.includes('qty per cone') || cell.includes('per cone')) colMap.qtyPerCone = idx;
          else if (cell.includes('required sewing thread (cone)') || (cell.includes('required') && cell.includes('cone')))
            colMap.reqCones = idx;
          else if (cell.includes('booking qty') || cell === 'breakdownqty') colMap.bookingCones = idx;
          else if (cell === 'price') colMap.price = idx;
        });
        break;
      }
    }

    // Scan all rows above headerRowIdx cell-by-cell for PO#, Style#, and Buyer
    let detectedStyle = '';
    let detectedPO = '';
    let detectedBuyer = '';
    const scanLimit = headerRowIdx > 0 ? headerRowIdx : Math.min(18, matrix.length);

    for (let r = 0; r < scanLimit; r++) {
      const row = matrix[r] || [];
      for (let c = 0; c < row.length; c++) {
        const cellText = String(row[c] ?? '').trim();
        if (!cellText) continue;

        // Ignore factory address cells containing Potka / Kapasia / Gazipur
        if (/potka|kapasia|gazipur|road/i.test(cellText)) continue;

        // Match strict PO pattern (e.g., PO8261221, PO8260901, PO-12345)
        const poMatch = cellText.match(/\bPO\s*[-#:]?\s*([A-Z0-9-]{4,})\b/i);
        if (poMatch && !detectedPO) {
          const rawPoToken = poMatch[0].replace(/^PO\s*[-#:]?\s*/i, 'PO').trim();
          if (!/^potka/i.test(rawPoToken)) {
            detectedPO = rawPoToken;
          }
        }

        // Match Style#
        const styleMatch =
          cellText.match(/Style\s*#?\s*[:\-]?\s*([A-Z0-9_-]{4,})/i) || cellText.match(/^#([A-Z0-9-]{4,})$/i);
        if (styleMatch && !detectedStyle) {
          detectedStyle = styleMatch[1].replace(/^#/, '').trim();
        }

        // Match Buyer
        const buyerMatch =
          cellText.match(/for\s+([A-Z0-9 &]+?)\s+Buyer/i) || cellText.match(/Buyer\s*[:\-]\s*([A-Za-z0-9 &]+)/i);
        if (buyerMatch && !detectedBuyer) {
          detectedBuyer = buyerMatch[1].trim();
        }
      }
    }

    // Extract data rows strictly between headerRowIdx + 1 and Total / Footer rows
    const extracted = [];
    let lastStyle = detectedStyle;
    let lastDesc = '';
    let lastColor = '';

    const parseNum = (v) => {
      if (v === null || v === undefined || v === '') return 0;
      const n = parseFloat(String(v).replace(/[^0-9.-]/g, ''));
      return isNaN(n) ? 0 : n;
    };

    if (headerRowIdx !== -1) {
      for (let r = headerRowIdx + 1; r < matrix.length; r++) {
        const row = matrix[r] || [];
        const nonEmptyCells = row.map((c) => String(c ?? '').trim()).filter(Boolean);
        if (nonEmptyCells.length === 0) continue;

        // Strict stop condition when hitting Total row or footer/signature rows
        const isTotalOrFooter = nonEmptyCells.some((cell) =>
          /^(total\s*[-=:]?|sub\s*total|grand\s*total|booking\s*order\s*date|delivery\s*place|delivery\s*date|plz\s*provide|thanks|prepared\s*by)/i.test(
            cell
          )
        );
        if (isTotalOrFooter) {
          break;
        }

        // Propagate merged/grouped Style#, Description, and primary Color
        const rawStyle = colMap.style !== undefined ? String(row[colMap.style] ?? '').trim() : '';
        if (rawStyle) lastStyle = rawStyle;
        const styleVal = lastStyle || detectedStyle;

        const rawDesc = colMap.desc !== undefined ? String(row[colMap.desc] ?? '').trim() : '';
        if (rawDesc) lastDesc = rawDesc;
        const descVal = lastDesc;

        const rawColor = colMap.color !== undefined ? String(row[colMap.color] ?? '').trim() : '';
        if (rawColor) lastColor = rawColor;
        const colorVal = lastColor;

        // Body Color is per-row (do NOT carry forward from previous row)
        const rawBodyColor = colMap.bodyColor !== undefined ? String(row[colMap.bodyColor] ?? '').trim() : '';
        const bodyColorVal = rawBodyColor || colorVal;

        const dsVal = colMap.ds !== undefined ? String(row[colMap.ds] ?? '').trim() : '';
        const poVal =
          colMap.po !== undefined && String(row[colMap.po] ?? '').trim()
            ? String(row[colMap.po]).trim()
            : detectedPO;
        const sampleNoVal =
          colMap.sampleNo !== undefined && String(row[colMap.sampleNo] ?? '').trim()
            ? String(row[colMap.sampleNo]).trim()
            : 'ST002225';

        const gmtQty = colMap.gmtQty !== undefined ? parseNum(row[colMap.gmtQty]) : 0;
        const cons = colMap.cons !== undefined ? parseNum(row[colMap.cons]) : 0;
        const wastagePct = colMap.wastage !== undefined ? parseNum(row[colMap.wastage]) : 0;
        const qtyPerCone =
          colMap.qtyPerCone !== undefined && parseNum(row[colMap.qtyPerCone]) > 0
            ? parseNum(row[colMap.qtyPerCone])
            : 4000;

        const reqMeters =
          colMap.reqMeters !== undefined && parseNum(row[colMap.reqMeters]) > 0
            ? parseNum(row[colMap.reqMeters])
            : Math.round(gmtQty * cons * (1 + wastagePct / 100));

        const rawCones =
          colMap.reqCones !== undefined && parseNum(row[colMap.reqCones]) > 0
            ? parseNum(row[colMap.reqCones])
            : qtyPerCone > 0
            ? Number((reqMeters / qtyPerCone).toFixed(4))
            : 0;

        const bookingConesRaw =
          colMap.bookingCones !== undefined && parseNum(row[colMap.bookingCones]) > 0
            ? parseNum(row[colMap.bookingCones])
            : rawCones;

        // Always round BreakDownQTY to whole integer
        const breakDownQtyRounded = Math.round(bookingConesRaw);

        const price =
          colMap.price !== undefined && parseNum(row[colMap.price]) > 0
            ? parseNum(row[colMap.price])
            : 0.42;

        // Skip blank/non-data rows with no L/D, no Color, and zero quantities
        if (!dsVal && !colorVal && gmtQty === 0 && breakDownQtyRounded === 0) {
          continue;
        }

        // Build ERP KeyEntry9 description (e.g., "Sewing Thread 50/2 - 4000Mtr")
        let erpItemDesc = descVal;
        if (descVal && !/sewing thread/i.test(descVal)) {
          const countMatch = descVal.match(/(\d+\/\d+)/);
          const threadCount = countMatch ? countMatch[1] : descVal;
          erpItemDesc = `Sewing Thread ${threadCount} - ${qtyPerCone}Mtr`;
        } else if (!descVal) {
          erpItemDesc = `Sewing Thread 50/2 - ${qtyPerCone}Mtr`;
        }

        if (!detectedStyle && styleVal) detectedStyle = styleVal;

        // KeyEntry2 defaults to primary Color, or BodyColor if radio toggle is selected
        const chosenKeyEntry2 =
          colMap.key2 !== undefined && String(row[colMap.key2] ?? '').trim()
            ? String(row[colMap.key2]).trim()
            : colorMode === 'bodyColor'
            ? bodyColorVal
            : colorVal;

        extracted.push(
          createRowObject(
            {
              SampleNo: sampleNoVal,
              KeyEntry1: styleVal || detectedStyle || '',
              KeyEntry2: chosenKeyEntry2,
              KeyEntry3: poVal || '',
              KeyEntry4: dsVal || '',
              KeyEntry9: erpItemDesc,
              BreakDownQTY: breakDownQtyRounded,
              Base: 'cone',
              Price: price,
              PriceUnit: '/cone',
              Color: colorVal,
              BodyColor: bodyColorVal,
              ThreadDesc: descVal || '50/2 Polyester',
              GmtQty: gmtQty,
              Consumption: cons,
              WastagePct: wastagePct,
              RequiredMeters: reqMeters,
              QtyPerCone: qtyPerCone,
              RawCones: rawCones,
            },
            extracted.length,
            colorMode
          )
        );
      }
    }

    if (extracted.length === 0) {
      showToast('No valid booking rows detected. Please verify the file layout.');
      return;
    }

    setRows(extracted);
    setFileName(uploadedName);
    setBuyerMeta({
      buyer: detectedBuyer || 'Buyer Extracted',
      style: detectedStyle || extracted[0]?.KeyEntry1 || '—',
      po: detectedPO || extracted[0]?.KeyEntry3 || '—',
    });
    setBulkDrafts({});
    showToast(`Imported ${extracted.length} booking row(s) from "${uploadedName}"`);
  };

  // Handle uploaded file (Excel, CSV, or PDF)
  const handleFileUpload = async (file) => {
    if (!file) return;
    const ext = file.name.split('.').pop().toLowerCase();

    try {
      if (ext === 'xlsx' || ext === 'xls' || ext === 'csv') {
        const data = await file.arrayBuffer();
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
        let matrix = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: '' });
        matrix = expandAllMergedCells(firstSheet, matrix);
        parseMatrixToRows(matrix, file.name);
      } else if (ext === 'pdf') {
        const arrayBuffer = await file.arrayBuffer();
        const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
        const matrix = [];
        for (let p = 1; p <= pdf.numPages; p++) {
          const page = await pdf.getPage(p);
          const textContent = await page.getTextContent();
          const linesMap = {};
          textContent.items.forEach((item) => {
            const y = Math.round(item.transform[5] / 5) * 5;
            if (!linesMap[y]) linesMap[y] = [];
            linesMap[y].push({ x: item.transform[4], str: item.str });
          });
          Object.keys(linesMap)
            .map(Number)
            .sort((a, b) => b - a)
            .forEach((y) => {
              const lineCells = linesMap[y]
                .sort((a, b) => a.x - b.x)
                .map((i) => i.str.trim())
                .filter(Boolean);
              if (lineCells.length) matrix.push(lineCells);
            });
        }
        parseMatrixToRows(matrix, file.name);
      } else {
        showToast('Unsupported file format. Please upload .xlsx, .xls, .csv, or .pdf');
      }
    } catch (err) {
      console.error(err);
      showToast('Error reading file. Please verify the file is valid.');
    }
  };

  const resetToEmpty = () => {
    setRows([]);
    setFileName('');
    setSearchQuery('');
    setBulkDrafts({});
    if (fileInputRef.current) fileInputRef.current.value = '';
    showToast('Workspace cleared. Ready for new buyer file.');
  };

  // Switch Color Mode (Default Color vs Body Color) -> updates KeyEntry2 (Col L)
  const handleColorModeChange = (mode) => {
    setColorMode(mode);
    setRows((prev) =>
      prev.map((r) => ({
        ...r,
        KeyEntry2: mode === 'bodyColor' ? r.BodyColor || r.Color || '' : r.Color || '',
      }))
    );
    showToast(
      mode === 'bodyColor'
        ? 'KeyEntry2 (Col L) switched to Body Color'
        : 'KeyEntry2 (Col L) switched to Default Color'
    );
  };

  // Handle Inline Edits & Dependent Recalculations (always keeping BreakDownQTY rounded)
  const handleCellEdit = (rowId, key, rawVal, isNum) => {
    setRows((prev) =>
      prev.map((row) => {
        if (row.id !== rowId) return row;
        const updated = { ...row };

        if (isNum) {
          const parsed = parseFloat(String(rawVal).replace(/[^0-9.-]/g, ''));
          updated[key] = isNaN(parsed) ? 0 : parsed;
        } else {
          updated[key] = rawVal;
        }

        if (key === 'Color' && colorMode === 'color') {
          updated.KeyEntry2 = updated.Color;
        } else if (key === 'BodyColor' && colorMode === 'bodyColor') {
          updated.KeyEntry2 = updated.BodyColor;
        }

        if (key === 'GmtQty' || key === 'Consumption' || key === 'WastagePct' || key === 'QtyPerCone') {
          const wastMultiplier = 1 + (Number(updated.WastagePct) || 0) / 100;
          updated.RequiredMeters = Math.round(
            (Number(updated.GmtQty) || 0) * (Number(updated.Consumption) || 0) * wastMultiplier
          );
          updated.RawCones =
            (Number(updated.QtyPerCone) || 0) > 0
              ? Number((updated.RequiredMeters / Number(updated.QtyPerCone)).toFixed(4))
              : 0;
          updated.BreakDownQTY = Math.round(updated.RawCones);
        } else if (key === 'RequiredMeters') {
          updated.RawCones =
            (Number(updated.QtyPerCone) || 0) > 0
              ? Number((updated.RequiredMeters / Number(updated.QtyPerCone)).toFixed(4))
              : 0;
          updated.BreakDownQTY = Math.round(updated.RawCones);
        } else if (key === 'BreakDownQTY') {
          updated.BreakDownQTY = Math.round(Number(updated.BreakDownQTY) || 0);
        }

        return updated;
      })
    );
  };

  // Bulk update SampleNo for all rows matching unique item name
  const handleBulkSampleUpdate = (itemName, newSampleRaw) => {
    const newSample = String(newSampleRaw ?? '').trim();
    setRows((prev) =>
      prev.map((r) =>
        (r.KeyEntry9 || 'Unspecified Thread').trim() === itemName
          ? { ...r, SampleNo: newSample }
          : r
      )
    );
    showToast(`Updated Sample No to "${newSample}" for ${itemName}`);
  };

  // Bulk update Price for all rows matching unique item name
  const handleBulkPriceUpdate = (itemName, newPriceRaw) => {
    const parsed = parseFloat(newPriceRaw);
    const newPrice = isNaN(parsed) ? 0 : parsed;
    setRows((prev) =>
      prev.map((r) =>
        (r.KeyEntry9 || 'Unspecified Thread').trim() === itemName
          ? { ...r, Price: newPrice }
          : r
      )
    );
    showToast(`Updated Price to $${newPrice.toFixed(2)} for ${itemName}`);
  };

  // Add new blank editable row
  const handleAddRow = () => {
    const last = rows[rows.length - 1] || {};
    const newRow = createRowObject(
      {
        SampleNo: last.SampleNo || 'ST002225',
        KeyEntry1: last.KeyEntry1 || buyerMeta.style || '',
        KeyEntry3: last.KeyEntry3 || buyerMeta.po || '',
        KeyEntry4: last.KeyEntry4 || '',
        KeyEntry9: last.KeyEntry9 || 'Sewing Thread 50/2 - 4000Mtr',
        BreakDownQTY: 0,
        Base: 'cone',
        Price: last.Price ?? 0.42,
        PriceUnit: '/cone',
        Color: last.Color || '',
        BodyColor: last.BodyColor || '',
      },
      rows.length,
      colorMode
    );
    setRows((prev) => [...prev, newRow]);
    showToast('Added new blank editable row');
  };

  // Delete row
  const handleDeleteRow = (rowId) => {
    setRows((prev) => prev.filter((item) => item.id !== rowId));
    showToast('Row removed');
  };

  // Export Exact User Format Excel (G-Sewing thread (2).xlsx structure)
  const exportExactFormatExcel = async () => {
    if (rows.length === 0) {
      showToast('No data to export');
      return;
    }

    const workbook = new ExcelJS.Workbook();

    // ============================
    // SHEET 1: Exact 24 Columns (A-X)
    // ============================
    const ws1 = workbook.addWorksheet('Sheet1');

    // Row 1: Exact Headers A1:W1 (X1 blank)
    const row1Values = SHEET1_COLUMNS.map((c) => (c.label === '' ? null : c.label));
    const r1 = ws1.addRow(row1Values);
    r1.eachCell((cell, colNumber) => {
      const colDef = SHEET1_COLUMNS[colNumber - 1];
      if (colDef && colDef.numFmt) cell.numFmt = colDef.numFmt;
    });

    // Row 2: Blank Row with Exact Red Fill Markers on K2, M2, P2, R2, S2, T2, X2
    const r2 = ws1.addRow(new Array(24).fill(null));
    SHEET1_COLUMNS.forEach((colDef, idx) => {
      const cell = r2.getCell(idx + 1);
      if (colDef.numFmt) cell.numFmt = colDef.numFmt;
      if (colDef.redMarker) {
        cell.fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFF0000' },
        };
      }
    });

    // Row 3+: Exact Data Rows
    rows.forEach((item) => {
      const rowValues = SHEET1_COLUMNS.map((colDef) => {
        const val = item[colDef.key];
        if (val === '' || val === undefined || val === null) return null;
        if (colDef.key === 'BreakDownQTY') return Math.round(Number(val) || 0);
        if (colDef.key === 'Price') return Number(val) || 0;
        if (colDef.numFmt === '@') return String(val);
        return val;
      });

      const addedRow = ws1.addRow(rowValues);
      SHEET1_COLUMNS.forEach((colDef, idx) => {
        const cell = addedRow.getCell(idx + 1);
        if (colDef.numFmt) cell.numFmt = colDef.numFmt;
      });
    });

    SHEET1_COLUMNS.forEach((colDef, idx) => {
      ws1.getColumn(idx + 1).width = Math.max(12, Math.round(colDef.width / 7));
    });

    // ============================
    // SHEET 2: Exact 21 Headers (A-U)
    // ============================
    const ws2 = workbook.addWorksheet('Sheet2');
    ws2.addRow(SHEET2_HEADERS);
    SHEET2_HEADERS.forEach((h, idx) => {
      ws2.getColumn(idx + 1).width = Math.max(14, h.length + 4);
    });

    const buffer = await workbook.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    const styleTag = (buyerMeta.style || 'Booking').replace(/[^a-zA-Z0-9_-]/g, '_');
    a.href = url;
    a.download = `G-Sewing_thread_${styleTag}.xlsx`;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);

    showToast(`Exported G-Sewing_thread_${styleTag}.xlsx successfully!`);
  };

  // Column Resizer Handler
  const startColumnResize = (e, colId, currentWidth) => {
    e.stopPropagation();
    const startX = e.pageX;
    const startWidth = currentWidth;

    const onMouseMove = (moveEvent) => {
      const newWidth = Math.max(55, startWidth + (moveEvent.pageX - startX));
      setColWidths((prev) => ({ ...prev, [colId]: newWidth }));
    };

    const onMouseUp = () => {
      document.removeEventListener('mousemove', onMouseMove);
      document.removeEventListener('mouseup', onMouseUp);
    };

    document.addEventListener('mousemove', onMouseMove);
    document.addEventListener('mouseup', onMouseUp);
  };

  // Summary & Grand Totals Calculation
  const { grandTotals, uniqueItemGroups } = useMemo(() => {
    let grandGmt = 0;
    let grandMeters = 0;
    let grandCones = 0;
    let grandValue = 0;
    const groupsMap = new Map();

    rows.forEach((r) => {
      const gmt = Number(r.GmtQty) || 0;
      const mtr = Number(r.RequiredMeters) || 0;
      const cones = Math.round(Number(r.BreakDownQTY) || 0);
      const price = Number(r.Price) || 0;
      const amt = cones * price;

      grandGmt += gmt;
      grandMeters += mtr;
      grandCones += cones;
      grandValue += amt;

      const itemKey = (r.KeyEntry9 || 'Unspecified Thread').trim();
      if (!groupsMap.has(itemKey)) {
        groupsMap.set(itemKey, {
          itemName: itemKey,
          rowCount: 0,
          totalGmt: 0,
          totalMeters: 0,
          totalCones: 0,
          totalValue: 0,
          sampleNo: r.SampleNo || 'ST002225',
          price: price,
        });
      }
      const grp = groupsMap.get(itemKey);
      grp.rowCount += 1;
      grp.totalGmt += gmt;
      grp.totalMeters += mtr;
      grp.totalCones += cones;
      grp.totalValue += amt;
    });

    return {
      grandTotals: {
        rows: rows.length,
        gmt: grandGmt,
        meters: grandMeters,
        cones: grandCones,
        value: grandValue,
      },
      uniqueItemGroups: Array.from(groupsMap.values()),
    };
  }, [rows]);

  // Filtered Rows
  const filteredRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    if (!q) return rows;
    return rows.filter((r) =>
      Object.values(r).some((v) => String(v ?? '').toLowerCase().includes(q))
    );
  }, [rows, searchQuery]);

  // Active Columns for ERP / Calc View
  const activeColumns = useMemo(() => {
    if (currentView === 'calc') return CALC_COLUMNS;
    if (showColsAI) return SHEET1_COLUMNS;
    return SHEET1_COLUMNS.filter((c) => !c.groupAI);
  }, [currentView, showColsAI]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased pb-14">
      <div className="max-w-[1680px] mx-auto px-4 sm:px-6 pt-5 space-y-5">
        {/* AutoWeb Pro Hero Header Card */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/proster"
                className="inline-flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wider text-indigo-300 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Proster Workspace
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-indigo-600/30 border border-indigo-400/30 flex items-center justify-center font-mono font-bold text-indigo-200">
                  TF
                </div>
                <div>
                  <h1 className="text-xl sm:text-2xl font-bold tracking-tight">
                    ThreadFlow ERP — Sewing Thread Booking Automation
                  </h1>
                  <p className="text-xs sm:text-sm text-slate-300">
                    Buyer Excel, CSV &amp; PDF booking parser with exact 2-sheet ERP export &amp; Row 2 red marker formatting
                  </p>
                </div>
              </div>
            </div>

            {rows.length > 0 && (
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => fileInputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-white/10 hover:bg-white/20 text-white border border-white/15 transition-colors cursor-pointer"
                >
                  <Upload className="w-3.5 h-3.5" />
                  Upload Another
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setPreviewSheet('sheet1');
                    setPreviewOpen(true);
                  }}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white border border-white/15 transition-colors cursor-pointer"
                >
                  <Eye className="w-3.5 h-3.5" />
                  Preview Excel
                </button>
                <button
                  type="button"
                  onClick={exportExactFormatExcel}
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-sm transition-colors cursor-pointer"
                >
                  <Download className="w-3.5 h-3.5" />
                  Export Excel (.xlsx)
                </button>
              </div>
            )}
          </div>
        </div>

        {/* Hidden File Input */}
        <input
          ref={fileInputRef}
          type="file"
          accept=".xlsx,.xls,.csv,.pdf"
          className="hidden"
          onChange={(e) => {
            if (e.target.files && e.target.files[0]) {
              handleFileUpload(e.target.files[0]);
            }
          }}
        />

        {/* INITIAL EMPTY STATE */}
        {rows.length === 0 ? (
          <div className="bg-white rounded-2xl border border-slate-200/90 p-8 sm:p-12 shadow-xs max-w-3xl mx-auto my-8">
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
                if (e.dataTransfer.files && e.dataTransfer.files[0]) {
                  handleFileUpload(e.dataTransfer.files[0]);
                }
              }}
              className={`border-2 border-dashed rounded-2xl p-10 text-center cursor-pointer transition-all ${
                isDragging
                  ? 'border-indigo-600 bg-indigo-50/70 scale-[1.005]'
                  : 'border-slate-300 bg-slate-50/70 hover:border-indigo-400 hover:bg-slate-50'
              }`}
            >
              <div className="w-14 h-14 mx-auto mb-4 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center">
                <Upload className="w-7 h-7" />
              </div>
              <h2 className="text-lg font-bold text-slate-900 mb-1.5">
                Submit Buyer Sewing Thread Booking File
              </h2>
              <p className="text-sm text-slate-600 max-w-md mx-auto mb-6">
                Drag and drop your buyer booking file here, or click to browse. No data is displayed until a buyer file is submitted.
              </p>
              <button
                type="button"
                onClick={(e) => {
                  e.stopPropagation();
                  fileInputRef.current?.click();
                }}
                className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-semibold bg-indigo-600 hover:bg-indigo-700 text-white shadow-xs transition-colors cursor-pointer"
              >
                <Plus className="w-4 h-4" />
                Select Buyer File
              </button>
              <div className="flex justify-center flex-wrap gap-2 mt-6">
                {['.XLSX', '.XLS', '.CSV', '.PDF'].map((ext) => (
                  <span
                    key={ext}
                    className="font-mono text-xs font-semibold px-2.5 py-1 rounded-md bg-slate-200/80 text-slate-700"
                  >
                    {ext}
                  </span>
                ))}
              </div>
            </div>
          </div>
        ) : (
          /* ACTIVE WORKSPACE */
          <div className="space-y-5">
            {/* Top File Meta & Color Swap Bar */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-4 sm:p-5 shadow-xs flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center flex-wrap gap-2.5">
                <span className="w-2.5 h-2.5 rounded-full bg-emerald-500 ring-4 ring-emerald-500/15" />
                <span className="font-semibold text-sm text-slate-900 flex items-center gap-1.5">
                  <FileSpreadsheet className="w-4 h-4 text-indigo-600" />
                  {fileName}
                </span>
                <span className="text-xs text-slate-600 bg-slate-50 border border-slate-200 px-2.5 py-1 rounded-lg">
                  Buyer: <strong className="text-slate-900">{buyerMeta.buyer || '—'}</strong>
                </span>
                <span className="text-xs text-slate-600 bg-slate-50 border border-slate-200 px-2.5 py-1 rounded-lg font-mono">
                  Style: <strong className="text-slate-900">{buyerMeta.style || '—'}</strong>
                </span>
                <span className="text-xs text-slate-600 bg-slate-50 border border-slate-200 px-2.5 py-1 rounded-lg font-mono">
                  PO: <strong className="text-slate-900">{buyerMeta.po || '—'}</strong>
                </span>

                {/* Radio Button Toggle: Default Color vs Body Color */}
                <div
                  className="inline-flex items-center gap-3 bg-indigo-50/80 border border-indigo-200 px-3 py-1.5 rounded-xl text-xs text-indigo-950"
                  title="Choose whether KeyEntry2 (Col L) uses main Color or Body Color"
                >
                  <span className="font-bold uppercase tracking-wider text-[11px] text-indigo-700">
                    KeyEntry2 (Col L):
                  </span>
                  <label className="inline-flex items-center gap-1.5 font-semibold cursor-pointer select-none">
                    <input
                      type="radio"
                      name="colorSourceRadio"
                      value="color"
                      checked={colorMode === 'color'}
                      onChange={() => handleColorModeChange('color')}
                      className="accent-indigo-600 cursor-pointer"
                    />
                    Color (Default)
                  </label>
                  <label className="inline-flex items-center gap-1.5 font-semibold cursor-pointer select-none">
                    <input
                      type="radio"
                      name="colorSourceRadio"
                      value="bodyColor"
                      checked={colorMode === 'bodyColor'}
                      onChange={() => handleColorModeChange('bodyColor')}
                      className="accent-indigo-600 cursor-pointer"
                    />
                    Body Color
                  </label>
                </div>
              </div>

              <div className="flex items-center gap-2 flex-wrap">
                <button
                  type="button"
                  onClick={resetToEmpty}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-rose-50 hover:bg-rose-100 text-rose-600 border border-rose-200 transition-colors cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  Clear Data
                </button>
              </div>
            </div>

            {/* Side-by-Side Unique Item Summary Cards */}
            <div className="space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <h2 className="text-xs font-bold uppercase tracking-wider text-slate-600">
                  Summary by Unique Item (Bulk Edit Sample No &amp; Price)
                </h2>
                <div className="flex flex-wrap gap-2 text-xs font-mono">
                  <span className="bg-white border border-slate-200 px-2.5 py-1 rounded-lg text-slate-600">
                    Total Rows: <strong className="text-slate-900">{grandTotals.rows.toLocaleString()}</strong>
                  </span>
                  <span className="bg-white border border-slate-200 px-2.5 py-1 rounded-lg text-slate-600">
                    Total GMT: <strong className="text-slate-900">{grandTotals.gmt.toLocaleString()}</strong>
                  </span>
                  <span className="bg-white border border-slate-200 px-2.5 py-1 rounded-lg text-slate-600">
                    Total Meters: <strong className="text-slate-900">{grandTotals.meters.toLocaleString()} m</strong>
                  </span>
                  <span className="bg-white border border-slate-200 px-2.5 py-1 rounded-lg text-slate-600">
                    Total BreakDownQTY: <strong className="text-emerald-700">{grandTotals.cones.toLocaleString()}</strong> Cones
                  </span>
                  <span className="bg-white border border-slate-200 px-2.5 py-1 rounded-lg text-slate-600">
                    Grand Total:{' '}
                    <strong className="text-slate-900">
                      ${grandTotals.value.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                    </strong>
                  </span>
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
                {uniqueItemGroups.map((grp) => {
                  const sampleDraftKey = `${grp.itemName}__sample`;
                  const priceDraftKey = `${grp.itemName}__price`;
                  const displayedSample =
                    bulkDrafts[sampleDraftKey] !== undefined ? bulkDrafts[sampleDraftKey] : grp.sampleNo;
                  const displayedPrice =
                    bulkDrafts[priceDraftKey] !== undefined ? bulkDrafts[priceDraftKey] : grp.price;

                  return (
                    <div
                      key={grp.itemName}
                      className="bg-white rounded-2xl border border-slate-200/90 border-t-4 border-t-indigo-600 p-5 shadow-xs flex flex-col justify-between gap-3.5"
                    >
                      <div className="flex items-start justify-between gap-2">
                        <div className="text-sm font-bold text-slate-900 leading-snug">
                          {grp.itemName}
                        </div>
                        <span className="font-mono text-[11px] font-semibold bg-indigo-50 text-indigo-700 px-2.5 py-0.5 rounded-md whitespace-nowrap">
                          {grp.rowCount} Row{grp.rowCount > 1 ? 's' : ''}
                        </span>
                      </div>

                      <div className="grid grid-cols-2 gap-2.5 bg-slate-50 border border-slate-200/80 rounded-xl p-3">
                        <div>
                          <div className="text-[10px] font-semibold uppercase text-slate-500">Order Qty (GMT)</div>
                          <div className="font-mono text-sm font-bold text-slate-900">
                            {grp.totalGmt.toLocaleString()}
                          </div>
                        </div>
                        <div>
                          <div className="text-[10px] font-semibold uppercase text-slate-500">Required Meters</div>
                          <div className="font-mono text-sm font-bold text-slate-900">
                            {grp.totalMeters.toLocaleString()}
                          </div>
                        </div>
                        <div>
                          <div className="text-[10px] font-semibold uppercase text-slate-500">BreakDownQTY (Cones)</div>
                          <div className="font-mono text-sm font-bold text-emerald-600">
                            {grp.totalCones.toLocaleString()}
                          </div>
                        </div>
                        <div>
                          <div className="text-[10px] font-semibold uppercase text-slate-500">Item Total ($)</div>
                          <div className="font-mono text-sm font-bold text-slate-900">
                            ${grp.totalValue.toFixed(2)}
                          </div>
                        </div>
                      </div>

                      <div className="grid grid-cols-2 gap-2.5 pt-2.5 border-t border-dashed border-slate-200">
                        <div className="flex flex-col gap-1">
                          <label className="text-[11px] font-semibold text-slate-600">
                            Sample No (All Matching)
                          </label>
                          <input
                            type="text"
                            value={displayedSample}
                            onChange={(e) =>
                              setBulkDrafts((prev) => ({ ...prev, [sampleDraftKey]: e.target.value }))
                            }
                            onBlur={(e) => {
                              handleBulkSampleUpdate(grp.itemName, e.target.value);
                              setBulkDrafts((prev) => {
                                const copy = { ...prev };
                                delete copy[sampleDraftKey];
                                return copy;
                              });
                            }}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') e.currentTarget.blur();
                            }}
                            className="w-full px-2.5 py-1.5 text-xs font-mono font-semibold rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </div>
                        <div className="flex flex-col gap-1">
                          <label className="text-[11px] font-semibold text-slate-600">
                            Price $ (All Matching)
                          </label>
                          <input
                            type="number"
                            step="0.01"
                            value={displayedPrice}
                            onChange={(e) =>
                              setBulkDrafts((prev) => ({ ...prev, [priceDraftKey]: e.target.value }))
                            }
                            onBlur={(e) => {
                              handleBulkPriceUpdate(grp.itemName, e.target.value);
                              setBulkDrafts((prev) => {
                                const copy = { ...prev };
                                delete copy[priceDraftKey];
                                return copy;
                              });
                            }}
                            onKeyDown={(e) => {
                              if (e.key === 'Enter') e.currentTarget.blur();
                            }}
                            className="w-full px-2.5 py-1.5 text-xs font-mono font-semibold rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Main Editable & Resizable Data Table Card */}
            <div className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
              {/* Toolbar */}
              <div className="p-4 border-b border-slate-200 bg-slate-50/70 flex flex-wrap items-center justify-between gap-3">
                <div className="inline-flex bg-slate-200/80 p-1 rounded-xl gap-1">
                  <button
                    type="button"
                    onClick={() => setCurrentView('erp')}
                    className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-all cursor-pointer ${
                      currentView === 'erp'
                        ? 'bg-white text-indigo-700 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {showColsAI ? 'Exact ERP Sheet1 (A–X)' : 'Exact ERP Sheet1 (J–X)'}
                  </button>
                  <button
                    type="button"
                    onClick={() => setCurrentView('calc')}
                    className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-all cursor-pointer ${
                      currentView === 'calc'
                        ? 'bg-white text-indigo-700 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Buyer + Calculation View
                  </button>
                  <button
                    type="button"
                    onClick={() => setCurrentView('sheet2')}
                    className={`px-3 py-1.5 text-xs font-semibold rounded-lg transition-all cursor-pointer ${
                      currentView === 'sheet2'
                        ? 'bg-white text-indigo-700 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Sheet2 Schema (A–U)
                  </button>
                </div>

                <div className="flex items-center flex-wrap gap-2">
                  {currentView === 'erp' && (
                    <button
                      type="button"
                      onClick={() => setShowColsAI((prev) => !prev)}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 transition-colors cursor-pointer"
                    >
                      <Columns className="w-3.5 h-3.5 text-indigo-600" />
                      {showColsAI ? 'Hide Cols A–I' : 'Show Cols A–I'}
                    </button>
                  )}

                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Filter style, color, PO, L/D..."
                      className="pl-8 pr-3 py-1.5 text-xs rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 w-52"
                    />
                  </div>

                  {currentView !== 'sheet2' && (
                    <button
                      type="button"
                      onClick={handleAddRow}
                      className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white transition-colors cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      Add Row
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={() => {
                      setColWidths({});
                      showToast('Column widths reset to default');
                    }}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-semibold bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 transition-colors cursor-pointer"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    Reset Widths
                  </button>
                </div>
              </div>

              {/* Hint Bar */}
              <div className="px-4 py-2 bg-indigo-50/70 border-b border-indigo-100 text-xs text-indigo-900 flex flex-wrap items-center justify-between gap-2">
                <span>
                  <strong>Interactive Grid:</strong> Click any cell to edit inline. Drag any column header&apos;s right border to resize width.
                </span>
                <span>BreakDownQTY (Col T) is rounded to nearest integer. Columns A–I are hidden by default.</span>
              </div>

              {/* Spreadsheet Table */}
              <div className="w-full overflow-x-auto max-h-[60vh] relative">
                {currentView === 'sheet2' ? (
                  <table className="border-separate border-spacing-0 table-fixed w-max min-w-full text-xs">
                    <thead>
                      <tr>
                        <th className="sticky top-0 z-20 bg-slate-50/90 text-slate-800 font-semibold text-left px-2.5 py-2 border-b-2 border-slate-300 border-r border-slate-200 w-[54px]">
                          <span className="block text-[10px] font-mono text-slate-500 font-medium">Row</span>#
                        </th>
                        {SHEET2_HEADERS.map((h, idx) => {
                          const letter = String.fromCharCode(65 + idx);
                          const colId = `sheet2_${h}`;
                          const w = colWidths[colId] || 145;
                          return (
                            <th
                              key={h}
                              style={{ width: `${w}px`, minWidth: `${w}px` }}
                              className="sticky top-0 z-20 bg-slate-50/90 text-slate-800 font-semibold text-left px-2.5 py-2 border-b-2 border-slate-300 border-r border-slate-200 relative select-none whitespace-nowrap"
                            >
                              <span className="block text-[10px] font-mono text-slate-500 font-medium">
                                {letter}
                              </span>
                              {h}
                              <div
                                onMouseDown={(e) => startColumnResize(e, colId, w)}
                                className="absolute top-0 right-0 w-1.5 h-full cursor-col-resize hover:bg-indigo-500"
                              />
                            </th>
                          );
                        })}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {[2, 3, 4, 5, 6].map((rNum) => (
                        <tr key={rNum}>
                          <td className="text-center font-mono text-[11px] text-slate-500 bg-slate-50 border-b border-r border-slate-200 py-1.5">
                            {rNum}
                          </td>
                          {SHEET2_HEADERS.map((h) => (
                            <td
                              key={h}
                              className="border-b border-r border-slate-200 bg-white text-center font-mono text-slate-400 py-1.5"
                            >
                              —
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                ) : (
                  <table className="border-separate border-spacing-0 table-fixed w-max min-w-full text-xs">
                    <thead>
                      <tr>
                        <th className="sticky top-0 z-20 bg-slate-50/90 text-slate-800 font-semibold text-left px-2.5 py-2 border-b-2 border-slate-300 border-r border-slate-200 w-[54px]">
                          <span className="block text-[10px] font-mono text-slate-500 font-medium">Row</span>#
                        </th>
                        {activeColumns.map((col) => {
                          const colId = `${currentView}_${col.key}_${col.letter}`;
                          const w = colWidths[colId] || col.width;
                          return (
                            <th
                              key={colId}
                              style={{ width: `${w}px`, minWidth: `${w}px` }}
                              className="sticky top-0 z-20 bg-slate-50/90 text-slate-800 font-semibold text-left px-2.5 py-2 border-b-2 border-slate-300 border-r border-slate-200 relative select-none whitespace-nowrap overflow-hidden text-ellipsis"
                            >
                              <span className="block text-[10px] font-mono text-slate-500 font-medium">
                                {col.letter}
                                {col.numFmt && col.numFmt !== 'General' && (
                                  <span className="inline-block text-[9.5px] font-mono bg-slate-200 text-slate-700 px-1 rounded ml-1">
                                    {col.numFmt}
                                  </span>
                                )}
                              </span>
                              {col.label || '\u00A0'}
                              <div
                                onMouseDown={(e) => startColumnResize(e, colId, w)}
                                className="absolute top-0 right-0 w-1.5 h-full cursor-col-resize hover:bg-indigo-500"
                              />
                            </th>
                          );
                        })}
                        <th className="sticky top-0 z-20 bg-slate-50/90 text-slate-800 font-semibold text-center px-1.5 py-2 border-b-2 border-slate-300 border-r border-slate-200 w-[46px]">
                          <span className="block text-[10px] font-mono text-slate-500 font-medium">Act</span>
                          &times;
                        </th>
                      </tr>
                    </thead>

                    <tbody className="divide-y divide-slate-100">
                      {/* Row 2 Red Marker Indicator Row in Exact ERP View */}
                      {currentView === 'erp' && (
                        <tr className="h-[22px] text-[10px] font-mono text-center">
                          <td className="bg-slate-50 text-slate-400 border-b border-r border-slate-200">2</td>
                          {activeColumns.map((col) => (
                            <td
                              key={`marker-${col.letter}`}
                              className={`border-b border-r border-slate-200 ${
                                col.redMarker
                                  ? 'bg-[#ff0000] text-white font-semibold'
                                  : 'bg-slate-50/60 text-slate-400'
                              }`}
                            >
                              {col.redMarker ? `${col.letter}2` : ''}
                            </td>
                          ))}
                          <td className="bg-slate-50 border-b border-r border-slate-200" />
                        </tr>
                      )}

                      {/* Editable Data Rows (Row 3+ in Excel) */}
                      {filteredRows.map((row, visibleIdx) => (
                        <tr key={row.id} className="hover:bg-slate-50/80">
                          <td className="text-center font-mono text-[11px] text-slate-500 bg-slate-50 border-b border-r border-slate-200 select-none">
                            {currentView === 'erp' ? visibleIdx + 3 : visibleIdx + 1}
                          </td>

                          {activeColumns.map((col) => {
                            const isHighlight = col.key === 'BreakDownQTY';
                            if (col.type === 'readonly') {
                              const lineAmt =
                                Math.round(Number(row.BreakDownQTY) || 0) * (Number(row.Price) || 0);
                              return (
                                <td
                                  key={`${row.id}-${col.key}`}
                                  className="border-b border-r border-slate-200 bg-slate-50/70"
                                >
                                  <div className="px-2.5 h-[34px] flex items-center justify-end font-mono text-xs text-slate-700">
                                    ${lineAmt.toFixed(2)}
                                  </div>
                                </td>
                              );
                            }

                            return (
                              <td
                                key={`${row.id}-${col.key}`}
                                className="border-b border-r border-slate-200 bg-white p-0"
                              >
                                <input
                                  type="text"
                                  defaultValue={row[col.key] ?? ''}
                                  key={`${row.id}-${col.key}-${row[col.key]}`}
                                  onBlur={(e) =>
                                    handleCellEdit(
                                      row.id,
                                      col.key,
                                      e.target.value,
                                      col.type === 'number'
                                    )
                                  }
                                  onKeyDown={(e) => {
                                    if (e.key === 'Enter') e.currentTarget.blur();
                                  }}
                                  className={`w-full h-[34px] px-2.5 text-xs outline-none transition-colors focus:bg-indigo-50/70 focus:ring-2 focus:ring-inset focus:ring-indigo-600 ${
                                    col.type === 'mono' ? 'font-mono' : ''
                                  } ${
                                    col.type === 'number' ? 'text-right font-mono' : ''
                                  } ${
                                    isHighlight
                                      ? 'bg-emerald-50/80 font-bold text-emerald-800'
                                      : 'bg-transparent text-slate-900'
                                  }`}
                                />
                              </td>
                            );
                          })}

                          <td className="border-b border-r border-slate-200 bg-white p-0 text-center">
                            <button
                              type="button"
                              title="Delete row"
                              onClick={() => handleDeleteRow(row.id)}
                              className="w-full h-[34px] flex items-center justify-center text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors cursor-pointer text-sm"
                            >
                              &times;
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>

                    {/* Sticky Footer Totals Row */}
                    <tfoot>
                      <tr>
                        <td className="sticky bottom-0 z-15 bg-slate-100 font-bold text-center px-2 py-2 border-t-2 border-slate-300 border-r border-slate-200 font-mono text-xs text-slate-900">
                          SUM
                        </td>
                        {activeColumns.map((col) => {
                          const isRight = col.type === 'number' || col.type === 'readonly';
                          let content = '';

                          if (col.key === 'BreakDownQTY') {
                            const sum = filteredRows.reduce(
                              (acc, r) => acc + Math.round(Number(r.BreakDownQTY) || 0),
                              0
                            );
                            content = sum.toLocaleString();
                          } else if (col.key === 'GmtQty') {
                            const sum = filteredRows.reduce((acc, r) => acc + (Number(r.GmtQty) || 0), 0);
                            content = sum.toLocaleString();
                          } else if (col.key === 'RequiredMeters') {
                            const sum = filteredRows.reduce(
                              (acc, r) => acc + (Number(r.RequiredMeters) || 0),
                              0
                            );
                            content = sum.toLocaleString();
                          } else if (col.key === 'RawCones') {
                            const sum = filteredRows.reduce((acc, r) => acc + (Number(r.RawCones) || 0), 0);
                            content = Number(sum.toFixed(3)).toString();
                          } else if (col.key === 'LineAmount') {
                            const sum = filteredRows.reduce(
                              (acc, r) =>
                                acc + Math.round(Number(r.BreakDownQTY) || 0) * (Number(r.Price) || 0),
                              0
                            );
                            content = `$${sum.toFixed(2)}`;
                          } else if (col.key === 'KeyEntry1') {
                            content = `${filteredRows.length} Row(s)`;
                          }

                          return (
                            <td
                              key={`foot-${col.key}-${col.letter}`}
                              className={`sticky bottom-0 z-15 bg-slate-100 font-bold px-2.5 py-2 border-t-2 border-slate-300 border-r border-slate-200 font-mono text-xs text-slate-900 ${
                                isRight ? 'text-right' : 'text-left'
                              }`}
                            >
                              {content}
                            </td>
                          );
                        })}
                        <td className="sticky bottom-0 z-15 bg-slate-100 border-t-2 border-slate-300 border-r border-slate-200" />
                      </tr>
                    </tfoot>
                  </table>
                )}
              </div>
            </div>
          </div>
        )}
      </div>

      {/* Excel Output Preview Modal */}
      {previewOpen && (
        <div className="fixed inset-0 bg-slate-900/60 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl w-full max-w-[1320px] max-h-[88vh] flex flex-col shadow-2xl overflow-hidden border border-slate-200">
            <div className="px-5 py-3.5 bg-slate-900 text-white flex items-center justify-between">
              <span className="text-sm font-bold">Excel Output Preview (Exact Template Layout)</span>
              <button
                type="button"
                onClick={() => setPreviewOpen(false)}
                className="inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-xs font-semibold bg-white/10 hover:bg-white/20 text-white cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
                Close
              </button>
            </div>

            <div className="p-5 overflow-auto flex-1 bg-slate-50 space-y-3">
              <div className="inline-flex gap-2">
                <button
                  type="button"
                  onClick={() => setPreviewSheet('sheet1')}
                  className={`px-3 py-1.5 rounded-xl text-xs font-semibold cursor-pointer ${
                    previewSheet === 'sheet1'
                      ? 'bg-indigo-600 text-white'
                      : 'bg-white text-slate-700 border border-slate-200'
                  }`}
                >
                  Sheet1 (A–X)
                </button>
                <button
                  type="button"
                  onClick={() => setPreviewSheet('sheet2')}
                  className={`px-3 py-1.5 rounded-xl text-xs font-semibold cursor-pointer ${
                    previewSheet === 'sheet2'
                      ? 'bg-indigo-600 text-white'
                      : 'bg-white text-slate-700 border border-slate-200'
                  }`}
                >
                  Sheet2 (A–U)
                </button>
              </div>

              <div className="overflow-x-auto bg-white rounded-xl border border-slate-200">
                {previewSheet === 'sheet1' ? (
                  <table className="border-collapse text-xs w-max min-w-full">
                    <thead>
                      <tr>
                        <th className="border border-slate-300 bg-slate-200 px-2.5 py-1.5 font-bold text-slate-900">
                          Row
                        </th>
                        {SHEET1_COLUMNS.map((c) => (
                          <th
                            key={c.letter}
                            className="border border-slate-300 bg-slate-200 px-2.5 py-1.5 font-bold text-slate-900 whitespace-nowrap"
                          >
                            {c.letter}: {c.label || '(Blank)'}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td className="border border-slate-300 px-2.5 py-1.5 text-center font-mono">2</td>
                        {SHEET1_COLUMNS.map((c) => (
                          <td
                            key={`prev-r2-${c.letter}`}
                            className={`border border-slate-300 px-2.5 py-1.5 whitespace-nowrap ${
                              c.redMarker
                                ? 'bg-[#ff0000] text-white font-semibold text-center font-mono'
                                : ''
                            }`}
                          >
                            {c.redMarker ? `${c.letter}2` : ''}
                          </td>
                        ))}
                      </tr>
                      {rows.map((row, idx) => (
                        <tr key={`prev-${row.id}`}>
                          <td className="border border-slate-300 px-2.5 py-1.5 text-center font-mono">
                            {idx + 3}
                          </td>
                          {SHEET1_COLUMNS.map((c) => {
                            let val = row[c.key] ?? '';
                            if (c.key === 'BreakDownQTY') val = Math.round(Number(val) || 0);
                            return (
                              <td
                                key={`prev-${row.id}-${c.letter}`}
                                className="border border-slate-300 px-2.5 py-1.5 whitespace-nowrap font-mono"
                              >
                                {val}
                              </td>
                            );
                          })}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                ) : (
                  <table className="border-collapse text-xs w-max min-w-full">
                    <thead>
                      <tr>
                        <th className="border border-slate-300 bg-slate-200 px-2.5 py-1.5 font-bold text-slate-900">
                          Row
                        </th>
                        {SHEET2_HEADERS.map((h, idx) => (
                          <th
                            key={h}
                            className="border border-slate-300 bg-slate-200 px-2.5 py-1.5 font-bold text-slate-900 whitespace-nowrap"
                          >
                            {String.fromCharCode(65 + idx)}: {h}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody>
                      <tr>
                        <td className="border border-slate-300 px-2.5 py-1.5 text-center font-mono">2</td>
                        {SHEET2_HEADERS.map((h) => (
                          <td
                            key={`prev-s2-${h}`}
                            className="border border-slate-300 px-2.5 py-1.5 text-slate-400 text-center"
                          >
                            —
                          </td>
                        ))}
                      </tr>
                    </tbody>
                  </table>
                )}
              </div>
            </div>

            <div className="px-5 py-3 border-t border-slate-200 bg-white flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setPreviewOpen(false)}
                className="px-3.5 py-1.5 rounded-xl text-xs font-semibold bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 cursor-pointer"
              >
                Close
              </button>
              <button
                type="button"
                onClick={exportExactFormatExcel}
                className="inline-flex items-center gap-1.5 px-4 py-1.5 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white cursor-pointer"
              >
                <Download className="w-3.5 h-3.5" />
                Download .xlsx
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Toast Notification */}
      {toastMsg && (
        <div className="fixed bottom-5 right-6 bg-slate-900 text-white px-4 py-2.5 rounded-xl text-xs font-medium shadow-xl z-50 flex items-center gap-2 border border-slate-700">
          <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
          <span>{toastMsg}</span>
        </div>
      )}
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/proster-sewing-automator'],
};