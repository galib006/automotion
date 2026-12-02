import React, { useState, useEffect, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  Layers,
  UploadCloud,
  FolderOpen,
  FileSpreadsheet,
  Plus,
  X,
  Trash2,
  Download,
  FileCheck2,
  FolderKanban,
  ListOrdered,
  PackageCheck,
  BadgeDollarSign,
  CheckCircle2,
  Search,
  Columns3,
  Zap,
  Scissors,
  MoveHorizontal,
  Disc,
  Package,
  AlertCircle,
  XCircle,
  Sparkles,
} from 'lucide-react';

// =========================================================================
// EXACT G-FORMAT HEADERS (23 Cols on Sheet1, 21 Cols on Sheet2)
// =========================================================================
const G_SHEET1_HEADERS = [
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

const G_SHEET2_HEADERS = [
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

const COLOR_SWATCH_MAP = {
  black: '#0F172A',
  bottle: '#064E3B',
  'bottle green': '#064E3B',
  green: '#15803D',
  maroon: '#7F1D1D',
  burgundy: '#7F1D1D',
  navy: '#1E3A8A',
  'dark navy': '#172554',
  purple: '#6B21A8',
  violet: '#7C3AED',
  red: '#DC2626',
  royal: '#1D4ED8',
  'royal blue': '#1D4ED8',
  sapphire: '#0284C7',
  blue: '#2563EB',
  sky: '#38BDF8',
  white: '#FFFFFF',
  offwhite: '#F8FAFC',
  'off white': '#F8FAFC',
  ecru: '#F5F5DC',
  grey: '#64748B',
  gray: '#64748B',
  charcoal: '#334155',
  melange: '#94A3B8',
  yellow: '#EAB308',
  gold: '#CA8A04',
  orange: '#EA580C',
  pink: '#EC4899',
  brown: '#78350F',
  beige: '#D6D3D1',
  cream: '#FEF3C7',
  olive: '#4D7C0F',
  teal: '#0F766E',
};

function cleanStr(val) {
  if (val === null || val === undefined) return '';
  return String(val).replace(/\s+/g, ' ').trim();
}

function getColorSwatchHex(colorName) {
  const key = cleanStr(colorName).toLowerCase();
  if (!key) return '#CBD5E1';
  if (COLOR_SWATCH_MAP[key]) return COLOR_SWATCH_MAP[key];
  for (const [k, hex] of Object.entries(COLOR_SWATCH_MAP)) {
    if (key.includes(k)) return hex;
  }
  return '#6366F1';
}

function formatFileSize(bytes) {
  if (!bytes) return '0 KB';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

// =========================================================================
// MULTI-SECTION & MULTI-ITEM WORKBOOK PARSING ENGINE
// =========================================================================
function makeGRow({
  CompanyName = '',
  CustomerName = '',
  Production = '',
  BuyerName = '',
  BrandName = '',
  ProductCategoryName = '',
  ProductSubCategoryName = '',
  CustomerReferenceNo = '',
  SampleName = '',
  SampleNo = '',
  KeyEntry1 = '',
  KeyEntry2 = '',
  KeyEntry3 = '',
  KeyEntry4 = '',
  KeyEntry5 = '',
  KeyEntry6 = '',
  KeyEntry7 = '',
  KeyEntry8 = '',
  KeyEntry9 = '',
  BreakDownQTY = 0,
  Base = '',
  Price = '',
  PriceUnit = '',
}) {
  return [
    CompanyName,
    CustomerName,
    Production,
    BuyerName,
    BrandName,
    ProductCategoryName,
    ProductSubCategoryName,
    CustomerReferenceNo,
    SampleName,
    SampleNo,
    KeyEntry1,
    KeyEntry2,
    KeyEntry3,
    KeyEntry4,
    KeyEntry5,
    KeyEntry6,
    KeyEntry7,
    KeyEntry8,
    KeyEntry9,
    BreakDownQTY,
    Base,
    Price,
    PriceUnit,
  ];
}

function expandMergedCells(aoa, merges) {
  const grid = aoa.map((row) => (Array.isArray(row) ? [...row] : []));
  for (const m of merges) {
    const topVal = grid[m.s.r]?.[m.s.c] ?? null;
    for (let r = m.s.r; r <= m.e.r; r++) {
      if (!grid[r]) grid[r] = [];
      for (let c = m.s.c; c <= m.e.c; c++) {
        if (grid[r][c] === null || grid[r][c] === undefined || grid[r][c] === '') {
          grid[r][c] = topVal;
        }
      }
    }
  }
  return grid;
}

function extractMetadata(grid) {
  let contractNo = '';
  let buyerName = '';
  for (let r = 0; r < Math.min(18, grid.length); r++) {
    const rowText = (grid[r] || []).map(cleanStr).filter(Boolean).join(' ');
    if (!rowText) continue;
    if (r === 0 && !buyerName) buyerName = rowText;
    const refMatch = rowText.match(
      /(?:contract\s*no|order\s*no|po\s*no|ref)\s*[:\-–]?\s*([A-Za-z0-9\-_, &]+)/i
    );
    if (refMatch && !contractNo) {
      contractNo = refMatch[1].replace(/\.$/, '').trim();
    }
  }
  return { contractNo, buyerName };
}

function parseDrawstringMatrixBlock(
  grid,
  headerRow,
  endRow,
  sectionTitle,
  fileName,
  sheetName,
  meta,
  includeZero
) {
  const headers = (grid[headerRow] || []).map(cleanStr);
  const lower = headers.map((h) => h.toLowerCase());
  const styleCol = lower.findIndex((h) => h.includes('style'));
  const poCol = lower.findIndex(
    (h) => h === 'po' || h.includes('order') || h.includes('contract')
  );
  const colorCol = lower.findIndex((h) => h.includes('color') || h.includes('colour'));
  const sizeStartCol = lower.findIndex((h) => h.includes('size'));
  const totalCol = lower.findIndex((h) => h.includes('total'));

  const sizeRowIdx = headerRow + 1;
  const measRowIdx = headerRow + 2;
  const sizeRow = grid[sizeRowIdx] || [];
  const measRow = grid[measRowIdx] || [];
  const sStart = sizeStartCol >= 0 ? sizeStartCol : 3;
  const sEnd = totalCol > sStart ? totalCol : sizeRow.length;

  const sizeCols = [];
  for (let c = sStart; c < sEnd; c++) {
    const sz = cleanStr(sizeRow[c]);
    if (sz && !sz.toLowerCase().includes('total')) {
      sizeCols.push({ col: c, size: sz, measurement: cleanStr(measRow[c]) });
    }
  }

  let currentStyle =
    styleCol >= 0 ? cleanStr(sizeRow[styleCol]) || cleanStr(measRow[styleCol]) : '';
  let currentPO =
    poCol >= 0 ? cleanStr(sizeRow[poCol]) || cleanStr(measRow[poCol]) : meta.contractNo;
  if (!currentPO && meta.contractNo) {
    currentPO = meta.contractNo.replace(/\(.*?\)/g, '').trim();
  }

  const gRows = [];
  const buyerRows = [];
  const buyerHeaders = ['Style', 'PO', 'Color', 'Size', 'Measurement', 'Item', 'Qty'];

  for (let r = measRowIdx + 1; r <= endRow; r++) {
    const row = grid[r] || [];
    if (styleCol >= 0 && cleanStr(row[styleCol])) currentStyle = cleanStr(row[styleCol]);
    if (poCol >= 0 && cleanStr(row[poCol])) currentPO = cleanStr(row[poCol]);

    const colorVal = colorCol >= 0 ? cleanStr(row[colorCol]) : '';
    if (!colorVal) continue;
    if (colorVal.toLowerCase().startsWith('total') || colorVal.toLowerCase().includes('thank')) {
      break;
    }

    for (const sc of sizeCols) {
      const rawQty = row[sc.col];
      const numQty =
        rawQty !== null && rawQty !== undefined && rawQty !== '' ? Number(rawQty) : 0;
      if (Number.isNaN(numQty)) continue;
      if (!includeZero && numQty <= 0) continue;

      const styleNorm = (currentStyle || 'JOGPANT').toUpperCase();
      gRows.push(
        makeGRow({
          KeyEntry1: styleNorm,
          KeyEntry2: colorVal,
          KeyEntry3: currentPO,
          KeyEntry6: sc.size,
          KeyEntry7: sc.measurement,
          KeyEntry9: 'Drawstring',
          BreakDownQTY: numQty,
          Base: 'PC',
          Price: 0.1,
          PriceUnit: '/PC',
        })
      );
      buyerRows.push([
        styleNorm,
        currentPO,
        colorVal,
        sc.size,
        sc.measurement,
        'Drawstring',
        numQty,
      ]);
    }
  }

  const poTag = currentPO || 'Booking';
  return {
    id: 'item_' + Math.random().toString(36).slice(2, 9),
    fileName,
    sheetName,
    itemType: 'Drawstring',
    tabLabel: `Drawstring (${poTag})`,
    exportBaseName: `G-Drawstring_${poTag}`,
    poNumber: poTag,
    gRows,
    buyerHeaders,
    buyerRows,
    visibleBuyerCols: buyerHeaders.map(() => true),
  };
}

function parseElasticBlock(grid, headerRow, endRow, sectionTitle, fileName, sheetName, meta) {
  const headers = (grid[headerRow] || []).map(cleanStr);
  const lower = headers.map((h) => h.toLowerCase());
  const styleCol = lower.findIndex((h) => h.includes('style'));
  const poCol = lower.findIndex(
    (h) => h === 'po' || h.includes('order') || h.includes('contract')
  );
  const colorCol = lower.findIndex((h) => h.includes('color') || h.includes('colour'));
  const measCol = lower.findIndex(
    (h) =>
      h.includes('measur') ||
      h.includes('measer') ||
      h.includes('width') ||
      h.includes('size')
  );
  const qtyCol = lower.findIndex((h) => h.includes('qty') || h.includes('quantity'));

  let defaultColor = 'White';
  if (sectionTitle) {
    const cleanedTitle = sectionTitle
      .replace(/^\d+\.\s*/, '')
      .replace(/elastic/i, '')
      .trim();
    if (cleanedTitle) {
      defaultColor = cleanedTitle.charAt(0).toUpperCase() + cleanedTitle.slice(1);
    }
  }

  let currentStyle = '';
  let currentPO = meta.contractNo ? meta.contractNo.replace(/\(.*?\)/g, '').trim() : '';

  const gRows = [];
  const buyerRows = [];
  const buyerHeaders = [
    'Style',
    'PO',
    'Color',
    'Measurement',
    'Item Description',
    'Quantity (YDS)',
  ];

  for (let r = headerRow + 1; r <= endRow; r++) {
    const row = grid[r] || [];
    const rowJoined = row.map(cleanStr).filter(Boolean).join(' ').toLowerCase();
    if (!rowJoined) continue;
    if (rowJoined.startsWith('total') || rowJoined.includes('thank you')) break;

    if (styleCol >= 0 && cleanStr(row[styleCol])) currentStyle = cleanStr(row[styleCol]);
    if (poCol >= 0 && cleanStr(row[poCol])) currentPO = cleanStr(row[poCol]);

    const rawMeas = measCol >= 0 ? cleanStr(row[measCol]) : '';
    const rawQty = qtyCol >= 0 ? row[qtyCol] : null;
    const numQty =
      rawQty !== null && rawQty !== undefined && rawQty !== '' ? Number(rawQty) : NaN;
    if (!rawMeas || Number.isNaN(numQty) || numQty <= 0) continue;

    const rowColor =
      colorCol >= 0 && cleanStr(row[colorCol]) ? cleanStr(row[colorCol]) : defaultColor;
    const styleNorm = (currentStyle || 'JOGPANT').replace(/\s+/g, '').toUpperCase();
    const measNorm = rawMeas.replace(/(\d+(?:\.\d+)?)\s*cm/i, '$1 cm').toLowerCase();

    let sampleNo = '';
    let unitPrice = 0.115;
    if (measNorm.startsWith('4 cm') || measNorm === '4cm') {
      sampleNo = 'ELA001341';
      unitPrice = 0.115;
    } else if (measNorm.startsWith('2 cm') || measNorm === '2cm') {
      sampleNo = 'ELA001342';
      unitPrice = 0.075;
    }

    const itemDesc = `Ealstic - ${measNorm} 1200 Dnr`;
    gRows.push(
      makeGRow({
        SampleNo: sampleNo,
        KeyEntry1: styleNorm,
        KeyEntry2: rowColor,
        KeyEntry3: currentPO,
        KeyEntry9: itemDesc,
        BreakDownQTY: numQty,
        Base: 'yard',
        Price: unitPrice,
        PriceUnit: '/yard',
      })
    );
    buyerRows.push([styleNorm, currentPO, rowColor, rawMeas, itemDesc, numQty]);
  }

  const poTag = currentPO || 'Booking';
  return {
    id: 'item_' + Math.random().toString(36).slice(2, 9),
    fileName,
    sheetName,
    itemType: 'Elastic',
    tabLabel: `Elastic (${poTag})`,
    exportBaseName: `G-Elastic_${poTag}`,
    poNumber: poTag,
    gRows,
    buyerHeaders,
    buyerRows,
    visibleBuyerCols: buyerHeaders.map(() => true),
  };
}

function parseSewingThreadBlock(grid, headerRow, endRow, sectionTitle, fileName, sheetName, meta) {
  const headers = (grid[headerRow] || []).map(cleanStr);
  const lower = headers.map((h) => h.toLowerCase());
  const poCol = lower.findIndex((h) => h === 'po' || h.includes('order'));
  const colorCol = lower.findIndex((h) => h.includes('colour') || h.includes('color'));
  const countCol = lower.findIndex((h) => h.includes('count'));
  const qtyCol = lower.findIndex(
    (h) => h.includes('quantity') || h.includes('cones') || h.includes('qty')
  );

  let currentPO = meta.contractNo || '';
  let currentCount = '50/2';
  const gRows = [];
  const buyerRows = [];
  const buyerHeaders = ['PO', 'Colour', 'Count', 'Quantity Cones'];

  for (let r = headerRow + 1; r <= endRow; r++) {
    const row = grid[r] || [];
    if (poCol >= 0 && cleanStr(row[poCol])) {
      const val = cleanStr(row[poCol]);
      if (val.toLowerCase().startsWith('total')) break;
      currentPO = val;
    }
    if (countCol >= 0 && cleanStr(row[countCol])) currentCount = cleanStr(row[countCol]);
    const colorVal = colorCol >= 0 ? cleanStr(row[colorCol]) : '';
    const rawQty = qtyCol >= 0 ? row[qtyCol] : null;
    const numQty =
      rawQty !== null && rawQty !== undefined && rawQty !== '' ? Number(rawQty) : NaN;
    if (!colorVal || Number.isNaN(numQty) || numQty <= 0) continue;

    const desc = `Sewing Thread ${currentCount} - 4000 Mtr`;
    gRows.push(
      makeGRow({
        SampleNo: 'ST002584',
        KeyEntry2: colorVal,
        KeyEntry3: currentPO,
        KeyEntry9: desc,
        BreakDownQTY: numQty,
        Base: 'cone',
        Price: 0.54,
        PriceUnit: '/cone',
      })
    );
    buyerRows.push([currentPO, colorVal, currentCount, numQty]);
  }

  const poTag = currentPO || 'Booking';
  return {
    id: 'item_' + Math.random().toString(36).slice(2, 9),
    fileName,
    sheetName,
    itemType: 'Sewing Thread',
    tabLabel: `Sewing Thread (${poTag})`,
    exportBaseName: `G-Sewing_Thread_${poTag}`,
    poNumber: poTag,
    gRows,
    buyerHeaders,
    buyerRows,
    visibleBuyerCols: buyerHeaders.map(() => true),
  };
}

function parseGumTapeBlock(grid, headerRow, endRow, sectionTitle, fileName, sheetName, meta) {
  const headers = (grid[headerRow] || []).map(cleanStr);
  const lower = headers.map((h) => h.toLowerCase());
  const orderCol = lower.findIndex((h) => h.includes('order') || h === 'po');
  const qtyCol = lower.findIndex((h) => h.includes('qty') || h.includes('roll'));

  let itemTitle = sectionTitle || "GUM TAPE 2.5'' ( 50 YDS )";
  for (let back = 1; back <= 3; back++) {
    if (headerRow - back >= 0) {
      const txt = (grid[headerRow - back] || []).map(cleanStr).filter(Boolean).join(' ');
      if (txt.toLowerCase().includes('gum tape')) {
        itemTitle = txt.replace(/^\d+\.\s*/, '').trim();
        break;
      }
    }
  }

  const gRows = [];
  const buyerRows = [];
  const buyerHeaders = ['Order No', 'Item Description', 'Qty / Roll'];

  for (let r = headerRow + 1; r <= endRow; r++) {
    const row = grid[r] || [];
    const orderNo = orderCol >= 0 ? cleanStr(row[orderCol]) : '';
    if (!orderNo) continue;
    if (orderNo.toLowerCase().startsWith('total')) break;
    const rawQty = qtyCol >= 0 ? row[qtyCol] : null;
    const numQty =
      rawQty !== null && rawQty !== undefined && rawQty !== '' ? Number(rawQty) : NaN;
    if (Number.isNaN(numQty) || numQty <= 0) continue;

    gRows.push(
      makeGRow({
        KeyEntry3: orderNo,
        KeyEntry9: itemTitle,
        BreakDownQTY: numQty,
        Base: 'ROLL',
        PriceUnit: '/ROLL',
      })
    );
    buyerRows.push([orderNo, itemTitle, numQty]);
  }

  return {
    id: 'item_' + Math.random().toString(36).slice(2, 9),
    fileName,
    sheetName,
    itemType: 'Gum Tape',
    tabLabel: `Gum Tape (${sheetName})`,
    exportBaseName: `G-Gum_Tape_${sheetName}`,
    poNumber: meta.contractNo || sheetName,
    gRows,
    buyerHeaders,
    buyerRows,
    visibleBuyerCols: buyerHeaders.map(() => true),
  };
}

function parseTabularBlock(grid, headerRow, endRow, sectionTitle, fileName, sheetName, meta) {
  const rawHeaders = (grid[headerRow] || []).map(cleanStr);
  const activeCols = [];
  rawHeaders.forEach((h, idx) => {
    if (h) activeCols.push({ idx, name: h });
  });
  const buyerHeaders = activeCols.map((c) => c.name);
  const buyerRows = [];
  const gRows = [];

  for (let r = headerRow + 1; r <= endRow; r++) {
    const row = grid[r] || [];
    const vals = activeCols.map((c) => row[c.idx] ?? '');
    const nonEmpty = vals.map(cleanStr).filter(Boolean);
    if (nonEmpty.length === 0) continue;
    if (nonEmpty[0].toLowerCase().startsWith('total')) break;

    buyerRows.push(vals);
    gRows.push(
      makeGRow({
        KeyEntry1: cleanStr(vals[0]),
        KeyEntry2: cleanStr(vals[1]),
        KeyEntry3: cleanStr(vals[2]) || meta.contractNo,
        KeyEntry9: sectionTitle.replace(/^\d+\.\s*/, '') || sheetName,
        BreakDownQTY: Number(vals[vals.length - 1]) || 0,
        Base: 'PC',
        PriceUnit: '/PC',
      })
    );
  }

  const label = sectionTitle.replace(/^\d+\.\s*/, '') || sheetName;
  return {
    id: 'item_' + Math.random().toString(36).slice(2, 9),
    fileName,
    sheetName,
    itemType: label,
    tabLabel: label,
    exportBaseName: `G-${label.replace(/\s+/g, '_')}`,
    poNumber: meta.contractNo || '',
    gRows,
    buyerHeaders,
    buyerRows,
    visibleBuyerCols: buyerHeaders.map(() => true),
  };
}

function parseFallbackGenericSheet(grid, fileName, sheetName) {
  const firstRow = (grid[0] || []).map(cleanStr);
  if (firstRow[0] === 'CompanyName' && firstRow.includes('BreakDownQTY')) {
    const gRows = [];
    for (let r = 1; r < grid.length; r++) {
      const row = grid[r] || [];
      if (!row.some((v) => v !== null && v !== undefined && cleanStr(v) !== '')) continue;
      gRows.push(Array.from({ length: 23 }, (_, i) => row[i] ?? ''));
    }
    if (gRows.length === 0) return [];
    const baseName = fileName.replace(/\.[^.]+$/, '');
    return [
      {
        id: 'item_' + Math.random().toString(36).slice(2, 9),
        fileName,
        sheetName,
        itemType: baseName,
        tabLabel: `${baseName} (${sheetName})`,
        exportBaseName: baseName,
        poNumber: cleanStr(gRows[0]?.[12]),
        gRows,
        buyerHeaders: [...G_SHEET1_HEADERS],
        buyerRows: gRows.map((r) => [...r]),
        visibleBuyerCols: G_SHEET1_HEADERS.map(() => true),
      },
    ];
  }
  return [];
}

function parseSingleTableBlock(
  grid,
  headerRow,
  endRow,
  sectionTitle,
  fileName,
  sheetName,
  meta,
  includeZero
) {
  const rawHeaders = (grid[headerRow] || []).map(cleanStr);
  const lowerHeaders = rawHeaders.map((h) => h.toLowerCase());
  const combinedContext = `${sectionTitle} ${fileName} ${sheetName} ${rawHeaders.join(
    ' '
  )}`.toLowerCase();

  const isElastic = combinedContext.includes('elastic');
  const isThread =
    combinedContext.includes('thread') ||
    lowerHeaders.some((h) => h.includes('cones') || h === 'count');
  const isGumTape =
    combinedContext.includes('gum tape') ||
    combinedContext.includes('tape') ||
    lowerHeaders.some((h) => h.includes('roll'));
  const isSizeMatrix = lowerHeaders.some(
    (h) => h.includes('size & measur') || h === 'size'
  );

  if (isSizeMatrix && !isElastic) {
    return parseDrawstringMatrixBlock(
      grid,
      headerRow,
      endRow,
      sectionTitle,
      fileName,
      sheetName,
      meta,
      includeZero
    );
  }
  if (isElastic) {
    return parseElasticBlock(
      grid,
      headerRow,
      endRow,
      sectionTitle,
      fileName,
      sheetName,
      meta
    );
  }
  if (isThread) {
    return parseSewingThreadBlock(
      grid,
      headerRow,
      endRow,
      sectionTitle,
      fileName,
      sheetName,
      meta
    );
  }
  if (isGumTape) {
    return parseGumTapeBlock(
      grid,
      headerRow,
      endRow,
      sectionTitle,
      fileName,
      sheetName,
      meta
    );
  }
  return parseTabularBlock(
    grid,
    headerRow,
    endRow,
    sectionTitle,
    fileName,
    sheetName,
    meta
  );
}

function parseSheetIntoItems(grid, fileName, sheetName, includeZero) {
  const meta = extractMetadata(grid);
  const sections = [];
  const headerCandidates = [];

  for (let r = 0; r < grid.length; r++) {
    const cells = (grid[r] || []).map((c) => cleanStr(c).toLowerCase());
    if (cells.filter(Boolean).length < 2) continue;

    const hasStyle = cells.some((c) => c === 'style' || c === 'style no');
    const hasPO = cells.some(
      (c) => c === 'po' || c === 'order no' || c === 'contract no'
    );
    const hasColor = cells.some((c) => c === 'color' || c === 'colour');
    const hasMeas = cells.some((c) => c.includes('measur') || c.includes('measer'));
    const hasQty = cells.some((c) => c.includes('qty') || c.includes('quantity'));
    const hasSL = cells.some((c) => c === 'sl' || c === 'sl no');

    if (
      (hasStyle && (hasPO || hasColor || hasMeas)) ||
      (hasPO && hasColor && hasQty) ||
      (hasSL && hasPO && hasQty)
    ) {
      let sectionTitle = '';
      for (let back = 1; back <= 3; back++) {
        if (r - back >= 0) {
          const prevText = (grid[r - back] || [])
            .map(cleanStr)
            .filter(Boolean)
            .join(' ');
          if (/^\d+\.\s*[A-Za-z]/.test(prevText)) {
            sectionTitle = prevText;
            break;
          }
        }
      }
      headerCandidates.push({ headerRow: r, sectionTitle });
    }
  }

  if (headerCandidates.length === 0) {
    return parseFallbackGenericSheet(grid, fileName, sheetName);
  }

  for (let idx = 0; idx < headerCandidates.length; idx++) {
    const startHeaderRow = headerCandidates[idx].headerRow;
    const sectionTitle = headerCandidates[idx].sectionTitle;
    const endRow =
      idx + 1 < headerCandidates.length
        ? headerCandidates[idx + 1].headerRow - 1
        : grid.length - 1;

    const itemResult = parseSingleTableBlock(
      grid,
      startHeaderRow,
      endRow,
      sectionTitle,
      fileName,
      sheetName,
      meta,
      includeZero
    );
    if (itemResult && itemResult.gRows.length > 0) {
      sections.push(itemResult);
    }
  }
  return sections;
}

// Load xlsx-js-style dynamically on-demand for solid #FF0000 Row 2 styling, with built-in XLSX fallback
function loadStyledXlsx() {
  if (typeof window !== 'undefined' && window.XLSX_STYLE) {
    return Promise.resolve(window.XLSX_STYLE);
  }
  return new Promise((resolve) => {
    const existing = document.querySelector('script[data-xlsx-style-cdn]');
    if (existing) {
      existing.addEventListener('load', () => resolve(window.XLSX || XLSX));
      existing.addEventListener('error', () => resolve(XLSX));
      return;
    }
    const script = document.createElement('script');
    script.src =
      'https://cdn.jsdelivr.net/npm/xlsx-js-style@1.2.0/dist/xlsx.bundle.js';
    script.setAttribute('data-xlsx-style-cdn', '1');
    script.onload = () => {
      if (window.XLSX) window.XLSX_STYLE = window.XLSX;
      resolve(window.XLSX || XLSX);
    };
    script.onerror = () => resolve(XLSX);
    document.head.appendChild(script);
  });
}

export default function NewHorizonWorkOrderTool() {
  const fileInputRef = useRef(null);
  const dragCounterRef = useRef(0);

  const [loadedFiles, setLoadedFiles] = useState([]);
  const [parsedItems, setParsedItems] = useState([]);
  const [activeTabIndex, setActiveTabIndex] = useState(0);
  const [outputMode, setOutputMode] = useState('gformat'); // 'gformat' | 'buyer'
  const [gColumnFocus, setGColumnFocus] = useState('active'); // 'active' | 'all'
  const [includeZero, setIncludeZero] = useState(false);
  const [activeColorFilter, setActiveColorFilter] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [showColumnsDrawer, setShowColumnsDrawer] = useState(false);
  const [globalDragOver, setGlobalDragOver] = useState(false);
  const [toasts, setToasts] = useState([]);

  // Quick-Fill Inputs
  const [qfSampleNo, setQfSampleNo] = useState('');
  const [qfBase, setQfBase] = useState('');
  const [qfPrice, setQfPrice] = useState('');
  const [qfPriceUnit, setQfPriceUnit] = useState('');

  const addToast = (title, subtitle = '', variant = 'info') => {
    const id = 't_' + Date.now() + '_' + Math.random().toString(36).slice(2, 6);
    setToasts((prev) => [...prev, { id, title, subtitle, variant }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3400);
  };

  // Parse all workbooks whenever loadedFiles or includeZero changes
  const runParsing = (filesList, incZero) => {
    const allItems = [];
    for (const fileObj of filesList) {
      for (const sheetName of fileObj.workbook.SheetNames) {
        const ws = fileObj.workbook.Sheets[sheetName];
        const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });
        if (!aoa || aoa.length === 0) continue;
        const grid = expandMergedCells(aoa, ws['!merges'] || []);
        allItems.push(...parseSheetIntoItems(grid, fileObj.name, sheetName, incZero));
      }
    }
    setParsedItems(allItems);
    setActiveTabIndex((prev) =>
      allItems.length === 0 ? 0 : Math.min(prev, allItems.length - 1)
    );
    return allItems;
  };

  const handleFiles = async (fileList) => {
    const files = Array.from(fileList || []);
    if (!files.length) return;

    let nextFiles = [...loadedFiles];
    let loadedCount = 0;

    for (const file of files) {
      try {
        const buffer = await file.arrayBuffer();
        const wb = XLSX.read(buffer, { type: 'array' });
        const existingIdx = nextFiles.findIndex((f) => f.name === file.name);
        const fileObj = {
          id: 'f_' + Date.now() + '_' + Math.random().toString(36).slice(2, 7),
          name: file.name,
          size: file.size,
          sheetCount: wb.SheetNames.length,
          workbook: wb,
        };
        if (existingIdx >= 0) nextFiles[existingIdx] = fileObj;
        else nextFiles.push(fileObj);
        loadedCount++;
      } catch (err) {
        addToast(`Failed to read ${file.name}`, err?.message || String(err), 'error');
      }
    }

    if (loadedCount > 0) {
      setLoadedFiles(nextFiles);
      const items = runParsing(nextFiles, includeZero);
      addToast(
        `Processed ${loadedCount} file${loadedCount > 1 ? 's' : ''}`,
        `Detected ${items.length} item tab${
          items.length === 1 ? '' : 's'
        } with solid red Row 2`,
        'success'
      );
    }
  };

  const removeFile = (fileId) => {
    const nextFiles = loadedFiles.filter((f) => f.id !== fileId);
    if (nextFiles.length === 0) {
      clearWorkspace();
    } else {
      setLoadedFiles(nextFiles);
      runParsing(nextFiles, includeZero);
      addToast('File removed from workspace', '', 'info');
    }
  };

  const clearWorkspace = () => {
    setLoadedFiles([]);
    setParsedItems([]);
    setActiveTabIndex(0);
    setActiveColorFilter('');
    setSearchQuery('');
    setShowColumnsDrawer(false);
    if (fileInputRef.current) fileInputRef.current.value = '';
  };

  const handleToggleIncludeZero = (checked) => {
    setIncludeZero(checked);
    if (loadedFiles.length > 0) {
      runParsing(loadedFiles, checked);
    }
  };

  // Window drag & drop + Ctrl+E shortcut
  useEffect(() => {
    const onDragEnter = (e) => {
      e.preventDefault();
      dragCounterRef.current += 1;
      if (e.dataTransfer && Array.from(e.dataTransfer.types || []).includes('Files')) {
        setGlobalDragOver(true);
      }
    };
    const onDragOver = (e) => {
      e.preventDefault();
    };
    const onDragLeave = (e) => {
      e.preventDefault();
      dragCounterRef.current = Math.max(0, dragCounterRef.current - 1);
      if (dragCounterRef.current === 0) {
        setGlobalDragOver(false);
      }
    };
    const onDrop = (e) => {
      e.preventDefault();
      dragCounterRef.current = 0;
      setGlobalDragOver(false);
      if (e.dataTransfer?.files?.length) {
        handleFiles(e.dataTransfer.files);
      }
    };

    window.addEventListener('dragenter', onDragEnter);
    window.addEventListener('dragover', onDragOver);
    window.addEventListener('dragleave', onDragLeave);
    window.addEventListener('drop', onDrop);
    return () => {
      window.removeEventListener('dragenter', onDragEnter);
      window.removeEventListener('dragover', onDragOver);
      window.removeEventListener('dragleave', onDragLeave);
      window.removeEventListener('drop', onDrop);
    };
  });

  useEffect(() => {
    const onKeyDown = (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'e') {
        if (parsedItems.length > 0) {
          e.preventDefault();
          exportActiveItem();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  });

  const currentItem = parsedItems[activeTabIndex] || null;

  // Derived KPIs & QC Color Pills
  const kpiStats = useMemo(() => {
    if (!currentItem) {
      return { totalQty: 0, totalVal: 0, baseUnit: 'PC', colorTotals: [] };
    }
    const totalQty = currentItem.gRows.reduce(
      (sum, r) => sum + (Number(r[19]) || 0),
      0
    );
    const totalVal = currentItem.gRows.reduce(
      (sum, r) => sum + (Number(r[19]) || 0) * (Number(r[21]) || 0),
      0
    );
    const baseUnit = cleanStr(currentItem.gRows[0]?.[20]) || 'PC';

    const colorMap = new Map();
    currentItem.gRows.forEach((r) => {
      const col = cleanStr(r[11]) || 'Standard';
      const qty = Number(r[19]) || 0;
      colorMap.set(col, (colorMap.get(col) || 0) + qty);
    });

    return {
      totalQty,
      totalVal,
      baseUnit,
      colorTotals: Array.from(colorMap.entries()),
    };
  }, [currentItem]);

  // Visible G-Format Columns
  const visibleGCols = useMemo(() => {
    if (!currentItem) return [];
    if (gColumnFocus === 'all') {
      return G_SHEET1_HEADERS.map((_, i) => i);
    }
    const alwaysShow = new Set([9, 10, 11, 12, 18, 19, 20, 21, 22]);
    return G_SHEET1_HEADERS.map((_, cIdx) => cIdx).filter((cIdx) => {
      if (alwaysShow.has(cIdx)) return true;
      return currentItem.gRows.some((r) => cleanStr(r[cIdx]) !== '');
    });
  }, [currentItem, gColumnFocus]);

  // Filtered Row Indices
  const filteredRowIndices = useMemo(() => {
    if (!currentItem) return [];
    const q = cleanStr(searchQuery).toLowerCase();
    const totalLen =
      outputMode === 'gformat'
        ? currentItem.gRows.length
        : currentItem.buyerRows.length;
    const indices = [];

    for (let i = 0; i < totalLen; i++) {
      if (activeColorFilter) {
        const rowColor = cleanStr(currentItem.gRows[i]?.[11]);
        if (rowColor !== activeColorFilter) continue;
      }
      if (q) {
        const sourceRow =
          outputMode === 'gformat'
            ? currentItem.gRows[i]
            : currentItem.buyerRows[i];
        const match = (sourceRow || []).some((cell) =>
          cleanStr(cell).toLowerCase().includes(q)
        );
        if (!match) continue;
      }
      indices.push(i);
    }
    return indices;
  }, [currentItem, outputMode, activeColorFilter, searchQuery]);

  const filteredQtySum = useMemo(() => {
    if (!currentItem) return 0;
    return filteredRowIndices.reduce(
      (sum, rIdx) => sum + (Number(currentItem.gRows[rIdx]?.[19]) || 0),
      0
    );
  }, [currentItem, filteredRowIndices]);

  // =========================================================================
  // MUTATIONS (Cells, Headers, Rows, Quick-Fill)
  // =========================================================================
  const updateGCell = (rIdx, cIdx, val) => {
    setParsedItems((prev) =>
      prev.map((item, idx) => {
        if (idx !== activeTabIndex) return item;
        const nextGRows = item.gRows.map((row, ri) => {
          if (ri !== rIdx) return row;
          const copy = [...row];
          if (cIdx === 19 || cIdx === 21) {
            const num = Number(val);
            copy[cIdx] = !Number.isNaN(num) && val.trim() !== '' ? num : val;
          } else {
            copy[cIdx] = val;
          }
          return copy;
        });
        return { ...item, gRows: nextGRows };
      })
    );
  };

  const updateBuyerCell = (rIdx, cIdx, val) => {
    setParsedItems((prev) =>
      prev.map((item, idx) => {
        if (idx !== activeTabIndex) return item;
        const nextBuyerRows = item.buyerRows.map((row, ri) => {
          if (ri !== rIdx) return row;
          const copy = [...row];
          const num = Number(val);
          copy[cIdx] = !Number.isNaN(num) && val.trim() !== '' ? num : val;
          return copy;
        });
        return { ...item, buyerRows: nextBuyerRows };
      })
    );
  };

  const renameBuyerHeader = (cIdx, newName) => {
    if (!newName.trim()) return;
    setParsedItems((prev) =>
      prev.map((item, idx) => {
        if (idx !== activeTabIndex) return item;
        const nextHeaders = [...item.buyerHeaders];
        nextHeaders[cIdx] = newName.trim();
        return { ...item, buyerHeaders: nextHeaders };
      })
    );
  };

  const toggleBuyerCol = (cIdx) => {
    setParsedItems((prev) =>
      prev.map((item, idx) => {
        if (idx !== activeTabIndex) return item;
        const nextVis = [...item.visibleBuyerCols];
        nextVis[cIdx] = !nextVis[cIdx];
        return { ...item, visibleBuyerCols: nextVis };
      })
    );
  };

  const showAllBuyerColumns = () => {
    setParsedItems((prev) =>
      prev.map((item, idx) =>
        idx !== activeTabIndex
          ? item
          : { ...item, visibleBuyerCols: item.buyerHeaders.map(() => true) }
      )
    );
  };

  const deleteRow = (rIdx) => {
    setParsedItems((prev) =>
      prev.map((item, idx) => {
        if (idx !== activeTabIndex) return item;
        return {
          ...item,
          gRows: item.gRows.filter((_, i) => i !== rIdx),
          buyerRows: item.buyerRows.filter((_, i) => i !== rIdx),
        };
      })
    );
    addToast('Row deleted', '', 'info');
  };

  const addNewBlankRow = () => {
    setParsedItems((prev) =>
      prev.map((item, idx) => {
        if (idx !== activeTabIndex) return item;
        const template = item.gRows[item.gRows.length - 1]
          ? [...item.gRows[item.gRows.length - 1]]
          : makeGRow({});
        template[19] = 0;
        return {
          ...item,
          gRows: [...item.gRows, template],
          buyerRows: [...item.buyerRows, item.buyerHeaders.map(() => '')],
        };
      })
    );
  };

  const applyQuickFill = () => {
    if (!currentItem) return;
    const sNo = qfSampleNo.trim();
    const base = qfBase.trim();
    const priceStr = qfPrice.trim();
    const pUnit = qfPriceUnit.trim();

    if (!sNo && !base && !priceStr && !pUnit) {
      addToast('Enter at least one Quick-Fill value', '', 'warning');
      return;
    }

    setParsedItems((prev) =>
      prev.map((item, idx) => {
        if (idx !== activeTabIndex) return item;
        const nextGRows = item.gRows.map((row) => {
          const copy = [...row];
          if (sNo) copy[9] = sNo;
          if (base) {
            copy[20] = base;
            if (!pUnit) copy[22] = '/' + base;
          }
          if (priceStr) {
            const num = Number(priceStr);
            copy[21] = !Number.isNaN(num) ? num : priceStr;
          }
          if (pUnit) copy[22] = pUnit;
          return copy;
        });
        return { ...item, gRows: nextGRows };
      })
    );

    addToast(
      'Quick-Fill applied',
      `Updated ${currentItem.gRows.length} rows in ${currentItem.tabLabel}`,
      'success'
    );
  };

  // =========================================================================
  // STYLED .XLSX EXPORT (Row 2 Solid #FF0000 Red Blank Separator)
  // =========================================================================
  const buildStyledWorkbookForItem = (ExcelLib, item) => {
    const wb = ExcelLib.utils.book_new();
    const headerStyle = {
      font: { name: 'Calibri', sz: 11, bold: true, color: { rgb: '000000' } },
      alignment: { horizontal: 'center', vertical: 'center' },
      border: {
        top: { style: 'thin', color: { rgb: 'D9D9D9' } },
        bottom: { style: 'thin', color: { rgb: 'D9D9D9' } },
        left: { style: 'thin', color: { rgb: 'D9D9D9' } },
        right: { style: 'thin', color: { rgb: 'D9D9D9' } },
      },
    };

    const redBlankStyle = {
      fill: {
        patternType: 'solid',
        fgColor: { rgb: 'FF0000' },
        bgColor: { rgb: 'FF0000' },
      },
      border: {
        top: { style: 'thin', color: { rgb: 'CC0000' } },
        bottom: { style: 'thin', color: { rgb: 'CC0000' } },
        left: { style: 'thin', color: { rgb: 'CC0000' } },
        right: { style: 'thin', color: { rgb: 'CC0000' } },
      },
    };

    const dataStyle = {
      font: { name: 'Calibri', sz: 11, bold: false, color: { rgb: '000000' } },
      border: {
        top: { style: 'thin', color: { rgb: 'E2E8F0' } },
        bottom: { style: 'thin', color: { rgb: 'E2E8F0' } },
        left: { style: 'thin', color: { rgb: 'E2E8F0' } },
        right: { style: 'thin', color: { rgb: 'E2E8F0' } },
      },
    };

    if (outputMode === 'gformat') {
      const aoa1 = [
        G_SHEET1_HEADERS,
        Array(G_SHEET1_HEADERS.length).fill(null),
        ...item.gRows.map((r) => r.map((v) => (v === '' ? null : v))),
      ];
      const ws1 = ExcelLib.utils.aoa_to_sheet(aoa1);

      for (let c = 0; c < G_SHEET1_HEADERS.length; c++) {
        const hRef = ExcelLib.utils.encode_cell({ r: 0, c });
        if (ws1[hRef]) ws1[hRef].s = headerStyle;

        ws1[ExcelLib.utils.encode_cell({ r: 1, c })] = {
          v: '',
          t: 's',
          s: redBlankStyle,
        };

        for (let r = 2; r < aoa1.length; r++) {
          const dRef = ExcelLib.utils.encode_cell({ r, c });
          if (!ws1[dRef]) ws1[dRef] = { v: '', t: 's' };
          ws1[dRef].s = {
            ...dataStyle,
            alignment:
              c === 19 || c === 21
                ? { horizontal: 'right', vertical: 'center' }
                : c === 15 || c === 16 || c === 20 || c === 22
                ? { horizontal: 'center', vertical: 'center' }
                : { horizontal: 'left', vertical: 'center' },
          };
        }
      }

      ws1['!cols'] = G_SHEET1_HEADERS.map((h, c) => {
        let maxW = h.length + 3;
        for (let r = 2; r < aoa1.length; r++) {
          const val = aoa1[r][c];
          if (val !== null && val !== undefined) {
            maxW = Math.max(maxW, String(val).length + 3);
          }
        }
        return { wch: Math.max(maxW, 12) };
      });
      ExcelLib.utils.book_append_sheet(wb, ws1, 'Sheet1');

      const aoa2 = [
        G_SHEET2_HEADERS,
        Array(G_SHEET2_HEADERS.length).fill(null),
      ];
      const ws2 = ExcelLib.utils.aoa_to_sheet(aoa2);

      for (let c = 0; c < G_SHEET2_HEADERS.length; c++) {
        const hRef = ExcelLib.utils.encode_cell({ r: 0, c });
        if (ws2[hRef]) ws2[hRef].s = headerStyle;
        ws2[ExcelLib.utils.encode_cell({ r: 1, c })] = {
          v: '',
          t: 's',
          s: redBlankStyle,
        };
      }
      ws2['!cols'] = G_SHEET2_HEADERS.map((h) => ({
        wch: Math.max(h.length + 3, 14),
      }));
      ExcelLib.utils.book_append_sheet(wb, ws2, 'Sheet2');
    } else {
      const activeColIndices = item.buyerHeaders
        .map((_, idx) => idx)
        .filter((idx) => item.visibleBuyerCols[idx]);
      const headers = activeColIndices.map((idx) => item.buyerHeaders[idx]);
      const rows = item.buyerRows.map((r) =>
        activeColIndices.map((idx) => (r[idx] === '' ? null : r[idx]))
      );
      const aoa = [headers, Array(headers.length).fill(null), ...rows];
      const ws = ExcelLib.utils.aoa_to_sheet(aoa);

      for (let c = 0; c < headers.length; c++) {
        const hRef = ExcelLib.utils.encode_cell({ r: 0, c });
        if (ws[hRef]) ws[hRef].s = headerStyle;
        ws[ExcelLib.utils.encode_cell({ r: 1, c })] = {
          v: '',
          t: 's',
          s: redBlankStyle,
        };
        for (let r = 2; r < aoa.length; r++) {
          const dRef = ExcelLib.utils.encode_cell({ r, c });
          if (!ws[dRef]) ws[dRef] = { v: '', t: 's' };
          ws[dRef].s = dataStyle;
        }
      }
      ws['!cols'] = headers.map((h, c) => {
        let maxW = h.length + 4;
        rows.forEach((r) => {
          if (r[c] !== null && r[c] !== undefined) {
            maxW = Math.max(maxW, String(r[c]).length + 4);
          }
        });
        return { wch: Math.max(maxW, 13) };
      });
      ExcelLib.utils.book_append_sheet(
        wb,
        ws,
        item.itemType.slice(0, 31) || 'Sheet1'
      );
    }

    return wb;
  };

  const exportActiveItem = async () => {
    if (!currentItem) return;
    const ExcelLib = await loadStyledXlsx();
    const outName = `${currentItem.exportBaseName}.xlsx`;
    ExcelLib.writeFile(buildStyledWorkbookForItem(ExcelLib, currentItem), outName);
    addToast(
      `Exported ${outName}`,
      'Includes solid #FF0000 red Row 2 separator',
      'success'
    );
  };

  const exportAllItemsSeparate = async () => {
    if (parsedItems.length === 0) return;
    const ExcelLib = await loadStyledXlsx();
    parsedItems.forEach((item, idx) => {
      setTimeout(() => {
        ExcelLib.writeFile(
          buildStyledWorkbookForItem(ExcelLib, item),
          `${item.exportBaseName}.xlsx`
        );
      }, idx * 260);
    });
    addToast(
      `Downloading ${parsedItems.length} item file${
        parsedItems.length > 1 ? 's' : ''
      }`,
      'Each item exported as a styled .xlsx workbook',
      'success'
    );
  };

  const activeBuyerColIndices = useMemo(() => {
    if (!currentItem) return [];
    return currentItem.buyerHeaders
      .map((_, idx) => idx)
      .filter((idx) => currentItem.visibleBuyerCols[idx]);
  }, [currentItem]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased">
      {/* Full-Window Drag & Drop Overlay */}
      {globalDragOver && (
        <div className="fixed inset-0 z-50 bg-slate-950/75 backdrop-blur-xs flex items-center justify-center p-6 pointer-events-none">
          <div className="max-w-lg w-full bg-slate-900 border-2 border-dashed border-indigo-400 rounded-2xl p-10 text-center shadow-2xl">
            <div className="w-16 h-16 rounded-2xl bg-indigo-500/20 text-indigo-300 border border-indigo-400/30 flex items-center justify-center mx-auto mb-4">
              <FileSpreadsheet className="w-8 h-8" />
            </div>
            <h2 className="text-xl font-bold text-white tracking-tight">
              Drop Buyer Work Orders Anywhere
            </h2>
            <p className="text-sm text-slate-300 mt-1.5">
              Release <span className="font-mono text-indigo-300">.xls</span>,{' '}
              <span className="font-mono text-indigo-300">.xlsx</span>, or{' '}
              <span className="font-mono text-indigo-300">.csv</span> files to auto-extract &amp; split items
            </p>
          </div>
        </div>
      )}

      {/* Hidden Multi-File Input */}
      <input
        ref={fileInputRef}
        type="file"
        className="hidden"
        multiple
        accept=".xls,.xlsx,.csv"
        onChange={(e) => {
          if (e.target.files?.length) {
            handleFiles(e.target.files);
            e.target.value = '';
          }
        }}
      />

      <div className="max-w-[1600px] mx-auto px-4 sm:px-6 py-6 space-y-5">
        {/* Hero Header Card */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/new-horizon"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-200 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to New Horizon Automations
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center shrink-0">
                  <Layers className="w-5 h-5 text-indigo-300" />
                </div>
                <div>
                  <div className="flex flex-wrap items-center gap-2.5">
                    <h1 className="text-xl sm:text-2xl font-bold tracking-tight">
                      Trims &amp; Garments Work Order Automation
                    </h1>
                    <span className="inline-flex items-center gap-1.5 text-[11px] font-medium px-2.5 py-0.5 rounded-full bg-white/10 text-indigo-200 border border-white/15">
                      <span className="w-1.5 h-1.5 rounded-full bg-emerald-400" />
                      {parsedItems.length > 0
                        ? `${parsedItems.length} Item Tab${
                            parsedItems.length === 1 ? '' : 's'
                          } Ready`
                        : 'Engine Ready'}
                    </span>
                  </div>
                  <p className="text-xs sm:text-sm text-slate-300 mt-0.5">
                    Multi-Item Auto-Splitter (Drawstring, Elastic, Thread, Gum Tape) &bull; ERP G-Format &amp; Dynamic Columns
                  </p>
                </div>
              </div>
            </div>

            {/* Action Buttons */}
            <div className="flex flex-wrap items-center gap-2.5">
              {loadedFiles.length > 0 && (
                <button
                  type="button"
                  onClick={clearWorkspace}
                  className="inline-flex items-center gap-1.5 px-3 py-2 text-xs font-medium text-slate-200 hover:text-white bg-white/10 hover:bg-white/20 border border-white/15 rounded-xl transition cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>Clear Workspace</span>
                </button>
              )}

              <button
                type="button"
                onClick={exportActiveItem}
                disabled={parsedItems.length === 0}
                className={`inline-flex items-center gap-1.5 px-3.5 py-2 text-xs font-semibold rounded-xl transition ${
                  parsedItems.length > 0
                    ? 'bg-indigo-600 hover:bg-indigo-700 text-white shadow-xs cursor-pointer'
                    : 'bg-white/10 text-slate-400 border border-white/10 cursor-not-allowed'
                }`}
              >
                <Download className="w-3.5 h-3.5" />
                <span>
                  {currentItem
                    ? `Export ${currentItem.exportBaseName}.xlsx`
                    : 'Export Active (.xlsx)'}
                </span>
              </button>

              <button
                type="button"
                onClick={exportAllItemsSeparate}
                disabled={parsedItems.length === 0}
                className={`inline-flex items-center gap-1.5 px-4 py-2 text-xs font-semibold rounded-xl transition ${
                  parsedItems.length > 0
                    ? 'bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs cursor-pointer'
                    : 'bg-emerald-600/25 text-emerald-200/40 border border-emerald-500/20 cursor-not-allowed'
                }`}
              >
                <FileCheck2 className="w-3.5 h-3.5" />
                <span>
                  {parsedItems.length > 1
                    ? `Export All (${parsedItems.length})`
                    : currentItem
                    ? `Export ${currentItem.exportBaseName}.xlsx`
                    : 'Export All Items (.xlsx)'}
                </span>
                {parsedItems.length > 0 && (
                  <span className="font-mono text-[11px] px-1.5 py-0.2 rounded bg-emerald-800/80 text-emerald-100">
                    {parsedItems.length}
                  </span>
                )}
              </button>
            </div>
          </div>
        </div>

        {/* STATE 1: Initial Empty-State Hero Dropzone */}
        {loadedFiles.length === 0 && (
          <section className="bg-white rounded-2xl border border-slate-200/90 p-6 sm:p-10 shadow-xs">
            <div className="max-w-3xl mx-auto">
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
                className="group border-2 border-dashed border-slate-300 hover:border-indigo-500 bg-slate-50/70 hover:bg-indigo-50/35 rounded-2xl p-8 sm:p-12 text-center cursor-pointer transition-all duration-200"
              >
                <div className="w-14 h-14 rounded-2xl bg-indigo-50 text-indigo-600 group-hover:bg-indigo-600 group-hover:text-white border border-indigo-100 flex items-center justify-center mx-auto mb-4 shadow-2xs transition-colors">
                  <UploadCloud className="w-7 h-7" />
                </div>
                <h2 className="text-lg sm:text-xl font-bold text-slate-900 tracking-tight">
                  Upload Buyer Trims Work Order Files
                </h2>
                <p className="text-xs sm:text-sm text-slate-500 max-w-xl mx-auto mt-2 leading-relaxed">
                  Drag and drop single or multiple{' '}
                  <span className="font-mono font-semibold text-slate-700">.xls</span>,{' '}
                  <span className="font-mono font-semibold text-slate-700">.xlsx</span>, or{' '}
                  <span className="font-mono font-semibold text-slate-700">.csv</span>{' '}
                  workbooks anywhere on this window, or click to browse.
                </p>
                <div className="mt-5">
                  <span className="inline-flex items-center gap-2 px-5 py-2.5 text-xs font-semibold text-white bg-indigo-600 group-hover:bg-indigo-700 rounded-xl shadow-xs transition">
                    <FolderOpen className="w-4 h-4" />
                    <span>Select Work Order Files</span>
                  </span>
                </div>

                {/* Supported Engines Capability Strip */}
                <div className="mt-8 pt-6 border-t border-slate-200/80 grid grid-cols-2 sm:grid-cols-4 gap-3 text-left">
                  <div className="bg-white border border-slate-200/90 rounded-xl p-3">
                    <div className="flex items-center gap-1.5 text-xs font-semibold text-indigo-700">
                      <Scissors className="w-3.5 h-3.5" />
                      <span>Drawstring Matrix</span>
                    </div>
                    <p className="text-[11px] text-slate-500 mt-1">
                      Auto-unpivots sizes &amp; cm lengths into PC rows
                    </p>
                  </div>
                  <div className="bg-white border border-slate-200/90 rounded-xl p-3">
                    <div className="flex items-center gap-1.5 text-xs font-semibold text-amber-700">
                      <MoveHorizontal className="w-3.5 h-3.5" />
                      <span>Elastic Bookings</span>
                    </div>
                    <p className="text-[11px] text-slate-500 mt-1">
                      Maps 4cm / 2cm 1200 Dnr &amp; yard pricing
                    </p>
                  </div>
                  <div className="bg-white border border-slate-200/90 rounded-xl p-3">
                    <div className="flex items-center gap-1.5 text-xs font-semibold text-purple-700">
                      <Disc className="w-3.5 h-3.5" />
                      <span>Sewing Thread</span>
                    </div>
                    <p className="text-[11px] text-slate-500 mt-1">
                      Forward-fills PO &amp; 50/2 count to cones
                    </p>
                  </div>
                  <div className="bg-white border border-slate-200/90 rounded-xl p-3">
                    <div className="flex items-center gap-1.5 text-xs font-semibold text-emerald-700">
                      <Package className="w-3.5 h-3.5" />
                      <span>Gum Tape &amp; Multi-Item</span>
                    </div>
                    <p className="text-[11px] text-slate-500 mt-1">
                      Auto-splits multi-section sheets + Red Row 2
                    </p>
                  </div>
                </div>
              </div>
            </div>
          </section>
        )}

        {/* STATE 2: Compact Top Control Strip */}
        {loadedFiles.length > 0 && (
          <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs px-4 py-3 flex flex-wrap items-center justify-between gap-3">
            <div className="flex flex-wrap items-center gap-2.5 min-w-0">
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-semibold text-indigo-700 bg-indigo-50 hover:bg-indigo-100 border border-indigo-200 rounded-xl transition cursor-pointer shrink-0"
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Add More Files</span>
              </button>

              <div className="h-5 w-px bg-slate-200 hidden sm:block" />

              <div className="flex flex-wrap items-center gap-1.5">
                {loadedFiles.map((f) => (
                  <span
                    key={f.id}
                    className="inline-flex items-center gap-2 px-2.5 py-1 rounded-xl text-xs font-medium bg-slate-50 text-slate-800 border border-slate-200/90"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                    <span className="truncate max-w-[200px]" title={f.name}>
                      {f.name}
                    </span>
                    <span className="font-mono text-[10px] text-slate-400">
                      {formatFileSize(f.size)}
                    </span>
                    <button
                      type="button"
                      onClick={() => removeFile(f.id)}
                      className="text-slate-400 hover:text-rose-600 p-0.5 rounded transition cursor-pointer"
                      title="Remove file"
                    >
                      <X className="w-3 h-3" />
                    </button>
                  </span>
                ))}
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-3 shrink-0">
              <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-700 bg-slate-50 border border-slate-200 px-2.5 py-1.5 rounded-xl cursor-pointer select-none hover:bg-slate-100/80 transition">
                <input
                  type="checkbox"
                  checked={includeZero}
                  onChange={(e) => handleToggleIncludeZero(e.target.checked)}
                  className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                />
                <span>Include 0-Qty Sizes</span>
              </label>

              <div
                className="inline-flex p-0.5 bg-slate-100 border border-slate-200 rounded-xl"
                role="group"
              >
                <button
                  type="button"
                  onClick={() => {
                    setOutputMode('gformat');
                    setShowColumnsDrawer(false);
                  }}
                  className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition cursor-pointer ${
                    outputMode === 'gformat'
                      ? 'bg-white text-indigo-700 shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  G-Format (Auto Mapped)
                </button>
                <button
                  type="button"
                  onClick={() => setOutputMode('buyer')}
                  className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition cursor-pointer ${
                    outputMode === 'buyer'
                      ? 'bg-white text-indigo-700 shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Buyer Columns (Auto)
                </button>
              </div>
            </div>
          </section>
        )}

        {/* Active Spreadsheet Workspace */}
        {currentItem && (
          <div className="space-y-4">
            {/* Executive KPI & QC Verification Strip */}
            <section className="grid grid-cols-2 lg:grid-cols-4 gap-3.5">
              <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs flex items-start justify-between">
                <div>
                  <p className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                    Item Tabs / Workbooks
                  </p>
                  <p className="text-2xl font-bold text-slate-900 mt-1 font-mono tabular-nums">
                    {parsedItems.length}
                  </p>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    {loadedFiles.length} workbook
                    {loadedFiles.length === 1 ? '' : 's'} loaded
                  </p>
                </div>
                <div className="w-8 h-8 rounded-xl bg-slate-100 text-slate-600 flex items-center justify-center">
                  <FolderKanban className="w-4 h-4" />
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs flex items-start justify-between">
                <div>
                  <p className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                    Breakdown Line Items
                  </p>
                  <p className="text-2xl font-bold text-indigo-600 mt-1 font-mono tabular-nums">
                    {currentItem.gRows.length.toLocaleString()}
                  </p>
                  <p className="text-[11px] text-slate-500 mt-0.5 truncate max-w-[180px]">
                    PO / Ref: {currentItem.poNumber || '—'}
                  </p>
                </div>
                <div className="w-8 h-8 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center">
                  <ListOrdered className="w-4 h-4" />
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs flex items-start justify-between">
                <div>
                  <p className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                    Total Breakdown Qty
                  </p>
                  <p className="text-2xl font-bold text-emerald-600 mt-1 font-mono tabular-nums">
                    {kpiStats.totalQty.toLocaleString()}
                  </p>
                  <p className="text-[11px] text-slate-500 mt-0.5">
                    Unit: {kpiStats.baseUnit}
                  </p>
                </div>
                <div className="w-8 h-8 rounded-xl bg-emerald-50 text-emerald-600 flex items-center justify-center">
                  <PackageCheck className="w-4 h-4" />
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs flex items-start justify-between">
                <div>
                  <p className="text-[11px] font-semibold uppercase tracking-wider text-slate-400">
                    Estimated Order Value
                  </p>
                  <p className="text-2xl font-bold text-slate-900 mt-1 font-mono tabular-nums">
                    $
                    {kpiStats.totalVal.toLocaleString(undefined, {
                      minimumFractionDigits: 2,
                      maximumFractionDigits: 2,
                    })}
                  </p>
                  <p className="text-[11px] text-slate-500 mt-0.5 truncate max-w-[180px]">
                    Item: {currentItem.itemType}
                  </p>
                </div>
                <div className="w-8 h-8 rounded-xl bg-amber-50 text-amber-600 flex items-center justify-center">
                  <BadgeDollarSign className="w-4 h-4" />
                </div>
              </div>
            </section>

            {/* Live Color / Variant QC Pill Bar */}
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs px-4 py-2.5 flex flex-wrap items-center justify-between gap-2">
              <div className="flex flex-wrap items-center gap-2">
                <span className="inline-flex items-center gap-1.5 text-[11px] font-bold uppercase tracking-wider text-slate-500 mr-1">
                  <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600" />
                  <span>QC Subtotals:</span>
                </span>
                <div className="flex flex-wrap items-center gap-1.5">
                  {kpiStats.colorTotals.map(([colorName, qty]) => {
                    const hex = getColorSwatchHex(colorName);
                    const isSelected = activeColorFilter === colorName;
                    return (
                      <button
                        key={colorName}
                        type="button"
                        onClick={() =>
                          setActiveColorFilter((prev) =>
                            prev === colorName ? '' : colorName
                          )
                        }
                        title={`Click to filter grid by ${colorName}`}
                        className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-xl text-xs font-medium border transition cursor-pointer ${
                          isSelected
                            ? 'bg-indigo-600 text-white border-indigo-600 shadow-2xs'
                            : 'bg-slate-50 hover:bg-slate-100 text-slate-700 border-slate-200'
                        }`}
                      >
                        <span
                          className={`w-2.5 h-2.5 rounded-full border shrink-0 ${
                            isSelected ? 'border-white/70' : 'border-slate-400/50'
                          }`}
                          style={{ backgroundColor: hex }}
                        />
                        <span>{colorName}:</span>
                        <span
                          className={`font-mono font-bold tabular-nums ${
                            isSelected ? 'text-white' : 'text-slate-900'
                          }`}
                        >
                          {qty.toLocaleString()}
                        </span>
                      </button>
                    );
                  })}
                </div>
              </div>

              {activeColorFilter && (
                <button
                  type="button"
                  onClick={() => setActiveColorFilter('')}
                  className="text-xs font-semibold text-indigo-600 hover:text-indigo-800 cursor-pointer"
                >
                  Reset Filter
                </button>
              )}
            </section>

            {/* Main Spreadsheet Card */}
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
              {/* Folder-Style Item Tabs & Grid Controls */}
              <div className="bg-slate-50 border-b border-slate-200 px-4 pt-2.5 flex flex-wrap items-center justify-between gap-3">
                <div className="flex items-center gap-1.5 overflow-x-auto">
                  {parsedItems.map((item, idx) => {
                    const isActive = idx === activeTabIndex;
                    const badgeStyle =
                      item.itemType === 'Elastic'
                        ? 'bg-amber-100 text-amber-800 border-amber-200'
                        : item.itemType === 'Drawstring'
                        ? 'bg-indigo-100 text-indigo-800 border-indigo-200'
                        : item.itemType === 'Sewing Thread'
                        ? 'bg-purple-100 text-purple-800 border-purple-200'
                        : 'bg-emerald-100 text-emerald-800 border-emerald-200';

                    return (
                      <button
                        key={item.id}
                        type="button"
                        onClick={() => {
                          setActiveTabIndex(idx);
                          setActiveColorFilter('');
                        }}
                        className={`px-3.5 py-2 text-xs font-semibold rounded-t-xl border-t border-x transition flex items-center gap-2 whitespace-nowrap cursor-pointer ${
                          isActive
                            ? 'bg-white text-slate-900 border-slate-200 -mb-px shadow-2xs'
                            : 'bg-slate-100/80 text-slate-600 border-transparent hover:bg-slate-200/70'
                        }`}
                      >
                        <span
                          className={`px-1.5 py-0.5 text-[10px] font-bold rounded border ${badgeStyle}`}
                        >
                          {item.itemType}
                        </span>
                        <span>{item.tabLabel}</span>
                        <span
                          className={`font-mono text-[11px] px-1.5 py-0.2 rounded ${
                            isActive
                              ? 'bg-slate-100 text-slate-700'
                              : 'text-slate-400'
                          }`}
                        >
                          {item.gRows.length}
                        </span>
                      </button>
                    );
                  })}
                </div>

                <div className="flex flex-wrap items-center gap-2 pb-2">
                  {/* Live Search / Filter */}
                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-2.5 top-2" />
                    <input
                      type="text"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Search color, size, style, PO..."
                      className="pl-8 pr-7 py-1 text-xs bg-white border border-slate-200 rounded-xl focus:outline-none focus:ring-2 focus:ring-indigo-500/30 w-48 sm:w-56"
                    />
                    {searchQuery && (
                      <button
                        type="button"
                        onClick={() => setSearchQuery('')}
                        className="absolute right-2 top-1.5 text-slate-400 hover:text-slate-600 cursor-pointer"
                      >
                        <X className="w-3.5 h-3.5" />
                      </button>
                    )}
                  </div>

                  {/* G-Format Column Focus Toggle */}
                  {outputMode === 'gformat' && (
                    <div className="inline-flex p-0.5 bg-slate-200/80 border border-slate-300/80 rounded-xl">
                      <button
                        type="button"
                        onClick={() => setGColumnFocus('active')}
                        title="Hide empty metadata columns in preview (All 23 columns still export)"
                        className={`px-2.5 py-1 rounded-lg text-[11px] font-semibold transition cursor-pointer ${
                          gColumnFocus === 'active'
                            ? 'bg-white text-slate-900 shadow-2xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Active ERP Cols
                      </button>
                      <button
                        type="button"
                        onClick={() => setGColumnFocus('all')}
                        className={`px-2.5 py-1 rounded-lg text-[11px] font-semibold transition cursor-pointer ${
                          gColumnFocus === 'all'
                            ? 'bg-white text-slate-900 shadow-2xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        All 23 Cols
                      </button>
                    </div>
                  )}

                  {/* Buyer Columns Popover Button */}
                  {outputMode === 'buyer' && (
                    <button
                      type="button"
                      onClick={() => setShowColumnsDrawer((v) => !v)}
                      className="inline-flex items-center gap-1.5 px-2.5 py-1.5 text-xs font-medium bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-xl transition cursor-pointer"
                    >
                      <Columns3 className="w-3.5 h-3.5 text-indigo-600" />
                      <span>Columns</span>
                    </button>
                  )}

                  <button
                    type="button"
                    onClick={addNewBlankRow}
                    className="inline-flex items-center gap-1 px-2.5 py-1.5 text-xs font-semibold bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 rounded-xl transition cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5 text-slate-600" />
                    <span>Add Row</span>
                  </button>
                </div>
              </div>

              {/* Quick-Fill Toolbar (G-Format Mode) */}
              {outputMode === 'gformat' && (
                <div className="bg-indigo-50/55 border-b border-indigo-100 px-4 py-2.5 flex flex-wrap items-center justify-between gap-2.5">
                  <div className="flex flex-wrap items-center gap-2">
                    <span className="inline-flex items-center gap-1.5 text-xs font-bold text-indigo-950 mr-1">
                      <Zap className="w-3.5 h-3.5 text-indigo-600" />
                      <span>Quick Fill:</span>
                    </span>
                    <input
                      type="text"
                      value={qfSampleNo}
                      onChange={(e) => setQfSampleNo(e.target.value)}
                      placeholder="SampleNo (e.g. ELA001341)"
                      className="px-2.5 py-1 text-xs bg-white border border-indigo-200 rounded-xl w-44 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 font-mono"
                    />
                    <input
                      type="text"
                      value={qfBase}
                      onChange={(e) => setQfBase(e.target.value)}
                      placeholder="Base (PC / yard / cone)"
                      className="px-2.5 py-1 text-xs bg-white border border-indigo-200 rounded-xl w-40 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 font-mono"
                    />
                    <input
                      type="text"
                      value={qfPrice}
                      onChange={(e) => setQfPrice(e.target.value)}
                      placeholder="Price (e.g. 0.115)"
                      className="px-2.5 py-1 text-xs bg-white border border-indigo-200 rounded-xl w-32 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 font-mono"
                    />
                    <input
                      type="text"
                      value={qfPriceUnit}
                      onChange={(e) => setQfPriceUnit(e.target.value)}
                      placeholder="Unit (/PC / /yard)"
                      className="px-2.5 py-1 text-xs bg-white border border-indigo-200 rounded-xl w-32 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 font-mono"
                    />
                    <button
                      type="button"
                      onClick={applyQuickFill}
                      className="px-3 py-1 text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white rounded-xl shadow-2xs transition cursor-pointer"
                    >
                      Apply to All Rows
                    </button>
                  </div>

                  <div
                    className="inline-flex items-center gap-1.5 text-[11px] font-medium text-red-700 bg-red-50 border border-red-200 px-2.5 py-1 rounded-xl select-none"
                    title="Row 2 is exported 100% blank with solid #FF0000 red background fill across every column"
                  >
                    <span className="w-2.5 h-2.5 rounded-xs bg-[#FF0000] inline-block border border-red-800" />
                    <span>
                      Row 2: Solid Red Blank (<span className="font-mono">#FF0000</span>)
                    </span>
                  </div>
                </div>
              )}

              {/* Buyer Columns Visibility Drawer */}
              {outputMode === 'buyer' && showColumnsDrawer && (
                <div className="bg-slate-50 border-b border-slate-200 px-4 py-3">
                  <div className="flex items-center justify-between mb-2">
                    <span className="text-xs font-bold text-slate-700">
                      Toggle Active Buyer Columns (Click any header in the grid to rename inline)
                    </span>
                    <button
                      type="button"
                      onClick={showAllBuyerColumns}
                      className="text-xs font-semibold text-indigo-600 hover:underline cursor-pointer"
                    >
                      Show All
                    </button>
                  </div>
                  <div className="flex flex-wrap gap-2">
                    {currentItem.buyerHeaders.map((h, cIdx) => (
                      <label
                        key={cIdx}
                        className="inline-flex items-center gap-1.5 px-2.5 py-1 rounded-xl text-xs bg-white border border-slate-200 cursor-pointer select-none hover:border-indigo-400 transition"
                      >
                        <input
                          type="checkbox"
                          checked={currentItem.visibleBuyerCols[cIdx]}
                          onChange={() => toggleBuyerCol(cIdx)}
                          className="rounded border-slate-300 text-indigo-600"
                        />
                        <span>{h}</span>
                      </label>
                    ))}
                  </div>
                </div>
              )}

              {/* High-Precision Spreadsheet Grid */}
              <div className="overflow-x-auto max-h-[580px]">
                {outputMode === 'gformat' ? (
                  <table className="w-full border-collapse text-left text-xs">
                    <thead className="bg-slate-50/95 sticky top-0 z-20 border-b border-slate-300 text-slate-700">
                      <tr>
                        <th className="px-2.5 py-2.5 text-center text-[11px] font-bold text-slate-400 border-r border-slate-200 w-12 sticky left-0 z-30 bg-slate-100">
                          Row
                        </th>
                        {visibleGCols.map((cIdx) => {
                          const h = G_SHEET1_HEADERS[cIdx];
                          const isHighlight = [
                            9, 10, 11, 12, 15, 16, 18, 19, 20, 21, 22,
                          ].includes(cIdx);
                          const isNum = cIdx === 19 || cIdx === 21;
                          return (
                            <th
                              key={cIdx}
                              className={`px-2.5 py-2.5 text-[11px] font-bold uppercase tracking-wider border-r border-slate-200 whitespace-nowrap ${
                                isHighlight
                                  ? 'bg-indigo-50/80 text-indigo-950'
                                  : 'text-slate-700'
                              } ${isNum ? 'text-right' : ''}`}
                            >
                              {h}
                            </th>
                          );
                        })}
                        <th className="px-2.5 py-2.5 text-center text-[11px] font-bold text-slate-400 w-12">
                          Del
                        </th>
                      </tr>
                    </thead>

                    <tbody className="divide-y divide-slate-100 bg-white">
                      {/* Mandatory Row 2: Solid #FF0000 Red Blank Row */}
                      <tr
                        className="bg-[#FF0000] h-6 select-none"
                        title="Row 2: Exported 100% blank with solid #FF0000 red background fill across every column"
                      >
                        <td className="text-center font-mono text-[10px] font-bold text-white bg-[#FF0000] border-r border-red-700 sticky left-0 z-10">
                          2
                        </td>
                        {visibleGCols.map((cIdx) => (
                          <td
                            key={cIdx}
                            className="bg-[#FF0000] border-r border-red-700 p-0"
                          />
                        ))}
                        <td className="bg-[#FF0000] p-0" />
                      </tr>

                      {filteredRowIndices.length === 0 ? (
                        <tr>
                          <td
                            colSpan={visibleGCols.length + 2}
                            className="py-12 text-center text-slate-400"
                          >
                            No breakdown rows match your active filter.
                          </td>
                        </tr>
                      ) : (
                        filteredRowIndices.map((rIdx, displayIdx) => {
                          const row = currentItem.gRows[rIdx];
                          return (
                            <tr
                              key={rIdx}
                              className="hover:bg-indigo-50/35 transition-colors"
                            >
                              <td className="px-2 py-1 text-center text-[11px] font-mono text-slate-400 border-r border-slate-200 bg-slate-50/80 sticky left-0 z-10">
                                {displayIdx + 3}
                              </td>
                              {visibleGCols.map((cIdx) => {
                                const val = row[cIdx] ?? '';
                                const isNum = cIdx === 19 || cIdx === 21;
                                const isColorCol = cIdx === 11;
                                const minW =
                                  cIdx === 18
                                    ? 'min-w-[205px]'
                                    : cIdx >= 9 && cIdx <= 12
                                    ? 'min-w-[110px]'
                                    : 'min-w-[82px]';

                                if (isColorCol) {
                                  const hex = getColorSwatchHex(val);
                                  return (
                                    <td
                                      key={cIdx}
                                      className={`px-1.5 py-1 border-r border-slate-100 ${minW}`}
                                    >
                                      <div className="flex items-center gap-1.5">
                                        <span
                                          className="w-2.5 h-2.5 rounded-full border border-slate-300 shrink-0"
                                          style={{ backgroundColor: hex }}
                                        />
                                        <input
                                          type="text"
                                          value={val}
                                          onChange={(e) =>
                                            updateGCell(rIdx, cIdx, e.target.value)
                                          }
                                          className="w-full bg-transparent hover:bg-white focus:bg-white border border-transparent hover:border-slate-300 focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 rounded-md px-1.5 py-1 font-mono text-xs text-slate-800 focus:outline-none"
                                        />
                                      </div>
                                    </td>
                                  );
                                }

                                return (
                                  <td
                                    key={cIdx}
                                    className={`px-1 py-1 border-r border-slate-100 ${minW}`}
                                  >
                                    <input
                                      type="text"
                                      value={val}
                                      onChange={(e) =>
                                        updateGCell(rIdx, cIdx, e.target.value)
                                      }
                                      className={`w-full bg-transparent hover:bg-white focus:bg-white border border-transparent hover:border-slate-300 focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 rounded-md px-1.5 py-1 font-mono text-xs tabular-nums focus:outline-none ${
                                        isNum
                                          ? 'text-right font-semibold text-slate-900'
                                          : 'text-slate-700'
                                      }`}
                                    />
                                  </td>
                                );
                              })}
                              <td className="px-1 py-1 text-center">
                                <button
                                  type="button"
                                  onClick={() => deleteRow(rIdx)}
                                  title="Delete row"
                                  className="text-slate-300 hover:text-rose-600 p-1 rounded transition cursor-pointer"
                                >
                                  <Trash2 className="w-3.5 h-3.5 mx-auto" />
                                </button>
                              </td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>

                    <tfoot className="bg-slate-100 sticky bottom-0 z-20 border-t-2 border-slate-300 font-semibold text-slate-900">
                      <tr>
                        <td className="px-2 py-2 text-center font-mono text-[10px] text-slate-500 border-r border-slate-200 bg-slate-100 sticky left-0 z-30">
                          SUM
                        </td>
                        {visibleGCols.map((cIdx, idx) => {
                          if (cIdx === 19) {
                            return (
                              <td
                                key={cIdx}
                                className="px-2.5 py-2 text-right font-mono text-xs font-bold text-indigo-700 border-r border-slate-200 tabular-nums"
                              >
                                {filteredQtySum.toLocaleString()}
                              </td>
                            );
                          }
                          if (idx === 0) {
                            return (
                              <td
                                key={cIdx}
                                className="px-2.5 py-2 text-xs text-slate-600 border-r border-slate-200"
                              >
                                Shown ({filteredRowIndices.length})
                              </td>
                            );
                          }
                          return (
                            <td
                              key={cIdx}
                              className="px-2.5 py-2 border-r border-slate-200"
                            />
                          );
                        })}
                        <td className="px-2 py-2" />
                      </tr>
                    </tfoot>
                  </table>
                ) : (
                  <table className="w-full border-collapse text-left text-xs">
                    <thead className="bg-slate-50/95 sticky top-0 z-20 border-b border-slate-300 text-slate-700">
                      <tr>
                        <th className="px-2.5 py-2.5 text-center text-[11px] font-bold text-slate-400 border-r border-slate-200 w-12 sticky left-0 z-30 bg-slate-100">
                          Row
                        </th>
                        {activeBuyerColIndices.map((cIdx) => (
                          <th
                            key={cIdx}
                            className="px-2 py-2 border-r border-slate-200 min-w-[120px]"
                          >
                            <input
                              type="text"
                              value={currentItem.buyerHeaders[cIdx]}
                              onChange={(e) =>
                                renameBuyerHeader(cIdx, e.target.value)
                              }
                              title="Click to rename column header"
                              className="w-full bg-transparent font-bold text-xs text-slate-800 px-1.5 py-0.5 rounded hover:bg-white focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                          </th>
                        ))}
                        <th className="px-2.5 py-2.5 text-center text-[11px] font-bold text-slate-400 w-12">
                          Del
                        </th>
                      </tr>
                    </thead>

                    <tbody className="divide-y divide-slate-100 bg-white">
                      <tr
                        className="bg-[#FF0000] h-6 select-none"
                        title="Row 2: Exported 100% blank with solid #FF0000 red background fill"
                      >
                        <td className="text-center font-mono text-[10px] font-bold text-white bg-[#FF0000] border-r border-red-700 sticky left-0 z-10">
                          2
                        </td>
                        {activeBuyerColIndices.map((cIdx) => (
                          <td
                            key={cIdx}
                            className="bg-[#FF0000] border-r border-red-700 p-0"
                          />
                        ))}
                        <td className="bg-[#FF0000] p-0" />
                      </tr>

                      {filteredRowIndices.length === 0 ? (
                        <tr>
                          <td
                            colSpan={activeBuyerColIndices.length + 2}
                            className="py-12 text-center text-slate-400"
                          >
                            No rows match your search filter.
                          </td>
                        </tr>
                      ) : (
                        filteredRowIndices.map((rIdx, displayIdx) => {
                          const row = currentItem.buyerRows[rIdx];
                          return (
                            <tr
                              key={rIdx}
                              className="hover:bg-indigo-50/35 transition-colors"
                            >
                              <td className="px-2 py-1 text-center text-[11px] font-mono text-slate-400 border-r border-slate-200 bg-slate-50/80 sticky left-0 z-10">
                                {displayIdx + 3}
                              </td>
                              {activeBuyerColIndices.map((cIdx) => (
                                <td
                                  key={cIdx}
                                  className="px-1 py-1 border-r border-slate-100"
                                >
                                  <input
                                    type="text"
                                    value={row[cIdx] ?? ''}
                                    onChange={(e) =>
                                      updateBuyerCell(rIdx, cIdx, e.target.value)
                                    }
                                    className="w-full bg-transparent hover:bg-white focus:bg-white border border-transparent hover:border-slate-300 focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 rounded-md px-1.5 py-1 font-mono text-xs text-slate-700 focus:outline-none"
                                  />
                                </td>
                              ))}
                              <td className="px-1 py-1 text-center">
                                <button
                                  type="button"
                                  onClick={() => deleteRow(rIdx)}
                                  title="Delete row"
                                  className="text-slate-300 hover:text-rose-600 p-1 rounded transition cursor-pointer"
                                >
                                  <Trash2 className="w-3.5 h-3.5 mx-auto" />
                                </button>
                              </td>
                            </tr>
                          );
                        })
                      )}
                    </tbody>

                    <tfoot className="bg-slate-100 sticky bottom-0 z-20 border-t-2 border-slate-300 font-semibold text-slate-900">
                      <tr>
                        <td className="px-2 py-2 text-center font-mono text-[10px] text-slate-500 border-r border-slate-200 bg-slate-100 sticky left-0 z-30">
                          SUM
                        </td>
                        <td
                          colSpan={activeBuyerColIndices.length + 1}
                          className="px-3 py-2 text-xs text-slate-600"
                        >
                          Showing {filteredRowIndices.length} row
                          {filteredRowIndices.length === 1 ? '' : 's'}
                        </td>
                      </tr>
                    </tfoot>
                  </table>
                )}
              </div>

              {/* Grid Status Footer */}
              <div className="bg-slate-50 border-t border-slate-200 px-4 py-2.5 flex flex-wrap items-center justify-between text-xs text-slate-500 gap-2">
                <div className="flex flex-wrap items-center gap-2.5">
                  <span>
                    Target Output:{' '}
                    <strong className="font-mono text-slate-800">
                      {currentItem.exportBaseName}.xlsx
                    </strong>
                  </span>
                  <span>&bull;</span>
                  <span>
                    Export Schema:{' '}
                    <strong className="text-slate-700">
                      {outputMode === 'gformat'
                        ? `Previewing ${visibleGCols.length}/23 cols • Exports Sheet1 (23 cols) + Sheet2 (21 cols)`
                        : `Dynamic Buyer Sheet (${activeBuyerColIndices.length} active columns)`}
                    </strong>
                  </span>
                </div>
                <div className="flex items-center gap-2">
                  <span className="inline-block w-3 h-3 bg-[#FF0000] rounded-xs border border-red-800" />
                  <span>
                    Row 1 = Headers &bull; Row 2 = Solid{' '}
                    <span className="font-mono font-semibold text-slate-700">
                      #FF0000
                    </span>{' '}
                    Red Blank &bull; Row 3+ = Data
                  </span>
                </div>
              </div>
            </section>
          </div>
        )}
      </div>

      {/* Toast Notification Stack */}
      {toasts.length > 0 && (
        <div className="fixed bottom-5 right-5 z-50 flex flex-col gap-2 pointer-events-none">
          {toasts.map((t) => {
            const borderClass =
              t.variant === 'success'
                ? 'border-emerald-500'
                : t.variant === 'warning'
                ? 'border-amber-500'
                : t.variant === 'error'
                ? 'border-rose-500'
                : 'border-indigo-500';
            return (
              <div
                key={t.id}
                className={`pointer-events-auto max-w-sm bg-slate-900 text-white border-l-4 ${borderClass} rounded-xl px-4 py-3 shadow-xl flex items-start gap-3`}
              >
                <div className="mt-0.5 shrink-0">
                  {t.variant === 'success' ? (
                    <CheckCircle2 className="w-4 h-4 text-emerald-400" />
                  ) : t.variant === 'warning' ? (
                    <AlertCircle className="w-4 h-4 text-amber-400" />
                  ) : t.variant === 'error' ? (
                    <XCircle className="w-4 h-4 text-rose-400" />
                  ) : (
                    <Sparkles className="w-4 h-4 text-indigo-400" />
                  )}
                </div>
                <div className="min-w-0">
                  <p className="text-xs font-semibold text-white">{t.title}</p>
                  {t.subtitle && (
                    <p className="text-[11px] text-slate-300 mt-0.5">
                      {t.subtitle}
                    </p>
                  )}
                </div>
              </div>
            );
          })}
        </div>
      )}
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/new-horizon-work-order'],
};