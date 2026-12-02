import React, { useState, useRef, useMemo, useEffect, useCallback } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  Layers,
  Upload,
  Plus,
  Download,
  X,
  FileSpreadsheet,
  SlidersHorizontal,
  Search,
  Trash2,
  RotateCcw,
  CheckCircle2,
  AlertCircle,
  Info,
  ChevronDown,
  ChevronUp,
} from 'lucide-react';

// =========================================================================
// 1. EXACT G-OFFSET.XLSX DEFAULT DEMO SCHEMA & GRID COLUMNS
// =========================================================================
const DEFAULT_DEMO_TEMPLATE = {
  name: 'Built-in G-offset.xlsx (23 Cols)',
  sheet1Headers: [
    'CompanyName', 'CustomerName', 'Production', 'BuyerName', 'BrandName',
    'ProductCategoryName', 'ProductSubCategoryName', 'CustomerReferenceNo',
    'SampleName', 'SampleNo', 'KeyEntry1', 'KeyEntry2', 'KeyEntry3',
    'KeyEntry4', 'KeyEntry5', 'KeyEntry6', 'KeyEntry7', 'KeyEntry8',
    'KeyEntry9', 'BreakDownQTY', 'Base', 'Price', 'Price',
  ],
  sheet1ColWidths: [
    31.43, 19.71, 38.14, 10.43, 13.71, 19.71, 22.86, 4.14, 8.86, 13.57,
    10.43, 13.71, 10, 13.57, 8.29, 15, 10.86, 15, 22.43, 11, 7.14, 10, 10,
  ],
  sheet2Headers: [
    'CompanyName', 'CustomerName', 'BuyerName', 'BrandName',
    'ProductCategoryName', 'ProductSubCategoryName', 'CustomerReferenceNo',
    'SampleName', 'Length', 'Height', 'Width', 'MesurmentUnit',
    'KeyEntryName1', 'KeyEntryName2', 'KeyEntryName3', 'KeyEntryName4',
    'KeyEntryName5', 'KeyEntryName6', 'KeyEntryName7', 'KeyEntryName8',
    'KeyEntryName9',
  ],
  sheet2ColWidths: [
    15, 15, 12, 12, 20, 22, 20, 14, 10, 10, 10, 14,
    15, 15, 15, 15, 15, 15, 15, 15, 15,
  ],
};

const GRID_COLUMNS = [
  { key: '__select', label: '', width: 38, align: 'center', alwaysShow: true },
  { key: '__index', label: '#', width: 44, align: 'center', alwaysShow: true },
  { key: 'fileName', label: 'File', width: 155, align: 'left', onlyAllFiles: true },
  { key: 'sourceSheet', label: 'Sheet Tab', width: 155, align: 'left', alwaysShow: true },
  { key: 'SampleNo', label: 'SampleNo (J)', width: 112, align: 'left', alwaysShow: true },
  { key: 'KeyEntry1', label: 'Style / KeyEntry1 (K)', width: 125, align: 'left', alwaysShow: true },
  { key: 'KeyEntry6', label: 'Size / KeyEntry6 (P)', width: 115, align: 'left', alwaysShow: true },
  { key: 'KeyEntry7', label: 'Zone / KeyEntry7 (Q)', width: 105, align: 'left', alwaysShow: true },
  { key: 'KeyEntry8', label: 'Barcode / KeyEntry8 (R)', width: 148, align: 'left', alwaysShow: true },
  { key: 'KeyEntry9', label: 'Item / KeyEntry9 (S)', width: 125, align: 'left', alwaysShow: true },
  { key: 'baseQty', label: 'Base Qty', width: 95, align: 'right', alwaysShow: true },
  { key: 'wastagePct', label: 'Wastage %', width: 92, align: 'right', alwaysShow: true },
  { key: 'wastageQty', label: 'Wastage Pcs', width: 100, align: 'right', alwaysShow: true },
  { key: 'finalQty', label: 'Final Qty (T)', width: 120, align: 'right', alwaysShow: true },
  { key: 'Base', label: 'Base (U)', width: 72, align: 'center', alwaysShow: true },
  { key: 'price', label: 'Price (V)', width: 92, align: 'right', alwaysShow: true },
  { key: 'priceUnit', label: 'Unit (W)', width: 84, align: 'center', alwaysShow: true },
  { key: 'totalAmount', label: 'Total Amount', width: 115, align: 'right', alwaysShow: true },
  // Extended G-offset ERP columns (A-I and L-O)
  { key: 'CompanyName', label: 'CompanyName (A)', width: 130, align: 'left', alwaysShow: false },
  { key: 'CustomerName', label: 'CustomerName (B)', width: 130, align: 'left', alwaysShow: false },
  { key: 'Production', label: 'Production (C)', width: 120, align: 'left', alwaysShow: false },
  { key: 'BuyerName', label: 'BuyerName (D)', width: 115, align: 'left', alwaysShow: false },
  { key: 'BrandName', label: 'BrandName (E)', width: 115, align: 'left', alwaysShow: false },
  { key: 'ProductCategoryName', label: 'ProductCategoryName (F)', width: 155, align: 'left', alwaysShow: false },
  { key: 'ProductSubCategoryName', label: 'ProductSubCategoryName (G)', width: 165, align: 'left', alwaysShow: false },
  { key: 'CustomerReferenceNo', label: 'CustomerReferenceNo (H)', width: 155, align: 'left', alwaysShow: false },
  { key: 'SampleName', label: 'SampleName (I)', width: 120, align: 'left', alwaysShow: false },
  { key: 'KeyEntry2', label: 'KeyEntry2 (L)', width: 105, align: 'left', alwaysShow: false },
  { key: 'KeyEntry3', label: 'KeyEntry3 (M)', width: 105, align: 'left', alwaysShow: false },
  { key: 'KeyEntry4', label: 'KeyEntry4 (N)', width: 105, align: 'left', alwaysShow: false },
  { key: 'KeyEntry5', label: 'KeyEntry5 (O)', width: 105, align: 'left', alwaysShow: false },
  { key: '__actions', label: 'Actions', width: 70, align: 'center', alwaysShow: true },
];

const BULK_META_FIELDS = [
  { key: 'CompanyName', placeholder: 'CompanyName' },
  { key: 'CustomerName', placeholder: 'CustomerName' },
  { key: 'Production', placeholder: 'Production' },
  { key: 'BuyerName', placeholder: 'BuyerName' },
  { key: 'BrandName', placeholder: 'BrandName' },
  { key: 'ProductCategoryName', placeholder: 'CategoryName' },
  { key: 'ProductSubCategoryName', placeholder: 'SubCategory' },
  { key: 'CustomerReferenceNo', placeholder: 'CustomerRefNo' },
  { key: 'SampleName', placeholder: 'SampleName' },
];

const WASTAGE_PRESETS = [0, 2, 3, 5, 7, 10];
const PRICE_UNITS = ['/DZ', '/PC', '/100', '/1000'];

// =========================================================================
// 2. PURE PARSING, WASTAGE MATH & EXPORT HELPERS (100% PRESERVED)
// =========================================================================
function formatBarcodeString(val) {
  if (val === null || val === undefined || val === '') return '';
  if (typeof val === 'number') return Math.round(val).toFixed(0);
  return String(val).trim().replace(/\.0$/, '');
}

function extractZoneFromText(text) {
  const m = String(text).match(/\b(CB\d+(?:[~-]\d+)?)\b/i);
  if (!m) return '';
  return m[1].toUpperCase().replace(/~/g, '-');
}

function cleanSheetFallbackName(sheetName) {
  return (
    String(sheetName)
      .replace(/价格牌|hangtag|说明/gi, '')
      .trim() || sheetName.trim()
  );
}

function detectHorizontalSizeColumns(rowStrings) {
  const cols = [];
  const sizeRegex =
    /^(XXS|XS|S|M|L|XL|XXL|2XL|3XL|4XL|5XL|ONESIZE|FREE|\d{2}(?:\/\d{2})?)(?:\([\d\/-]+\))?$/i;

  for (let idx = 0; idx < rowStrings.length; idx++) {
    const cell = rowStrings[idx];
    if (!cell) continue;

    if (
      /^(total|subtotal|合计|小计|总计|back\s*side|front\s*side|吊牌面|备注|remark)/i.test(
        cell
      )
    ) {
      if (cols.length >= 2) break;
      continue;
    }

    const compact = cell.replace(/\s+/g, '');
    if (sizeRegex.test(compact)) {
      cols.push({ colIdx: idx, sizeLabel: cell });
    }
  }
  return cols;
}

function buildExpandedSheetGrid(sheet) {
  if (!sheet || !sheet['!ref']) return [];
  const range = XLSX.utils.decode_range(sheet['!ref']);
  const rowCount = range.e.r + 1;
  const colCount = range.e.c + 1;

  const grid = Array.from({ length: rowCount }, () => Array(colCount).fill(''));

  for (let r = range.s.r; r <= range.e.r; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = sheet[addr];
      if (!cell) continue;
      if (cell.t === 'n' && cell.v >= 1e10 && Number.isInteger(cell.v)) {
        grid[r][c] = cell.v.toFixed(0);
      } else {
        grid[r][c] = cell.v !== undefined && cell.v !== null ? cell.v : '';
      }
    }
  }

  const merges = sheet['!merges'] || [];
  merges.forEach((m) => {
    const topLeftVal = grid[m.s.r]?.[m.s.c];
    if (topLeftVal !== '' && topLeftVal !== null && topLeftVal !== undefined) {
      for (let r = m.s.r; r <= m.e.r; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) {
          if (
            grid[r] &&
            (grid[r][c] === '' || grid[r][c] === null || grid[r][c] === undefined)
          ) {
            grid[r][c] = topLeftVal;
          }
        }
      }
    }
  });

  return grid;
}

function parseFlatTabularSheet(grid, sheetName, defaultZone, defaultOrder, startSeq) {
  const items = [];
  let headerIdx = -1;
  let colMap = {};

  for (let r = 0; r < Math.min(grid.length, 20); r++) {
    const lower = grid[r].map((c) => String(c ?? '').trim().toLowerCase());
    const qtyIdx = lower.findIndex((h) =>
      /^(qty|quantity|order\s*qty|pcs|breakdownqty|数量|订数)$/.test(h)
    );
    const sizeIdx = lower.findIndex((h) =>
      /^(size|keyentry6|keyentry4|尺码|码数)$/.test(h)
    );
    if (
      qtyIdx !== -1 &&
      (sizeIdx !== -1 ||
        lower.some((h) => /barcode|style|color|条码|款号|款式/.test(h)))
    ) {
      headerIdx = r;
      colMap = {
        qty: qtyIdx,
        size: sizeIdx,
        style: lower.findIndex((h) =>
          /^(style|color|keyentry1|order|款号|款式)$/.test(h)
        ),
        zone: lower.findIndex((h) =>
          /^(zone|region|po|keyentry7|keyentry3|区域)$/.test(h)
        ),
        barcode: lower.findIndex((h) =>
          /^(barcode|ean|upc|keyentry8|条形码|条码)$/.test(h)
        ),
      };
      break;
    }
  }

  if (headerIdx === -1) return items;

  let seq = startSeq;
  for (let r = headerIdx + 1; r < grid.length; r++) {
    const row = grid[r];
    const rawQty = row[colMap.qty];
    const qty =
      typeof rawQty === 'number'
        ? rawQty
        : parseFloat(String(rawQty ?? '').replace(/,/g, ''));
    if (isNaN(qty) || qty <= 0) continue;

    items.push({
      baseId: `base-${seq++}`,
      sourceSheet: sheetName,
      style:
        colMap.style !== -1 && row[colMap.style]
          ? String(row[colMap.style]).trim()
          : defaultOrder || 'STYLE-1',
      size:
        colMap.size !== -1 && row[colMap.size]
          ? String(row[colMap.size]).trim()
          : '',
      zone:
        colMap.zone !== -1 && row[colMap.zone]
          ? String(row[colMap.zone]).trim()
          : defaultZone,
      barcode:
        colMap.barcode !== -1 ? formatBarcodeString(row[colMap.barcode]) : '',
      baseQty: qty,
    });
  }
  return items;
}

function parseGenericMatrixFallback(
  grid,
  sheetName,
  defaultZone,
  defaultOrder,
  startSeq
) {
  const items = [];
  let seq = startSeq;

  for (let r = 0; r < grid.length; r++) {
    const rowStr = grid[r].map((c) => String(c ?? '').trim());
    const label = rowStr[0] || rowStr[1] || '';
    if (!label || /total|合计|小计|barcode|条码/i.test(label)) continue;

    for (let c = 1; c < grid[r].length; c++) {
      const val = grid[r][c];
      const num =
        typeof val === 'number'
          ? val
          : parseFloat(String(val ?? '').replace(/,/g, ''));
      if (!isNaN(num) && num > 0 && num < 1e9) {
        const colHeader =
          r > 0 ? String(grid[r - 1][c] ?? '').trim() : `Col-${c + 1}`;
        if (/total|合计|小计/i.test(colHeader)) continue;
        items.push({
          baseId: `base-${seq++}`,
          sourceSheet: sheetName,
          style: defaultOrder || label,
          size: colHeader || `Col-${c + 1}`,
          zone: defaultZone,
          barcode: '',
          baseQty: num,
        });
      }
    }
  }
  return items;
}

function parseMultiSheetWorkbook(workbook, fileName) {
  const baseItems = [];
  const detectedSheets = [];
  let itemSeq = 1;

  const fileOrderMatch = fileName.match(/\b(\d{5,8})\b/);
  const fallbackOrder = fileOrderMatch ? fileOrderMatch[1] : '';

  workbook.SheetNames.forEach((sheetName) => {
    const sheet = workbook.Sheets[sheetName];
    if (!sheet) return;

    const grid = buildExpandedSheetGrid(sheet);
    if (!grid || grid.length === 0) return;

    let extractedZone = '';
    let detectedOrder = fallbackOrder;

    for (let r = 0; r < Math.min(grid.length, 8); r++) {
      const rowText = grid[r].map((c) => String(c ?? '').trim()).join(' ');
      if (!extractedZone) {
        extractedZone = extractZoneFromText(rowText);
      }
      const ordMatch = rowText.match(/\b(\d{5,8})\b/);
      if (ordMatch && !detectedOrder) {
        detectedOrder = ordMatch[1];
      }
    }

    if (!extractedZone) {
      extractedZone =
        extractZoneFromText(sheetName) || cleanSheetFallbackName(sheetName);
    }

    let sheetItemCount = 0;
    let lastKnownStyle = '';

    // Strategy A: Block / Matrix Hangtag & Trims Booking Layout
    for (let r = 0; r < grid.length; r++) {
      const rowStr = grid[r].map((c) => String(c ?? '').trim());
      const sizeCols = detectHorizontalSizeColumns(rowStr);

      if (sizeCols.length >= 2) {
        const firstSizeCol = sizeCols[0].colIdx;
        let rowStyle = '';
        for (let c = 0; c < firstSizeCol; c++) {
          const cellVal = rowStr[c];
          if (!cellVal) continue;
          if (
            /^(款式|款号|style|article|item|对应条形码|条形码|barcode|数量|qty|quantity|total|合计|小计|备注|remark)$/i.test(
              cellVal
            )
          ) {
            continue;
          }
          rowStyle = cellVal.toUpperCase();
          break;
        }

        if (!rowStyle && r > 0) {
          const prevText = grid[r - 1]
            .map((c) => String(c ?? '').trim())
            .join(' ');
          const m = prevText.match(/\b(\d{4,8}-[A-Z0-9]{1,8})\b/i);
          if (m) rowStyle = m[1].toUpperCase();
        }

        if (rowStyle) {
          lastKnownStyle = rowStyle;
        }
        const effectiveStyle =
          rowStyle || lastKnownStyle || detectedOrder || 'STYLE-1';

        let barcodeRow = null;
        let qtyRow = null;

        for (let offset = 1; offset <= 12 && r + offset < grid.length; offset++) {
          const nextRow = grid[r + offset];
          const nextRowStr = nextRow.map((c) => String(c ?? '').trim());

          if (detectHorizontalSizeColumns(nextRowStr).length >= 2) break;

          const labelText = nextRowStr
            .slice(0, firstSizeCol)
            .join(' ')
            .toLowerCase();

          if (/\b(total|subtotal)\b|合计|小计|总计|备注|remark/i.test(labelText))
            continue;

          const hasBarcodeLabel = /barcode|条形码|条码|ean|upc/i.test(labelText);
          const barcodeMatches = sizeCols.filter((sc) =>
            /^\d{11,14}$/.test(formatBarcodeString(nextRow[sc.colIdx]))
          ).length;

          if ((hasBarcodeLabel || barcodeMatches >= 1) && !barcodeRow) {
            barcodeRow = nextRow;
            continue;
          }

          const hasQtyLabel = /qty|quantity|数量|pcs|订数|下单/i.test(labelText);
          const numericMatches = sizeCols.filter((sc) => {
            const v = nextRow[sc.colIdx];
            if (v === '' || v === null || v === undefined) return false;
            const num =
              typeof v === 'number'
                ? v
                : parseFloat(String(v).replace(/,/g, ''));
            return (
              !isNaN(num) &&
              num >= 0 &&
              !/^\d{11,14}$/.test(formatBarcodeString(v))
            );
          }).length;

          if ((hasQtyLabel || numericMatches >= 1) && !qtyRow) {
            qtyRow = nextRow;
          }

          if (barcodeRow && qtyRow) break;
        }

        if (qtyRow) {
          sizeCols.forEach((sc) => {
            const rawVal = qtyRow[sc.colIdx];
            const qty =
              typeof rawVal === 'number'
                ? rawVal
                : parseFloat(String(rawVal ?? '0').replace(/,/g, ''));

            if (!isNaN(qty) && qty > 0) {
              const barcode = barcodeRow
                ? formatBarcodeString(barcodeRow[sc.colIdx])
                : '';
              baseItems.push({
                baseId: `base-${itemSeq++}`,
                sourceSheet: sheetName,
                style: effectiveStyle,
                size: sc.sizeLabel,
                zone: extractedZone,
                barcode,
                baseQty: qty,
              });
              sheetItemCount++;
            }
          });
        }
      }
    }

    // Strategy B: Standard Tabular / Flat Sheet Layout
    if (sheetItemCount === 0) {
      const flatItems = parseFlatTabularSheet(
        grid,
        sheetName,
        extractedZone,
        detectedOrder,
        itemSeq
      );
      if (flatItems.length > 0) {
        flatItems.forEach((fi) => baseItems.push(fi));
        itemSeq += flatItems.length;
        sheetItemCount += flatItems.length;
      }
    }

    // Strategy C: Generic Numeric Matrix Fallback
    if (sheetItemCount === 0) {
      const fallbackItems = parseGenericMatrixFallback(
        grid,
        sheetName,
        extractedZone,
        detectedOrder,
        itemSeq
      );
      if (fallbackItems.length > 0) {
        fallbackItems.forEach((fb) => baseItems.push(fb));
        itemSeq += fallbackItems.length;
        sheetItemCount += fallbackItems.length;
      }
    }

    if (sheetItemCount > 0) {
      detectedSheets.push({
        name: sheetName,
        zone: extractedZone,
        baseCount: sheetItemCount,
      });
    }
  });

  return { baseItems, detectedSheets };
}

function computeWastageMath(baseQty, wastagePct, roundingMode) {
  const b = Math.max(0, Number(baseQty) || 0);
  const pct = Math.max(0, Number(wastagePct) || 0);
  if (pct === 0) return { wastageQty: 0, finalQty: b };

  const rawTotal = b * (1 + pct / 100);
  let finalQty = rawTotal;
  if (roundingMode === 'ceil') {
    finalQty = Math.ceil(rawTotal - 1e-9);
  } else if (roundingMode === 'round') {
    finalQty = Math.round(rawTotal);
  } else {
    finalQty = Number(rawTotal.toFixed(2));
  }
  const wastageQty = Number((finalQty - b).toFixed(2));
  return { wastageQty, finalQty };
}

function calcLineAmount(qty, price, priceUnit) {
  const q = Number(qty) || 0;
  const p = Number(price) || 0;
  if (q <= 0 || p === 0) return 0;
  switch (priceUnit) {
    case '/DZ':
      return (q / 12) * p;
    case '/100':
      return (q / 100) * p;
    case '/1000':
      return (q / 1000) * p;
    case '/PC':
    default:
      return q * p;
  }
}

function rebuildRowsForFile(fileRec) {
  const existingByKey = new Map();
  fileRec.rows.forEach((r) =>
    existingByKey.set(`${r.baseId}__${r.sampleRuleId}`, r)
  );

  const nextRows = [];
  let rowSeq = 1;

  fileRec.sampleRules.forEach((rule) => {
    if (!rule.active) return;

    fileRec.baseItems.forEach((item) => {
      const key = `${item.baseId}__${rule.id}`;
      const prev = existingByKey.get(key);

      const baseQty = prev && prev.customBaseQty ? prev.baseQty : item.baseQty;
      const wastagePct =
        prev && prev.customWastagePct ? prev.wastagePct : fileRec.wastagePct;
      const { wastageQty, finalQty } = computeWastageMath(
        baseQty,
        wastagePct,
        fileRec.roundingMode
      );
      const price = prev && prev.customPrice ? prev.price : rule.price;
      const priceUnit =
        prev && prev.customPriceUnit ? prev.priceUnit : rule.priceUnit;

      nextRows.push({
        rowId: prev ? prev.rowId : `${fileRec.fileId}-r-${rowSeq++}`,
        fileId: fileRec.fileId,
        fileName: fileRec.fileName,
        baseId: item.baseId,
        sampleRuleId: rule.id,
        sourceSheet: prev ? prev.sourceSheet : item.sourceSheet,
        selected: prev ? prev.selected : false,
        customBaseQty: prev ? prev.customBaseQty : false,
        customWastagePct: prev ? prev.customWastagePct : false,
        customPrice: prev ? prev.customPrice : false,
        customPriceUnit: prev ? prev.customPriceUnit : false,
        CompanyName: prev ? prev.CompanyName : '',
        CustomerName: prev ? prev.CustomerName : '',
        Production: prev ? prev.Production : '',
        BuyerName: prev ? prev.BuyerName : '',
        BrandName: prev ? prev.BrandName : '',
        ProductCategoryName: prev ? prev.ProductCategoryName : '',
        ProductSubCategoryName: prev ? prev.ProductSubCategoryName : '',
        CustomerReferenceNo: prev ? prev.CustomerReferenceNo : '',
        SampleName: prev ? prev.SampleName : '',
        SampleNo: prev && prev.customSampleNo ? prev.SampleNo : rule.sampleNo,
        customSampleNo: prev ? prev.customSampleNo : false,
        KeyEntry1: prev ? prev.KeyEntry1 : item.style,
        KeyEntry2: prev ? prev.KeyEntry2 : '',
        KeyEntry3: prev ? prev.KeyEntry3 : '',
        KeyEntry4: prev ? prev.KeyEntry4 : '',
        KeyEntry5: prev ? prev.KeyEntry5 : '',
        KeyEntry6: prev ? prev.KeyEntry6 : item.size,
        KeyEntry7: prev ? prev.KeyEntry7 : item.zone,
        KeyEntry8: prev ? prev.KeyEntry8 : item.barcode,
        KeyEntry9: prev && prev.customItemName ? prev.KeyEntry9 : rule.itemName,
        customItemName: prev ? prev.customItemName : false,
        baseQty,
        wastagePct,
        wastageQty,
        finalQty,
        Base: prev ? prev.Base : rule.base,
        price,
        priceUnit,
        totalAmount: calcLineAmount(finalQty, price, priceUnit),
      });
    });
  });

  // Preserve manual rows
  fileRec.rows
    .filter((r) => r.isManual)
    .forEach((mr) => {
      const { wastageQty, finalQty } = computeWastageMath(
        mr.baseQty,
        mr.wastagePct,
        fileRec.roundingMode
      );
      nextRows.push({
        ...mr,
        wastageQty,
        finalQty,
        totalAmount: calcLineAmount(finalQty, mr.price, mr.priceUnit),
      });
    });

  return { ...fileRec, rows: nextRows };
}

function buildDynamicGOffsetBaseName(fileRec, specificSheetName = null) {
  if (!fileRec) return 'G-Offset (All Files)';
  if (fileRec.customOutputName && fileRec.customOutputName.trim()) {
    return fileRec.customOutputName.trim();
  }

  const rawFileName = String(fileRec.fileName || '').replace(/\.[^/.]+$/, '');
  const orderMatch =
    rawFileName.match(/\b(\d{4,10})\b/) ||
    (fileRec.rows[0]?.KeyEntry1 || '').match(/\b(\d{4,10})\b/);
  const orderNo = orderMatch ? orderMatch[1] : '';

  let bracketContent = '';
  if (specificSheetName && specificSheetName !== 'ALL') {
    const sheetObj = fileRec.sheets.find(
      (s) => s.sheetName === specificSheetName
    );
    const zone =
      sheetObj?.zone ||
      extractZoneFromText(specificSheetName) ||
      cleanSheetFallbackName(specificSheetName);
    const formattedZone = zone.replace(/^CB1-(\d+)$/i, 'CB-$1');
    bracketContent =
      orderNo && !formattedZone.includes(orderNo)
        ? `${orderNo} ${formattedZone}`
        : formattedZone || orderNo;
  } else {
    const cbMatch = rawFileName.match(/\b(CB\d+(?:[~-]\d+)?)\b/i);
    if (orderNo && cbMatch) {
      const normalizedCb = cbMatch[1]
        .toUpperCase()
        .replace(/^CB1-(\d+)$/, 'CB-$1')
        .replace(/~/g, '-');
      bracketContent = `${orderNo} ${normalizedCb}`;
    } else if (orderNo) {
      const zones = [
        ...new Set(
          fileRec.sheets
            .filter((s) => s.included)
            .map((s) => s.zone)
            .filter(Boolean)
        ),
      ];
      bracketContent =
        zones.length > 0 ? `${orderNo} ${zones.join(', ')}` : orderNo;
    } else {
      bracketContent = rawFileName.replace(/[_]+/g, ' ').trim();
    }
  }

  return bracketContent ? `G-Offset (${bracketContent})` : 'G-Offset';
}

function formatGPrefixFilename(fileStem, isWastage = false, extraSuffix = '') {
  const raw = String(fileStem || 'G-Offset')
    .replace(/\.[^/.]+$/, '')
    .replace(/[\\\/\?\*\[\]:]+/g, ' ')
    .trim();
  const baseName = /^G-Offset\b/i.test(raw)
    ? raw
    : /^G[-_]/i.test(raw)
    ? raw
    : `G-Offset (${raw})`;
  if (extraSuffix) {
    return `${baseName} ${extraSuffix}`.trim();
  }
  return isWastage ? `${baseName} Wastage` : baseName;
}

function cleanFileStem(name) {
  return String(name || 'Booking')
    .replace(/\.[^/.]+$/, '')
    .replace(/[\\\/\?\*\[\]:\s]+/g, '_');
}

function sanitizeTabName(raw, fallback) {
  const cleaned = String(raw || fallback)
    .replace(/[\\\/\?\*\[\]:]/g, '_')
    .trim();
  return cleaned.slice(0, 31) || fallback;
}

function formatNum(n) {
  if (Number.isInteger(n)) return n.toLocaleString('en-US');
  return n.toLocaleString('en-US', {
    minimumFractionDigits: 0,
    maximumFractionDigits: 2,
  });
}

function triggerDownloadBlob(content, filename, mimeType) {
  const blob = new Blob([content], { type: mimeType });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

// =========================================================================
// 3. NATIVE REACT COMPONENT: SumecHangtagAutomatorTool
// =========================================================================
export default function SumecHangtagAutomatorTool() {
  // Core Multi-File & Multi-Sheet State
  const [files, setFiles] = useState([]);
  const [activeFileTabId, setActiveFileTabId] = useState(null); // fileId or 'ALL_FILES'
  const [wastageScope, setWastageScope] = useState('ACTIVE_FILE'); // 'ACTIVE_FILE' | 'ALL_FILES'
  const [selectedSampleFilter, setSelectedSampleFilter] = useState('ALL');
  const [searchQuery, setSearchQuery] = useState('');
  const [showAll23Cols, setShowAll23Cols] = useState(false);

  // Demo Template Config
  const [demoTemplateConfig, setDemoTemplateConfig] = useState(
    DEFAULT_DEMO_TEMPLATE
  );

  // Column widths & table height
  const [columnWidths, setColumnWidths] = useState(() => {
    const initial = {};
    GRID_COLUMNS.forEach((c) => {
      initial[c.key] = c.width;
    });
    return initial;
  });
  const [tableHeight, setTableHeight] = useState(520);

  // UI Toggles & Bulk Metadata
  const [controlsOpen, setControlsOpen] = useState(true);
  const [erpHeaderOpen, setErpHeaderOpen] = useState(false);
  const [bulkMetaValues, setBulkMetaValues] = useState({});

  // Export Modal State
  const [exportModalOpen, setExportModalOpen] = useState(false);
  const [exportScope, setExportScope] = useState('ACTIVE_FILE');
  const [exportLayout, setExportLayout] = useState('combined');
  const [exportWastageMode, setExportWastageMode] = useState('extra');
  const [modalCustomFilename, setModalCustomFilename] = useState('');

  // Drag-and-drop highlight
  const [isDraggingMain, setIsDraggingMain] = useState(false);

  // Toast Notifications
  const [toasts, setToasts] = useState([]);

  // File input refs
  const mainFileInputRef = useRef(null);
  const topFileInputRef = useRef(null);
  const templateInputRef = useRef(null);

  const showToast = useCallback((message, type = 'info') => {
    const id = Date.now() + Math.random();
    setToasts((prev) => [...prev, { id, message, type }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3600);
  }, []);

  // =========================================================================
  // DERIVED ACTIVE FILE RECORD & HELPERS
  // =========================================================================
  const activeFile = useMemo(() => {
    if (files.length === 0) return null;
    if (activeFileTabId === 'ALL_FILES') return files[0];
    return files.find((f) => f.fileId === activeFileTabId) || files[0];
  }, [files, activeFileTabId]);

  const getIncludedRowsForFile = useCallback((fileRec) => {
    const includedSheets = new Set(
      fileRec.sheets.filter((s) => s.included).map((s) => s.sheetName)
    );
    return fileRec.rows.filter((r) => includedSheets.has(r.sourceSheet));
  }, []);

  const getIncludedRowsAcrossAllFiles = useCallback(() => {
    const out = [];
    files.forEach((f) => {
      out.push(...getIncludedRowsForFile(f));
    });
    return out;
  }, [files, getIncludedRowsForFile]);

  const hasAnyActiveWastage = useCallback(
    (fileRec) => {
      if (!fileRec) {
        return files.some(
          (f) =>
            Number(f.wastagePct) > 0 ||
            f.rows.some((r) => Number(r.wastagePct) > 0)
        );
      }
      return (
        Number(fileRec.wastagePct) > 0 ||
        fileRec.rows.some((r) => Number(r.wastagePct) > 0)
      );
    },
    [files]
  );

  // Base rows for the current tab before search/sample filters
  const baseTabRows = useMemo(() => {
    if (files.length === 0) return [];
    if (activeFileTabId === 'ALL_FILES') {
      return getIncludedRowsAcrossAllFiles();
    }
    if (!activeFile) return [];
    if (activeFile.activeSheetTab === 'ALL') {
      return activeFile.rows;
    }
    return activeFile.rows.filter(
      (r) => r.sourceSheet === activeFile.activeSheetTab
    );
  }, [
    files,
    activeFileTabId,
    activeFile,
    getIncludedRowsAcrossAllFiles,
  ]);

  // Filtered rows shown in the data grid
  const visibleRows = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return baseTabRows.filter((r) => {
      if (selectedSampleFilter !== 'ALL' && r.SampleNo !== selectedSampleFilter) {
        return false;
      }
      if (q) {
        const hay = `${r.fileName} ${r.sourceSheet} ${r.SampleNo} ${r.KeyEntry1} ${r.KeyEntry6} ${r.KeyEntry7} ${r.KeyEntry8} ${r.KeyEntry9}`.toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [baseTabRows, selectedSampleFilter, searchQuery]);

  // Sample filter options derived from baseTabRows
  const sampleFilterOptions = useMemo(() => {
    const map = new Map();
    baseTabRows.forEach((r) => {
      if (r.SampleNo) map.set(r.SampleNo, r.KeyEntry9 || '');
    });
    return Array.from(map.entries());
  }, [baseTabRows]);

  // Live KPIs
  const kpis = useMemo(() => {
    let sumBase = 0;
    let sumExtra = 0;
    let sumFinal = 0;
    let sumAmt = 0;
    visibleRows.forEach((r) => {
      sumBase += Number(r.baseQty) || 0;
      sumExtra += Number(r.wastageQty) || 0;
      sumFinal += Number(r.finalQty) || 0;
      sumAmt += Number(r.totalAmount) || 0;
    });
    return {
      visibleCount: visibleRows.length,
      sumBase,
      sumExtra,
      sumFinal,
      sumAmt,
    };
  }, [visibleRows]);

  // Checked rows count across all open files
  const checkedRowsCount = useMemo(() => {
    let count = 0;
    files.forEach((f) =>
      f.rows.forEach((r) => {
        if (r.selected) count++;
      })
    );
    return count;
  }, [files]);

  // Visible columns based on ALL_FILES mode & 23-col toggle
  const visibleGridColumns = useMemo(() => {
    const isAllFiles = activeFileTabId === 'ALL_FILES';
    return GRID_COLUMNS.filter((col) => {
      if (col.onlyAllFiles && !isAllFiles) return false;
      if (!col.alwaysShow && !col.onlyAllFiles && !showAll23Cols) return false;
      return true;
    });
  }, [activeFileTabId, showAll23Cols]);

  // Quick output name displayed in sub-tabs bar
  const currentQuickOutputName = useMemo(() => {
    if (!activeFile) return 'G-Offset (All Files)';
    return buildDynamicGOffsetBaseName(
      activeFile,
      activeFile.activeSheetTab !== 'ALL' ? activeFile.activeSheetTab : null
    );
  }, [activeFile]);

  // =========================================================================
  // FILE UPLOAD & PARSING HANDLERS
  // =========================================================================
  const createFileTabRecord = useCallback((fileName, baseItems, detectedSheets) => {
    const fileId =
      'file-' + Date.now() + '-' + Math.random().toString(36).slice(2, 6);
    const sampleRules = [
      {
        id: 'sr-1',
        active: true,
        sampleNo: 'OFF003054',
        itemName: 'Hang Tag',
        base: 'PC',
        price: 0,
        priceUnit: '/DZ',
      },
      {
        id: 'sr-2',
        active: true,
        sampleNo: 'OFF003055',
        itemName: 'Lock Pin',
        base: 'PC',
        price: 0,
        priceUnit: '/DZ',
      },
    ];

    const fileRecord = {
      fileId,
      fileName,
      customOutputName: '',
      wastagePct: 0,
      roundingMode: 'ceil',
      sheets: detectedSheets.map((s) => ({
        sheetName: s.name,
        zone: s.zone,
        baseCount: s.baseCount,
        included: true,
      })),
      activeSheetTab: detectedSheets[0]?.name || 'ALL',
      sampleRules,
      baseItems,
      rows: [],
    };

    return rebuildRowsForFile(fileRecord);
  }, []);

  const processMultipleFiles = useCallback(
    (fileList) => {
      fileList.forEach((file) => {
        const reader = new FileReader();
        reader.onload = (e) => {
          try {
            const data = new Uint8Array(e.target.result);
            const workbook = XLSX.read(data, { type: 'array' });
            const parsed = parseMultiSheetWorkbook(workbook, file.name);

            if (parsed.baseItems.length === 0) {
              showToast(
                `No valid booking rows found in "${file.name}".`,
                'error'
              );
              return;
            }

            const newFileTab = createFileTabRecord(
              file.name,
              parsed.baseItems,
              parsed.detectedSheets
            );
            setFiles((prev) => [...prev, newFileTab]);
            setActiveFileTabId(newFileTab.fileId);
            setSelectedSampleFilter('ALL');
            setSearchQuery('');

            showToast(
              `Loaded "${file.name}" (${newFileTab.sheets.length} sheet(s), ${newFileTab.rows.length} ERP rows).`,
              'success'
            );
          } catch (err) {
            showToast(
              `Failed to read "${file.name}": ${err.message || 'Invalid format'}`,
              'error'
            );
          }
        };
        reader.readAsArrayBuffer(file);
      });
    },
    [createFileTabRecord, showToast]
  );

  // Global drag-and-drop listener when workspace is open
  useEffect(() => {
    if (files.length === 0) return;
    const handleWindowDragOver = (e) => e.preventDefault();
    const handleWindowDrop = (e) => {
      e.preventDefault();
      const dropped = Array.from(e.dataTransfer?.files || []);
      if (dropped.length > 0) processMultipleFiles(dropped);
    };
    window.addEventListener('dragover', handleWindowDragOver);
    window.addEventListener('drop', handleWindowDrop);
    return () => {
      window.removeEventListener('dragover', handleWindowDragOver);
      window.removeEventListener('drop', handleWindowDrop);
    };
  }, [files.length, processMultipleFiles]);

  const handleFilesSelected = (event) => {
    const selected = Array.from(event.target.files || []);
    if (selected.length > 0) {
      processMultipleFiles(selected);
      event.target.value = '';
    }
  };

  const handleCustomDemoTemplateUpload = (event) => {
    const file = event.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array' });
        const s1 = wb.Sheets[wb.SheetNames[0]];
        if (!s1) throw new Error('Empty template workbook');
        const s1Grid = XLSX.utils.sheet_to_json(s1, { header: 1, defval: '' });

        setDemoTemplateConfig((prev) => {
          const next = { ...prev };
          if (s1Grid[0] && s1Grid[0].length >= 10) {
            next.name = file.name;
            next.sheet1Headers = s1Grid[0].map((h) => String(h ?? '').trim());
            if (s1['!cols']) {
              next.sheet1ColWidths = next.sheet1Headers.map(
                (_, idx) => s1['!cols'][idx]?.wch || 14
              );
            }
          }
          if (wb.SheetNames[1]) {
            const s2 = wb.Sheets[wb.SheetNames[1]];
            const s2Grid = XLSX.utils.sheet_to_json(s2, {
              header: 1,
              defval: '',
            });
            if (s2Grid[0] && s2Grid[0].length >= 5) {
              next.sheet2Headers = s2Grid[0].map((h) =>
                String(h ?? '').trim()
              );
            }
          }
          return next;
        });

        showToast(`Adopted custom demo template "${file.name}".`, 'success');
      } catch (err) {
        showToast(`Could not read template: ${err.message}`, 'error');
      }
    };
    reader.readAsArrayBuffer(file);
    event.target.value = '';
  };

  const downloadDemoBuyerExcelFile = () => {
    const wb = XLSX.utils.book_new();
    const instructionText =
      '关于条形码吊牌，双面印刷，有条形码的一面朝上，条形码吊牌分款分颜色分尺码不分区，不同款/颜色和尺码对应特定的条形号码，具体对应明细如下表。每件衣服包装都用穿针挂一张对应的条形码吊牌，在挂条形码吊牌前务必要核对衣服款式和尺码和对应的条形码号完全对应。\n' +
      'Bar code hangtags, printed on both sides, with the side of the bar code facing up, bar code tags are divided into colors and sizes, different types/colors and sizes correspond to specific bar numbers, the specific details are as follows. Each clothing package is hung with a corresponding bar code tag, before hanging the bar code tag be sure to check the clothing style and size and the corresponding bar code number exactly.';

    const exactMerges = [
      { s: { r: 0, c: 0 }, e: { r: 0, c: 7 } },
      { s: { r: 1, c: 0 }, e: { r: 1, c: 1 } },
      { s: { r: 1, c: 2 }, e: { r: 1, c: 7 } },
      { s: { r: 2, c: 1 }, e: { r: 2, c: 7 } },
      { s: { r: 4, c: 0 }, e: { r: 7, c: 0 } },
      { s: { r: 4, c: 1 }, e: { r: 7, c: 1 } },
      { s: { r: 4, c: 2 }, e: { r: 7, c: 2 } },
      { s: { r: 4, c: 3 }, e: { r: 7, c: 3 } },
      { s: { r: 4, c: 4 }, e: { r: 7, c: 4 } },
      { s: { r: 4, c: 5 }, e: { r: 7, c: 5 } },
      { s: { r: 4, c: 6 }, e: { r: 7, c: 6 } },
      { s: { r: 4, c: 7 }, e: { r: 7, c: 7 } },
      { s: { r: 11, c: 0 }, e: { r: 14, c: 0 } },
      { s: { r: 11, c: 1 }, e: { r: 14, c: 1 } },
      { s: { r: 11, c: 2 }, e: { r: 14, c: 2 } },
      { s: { r: 11, c: 3 }, e: { r: 14, c: 3 } },
      { s: { r: 11, c: 4 }, e: { r: 14, c: 4 } },
      { s: { r: 11, c: 5 }, e: { r: 14, c: 5 } },
      { s: { r: 11, c: 6 }, e: { r: 14, c: 6 } },
      { s: { r: 11, c: 7 }, e: { r: 14, c: 7 } },
    ];

    const aoa1 = [
      ['543405 CB1~8区 Hangtag说明', null, null, null, null, null, null, null],
      [null, null, instructionText, null, null, null, null, null],
      ['款式', '尺码', null, null, null, null, null, null],
      [
        '543405-A',
        null,
        'XS(32/34)',
        'S(36/38)',
        'M(40/42)',
        'L(44/46)',
        'BACK SIDE(吊牌面）',
        null,
      ],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [
        '对应条形码 \nBarcode',
        null,
        4054599838601,
        4054599838618,
        4054599838625,
        4054599838632,
        null,
        null,
      ],
      ['数量\nQuantity', null, 816, 3697, 6134, 3385, null, null],
      [
        '543405-B',
        null,
        'XS(32/34)',
        'S(36/38)',
        'M(40/42)',
        'L(44/46)',
        'BACK SIDE(吊牌面）',
        null,
      ],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [
        '对应条形码 \nBarcode',
        null,
        4054599838649,
        4054599838656,
        4054599838663,
        4054599838670,
        null,
        null,
      ],
      ['数量\nQuantity', null, 384, 2941, 5510, 2941, null, null],
    ];
    const ws1 = XLSX.utils.aoa_to_sheet(aoa1);
    [8, 15].forEach((rIdx) => {
      [2, 3, 4, 5].forEach((cIdx) => {
        const ref = XLSX.utils.encode_cell({ r: rIdx, c: cIdx });
        if (ws1[ref]) ws1[ref].z = '0';
      });
    });
    ws1['!merges'] = exactMerges;
    ws1['!cols'] = [
      { wch: 16 },
      { wch: 10 },
      { wch: 16 },
      { wch: 16 },
      { wch: 16 },
      { wch: 16 },
      { wch: 22 },
      { wch: 12 },
    ];
    ws1['!rows'] = [{ hpt: 24 }, { hpt: 78 }];
    XLSX.utils.book_append_sheet(wb, ws1, '价格牌Hangtag CB1-8');

    const aoa2 = [
      ['543405 CB10区 Hangtag说明', null, null, null, null, null, null, null],
      [null, null, instructionText, null, null, null, null, null],
      ['款式', '尺码', null, null, null, null, null, null],
      [
        '543405-A',
        null,
        'S(36/38)',
        'M(40/42)',
        'L(44/46)',
        'BACK SIDE(吊牌面）',
        null,
        null,
      ],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [
        '对应条形码 \nBarcode',
        null,
        4066628382269,
        4066628382276,
        4066628382283,
        null,
        null,
        null,
      ],
      ['数量\nQuantity', null, 270, 540, 270, null, null, 1080],
      [
        '543405-B',
        null,
        'S(36/38)',
        'M(40/42)',
        'L(44/46)',
        'BACK SIDE(吊牌面）',
        null,
        null,
      ],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [null, null, null, null, null, null, null, null],
      [
        '对应条形码 \nBarcode',
        null,
        4066628382290,
        4066628382306,
        4066628382313,
        null,
        null,
        null,
      ],
      ['数量\nQuantity', null, 270, 540, 270, null, null, 1080],
    ];
    const ws2 = XLSX.utils.aoa_to_sheet(aoa2);
    [8, 15].forEach((rIdx) => {
      [2, 3, 4].forEach((cIdx) => {
        const ref = XLSX.utils.encode_cell({ r: rIdx, c: cIdx });
        if (ws2[ref]) ws2[ref].z = '0';
      });
    });
    ws2['!merges'] = exactMerges;
    ws2['!cols'] = ws1['!cols'];
    ws2['!rows'] = ws1['!rows'];
    XLSX.utils.book_append_sheet(wb, ws2, '价格牌Hangtag CB10');

    const fileName = '543405 CB1-10 quantity-hangtag (3).xlsx';
    XLSX.writeFile(wb, fileName);
    showToast(`Downloaded demo buyer file "${fileName}".`, 'success');
  };

  // =========================================================================
  // TAB, WASTAGE, SAMPLE RULES & GRID MUTATION HANDLERS
  // =========================================================================
  const closeAllFiles = () => {
    setFiles([]);
    setActiveFileTabId(null);
    setSelectedSampleFilter('ALL');
    setSearchQuery('');
    setBulkMetaValues({});
    showToast('All file tabs closed.', 'info');
  };

  const closeFileTab = (e, fileId) => {
    e.stopPropagation();
    setFiles((prev) => {
      const idx = prev.findIndex((f) => f.fileId === fileId);
      if (idx === -1) return prev;
      const next = prev.filter((f) => f.fileId !== fileId);
      if (next.length === 0) {
        setActiveFileTabId(null);
        setSelectedSampleFilter('ALL');
        setSearchQuery('');
      } else if (
        activeFileTabId === fileId ||
        (activeFileTabId === 'ALL_FILES' && next.length < 2)
      ) {
        setActiveFileTabId(next[Math.max(0, idx - 1)].fileId);
      }
      return next;
    });
  };

  const handleQuickOutputNameChange = (val) => {
    if (!activeFile) return;
    const trimmed = val.trim();
    setFiles((prev) =>
      prev.map((f) =>
        f.fileId === activeFile.fileId ? { ...f, customOutputName: trimmed } : f
      )
    );
    setModalCustomFilename(trimmed);
  };

  const handleModalOutputNameChange = (val) => {
    const trimmed = val.trim();
    setModalCustomFilename(val);
    if (activeFile) {
      setFiles((prev) =>
        prev.map((f) =>
          f.fileId === activeFile.fileId
            ? { ...f, customOutputName: trimmed }
            : f
        )
      );
    }
  };

  const resetCustomOutputFilename = () => {
    if (activeFile) {
      const updated = { ...activeFile, customOutputName: '' };
      const defaultStem = buildDynamicGOffsetBaseName(
        updated,
        updated.activeSheetTab !== 'ALL' ? updated.activeSheetTab : null
      );
      setFiles((prev) =>
        prev.map((f) => (f.fileId === activeFile.fileId ? updated : f))
      );
      setModalCustomFilename(defaultStem);
    } else {
      setModalCustomFilename('G-Offset (All Files)');
    }
  };

  const handleWastagePercentInput = (rawVal) => {
    let pct = parseFloat(rawVal);
    if (isNaN(pct) || pct < 0) pct = 0;

    const applyToAll =
      wastageScope === 'ALL_FILES' || activeFileTabId === 'ALL_FILES';

    setFiles((prev) =>
      prev.map((f) => {
        if (!applyToAll && activeFile && f.fileId !== activeFile.fileId) {
          return f;
        }
        const updatedRows = f.rows.map((r) => ({
          ...r,
          customWastagePct: false,
          wastagePct: pct,
        }));
        return rebuildRowsForFile({
          ...f,
          wastagePct: pct,
          rows: updatedRows,
        });
      })
    );
  };

  const handleRoundingModeChange = (mode) => {
    const applyToAll =
      wastageScope === 'ALL_FILES' || activeFileTabId === 'ALL_FILES';

    setFiles((prev) =>
      prev.map((f) => {
        if (!applyToAll && activeFile && f.fileId !== activeFile.fileId) {
          return f;
        }
        return rebuildRowsForFile({ ...f, roundingMode: mode });
      })
    );
  };

  const handleBulkMetadataInput = (field, val) => {
    setBulkMetaValues((prev) => ({ ...prev, [field]: val }));
    const applyToAll =
      wastageScope === 'ALL_FILES' || activeFileTabId === 'ALL_FILES';

    setFiles((prev) =>
      prev.map((f) => {
        if (!applyToAll && activeFile && f.fileId !== activeFile.fileId) {
          return f;
        }
        return {
          ...f,
          rows: f.rows.map((r) => ({ ...r, [field]: val })),
        };
      })
    );
  };

  // Sample & Price Rules
  const addSampleItemRule = () => {
    if (!activeFile) return;
    setFiles((prev) =>
      prev.map((f) => {
        if (f.fileId !== activeFile.fileId) return f;
        const nextNum = 3054 + f.sampleRules.length;
        const nextRules = [
          ...f.sampleRules,
          {
            id: 'sr-' + Date.now(),
            active: true,
            sampleNo: `OFF00${nextNum}`,
            itemName: 'Care Label',
            base: 'PC',
            price: 0,
            priceUnit: '/DZ',
          },
        ];
        return rebuildRowsForFile({ ...f, sampleRules: nextRules });
      })
    );
  };

  const updateSampleRule = (ruleId, field, value) => {
    if (!activeFile) return;
    setFiles((prev) =>
      prev.map((f) => {
        if (f.fileId !== activeFile.fileId) return f;
        const nextRules = f.sampleRules.map((r) =>
          r.id === ruleId
            ? {
                ...r,
                [field]: field === 'price' ? parseFloat(value) || 0 : value,
              }
            : r
        );
        const nextRows = f.rows.map((r) => {
          if (r.sampleRuleId !== ruleId) return r;
          const patched = { ...r };
          if (field === 'sampleNo') patched.customSampleNo = false;
          if (field === 'itemName') patched.customItemName = false;
          if (field === 'price') patched.customPrice = false;
          if (field === 'priceUnit') patched.customPriceUnit = false;
          return patched;
        });
        return rebuildRowsForFile({
          ...f,
          sampleRules: nextRules,
          rows: nextRows,
        });
      })
    );
  };

  const deleteSampleRule = (ruleId) => {
    if (!activeFile) return;
    if (activeFile.sampleRules.length <= 1) {
      showToast('At least one sample rule must remain active.', 'error');
      return;
    }
    setFiles((prev) =>
      prev.map((f) => {
        if (f.fileId !== activeFile.fileId) return f;
        const nextRules = f.sampleRules.filter((r) => r.id !== ruleId);
        return rebuildRowsForFile({ ...f, sampleRules: nextRules });
      })
    );
  };

  // Sheet Sub-tab & Inclusion
  const switchSheetSubTab = (sheetName) => {
    if (!activeFile) return;
    setFiles((prev) =>
      prev.map((f) =>
        f.fileId === activeFile.fileId ? { ...f, activeSheetTab: sheetName } : f
      )
    );
  };

  const toggleSheetInclusion = (fileId, sheetName, checked) => {
    setFiles((prev) =>
      prev.map((f) => {
        if (f.fileId !== fileId) return f;
        return {
          ...f,
          sheets: f.sheets.map((s) =>
            s.sheetName === sheetName ? { ...s, included: checked } : s
          ),
        };
      })
    );
  };

  const setAllSheetsIncluded = (flag) => {
    const targetIds = new Set(
      (activeFileTabId === 'ALL_FILES' ? files : [activeFile].filter(Boolean)).map(
        (f) => f.fileId
      )
    );
    setFiles((prev) =>
      prev.map((f) =>
        targetIds.has(f.fileId)
          ? {
              ...f,
              sheets: f.sheets.map((s) => ({ ...s, included: flag })),
            }
          : f
      )
    );
  };

  // Cell Edits & Row Actions
  const handleCellEdit = (rowId, field, rawVal) => {
    setFiles((prev) =>
      prev.map((f) => {
        const idx = f.rows.findIndex((r) => r.rowId === rowId);
        if (idx === -1) return f;

        const row = { ...f.rows[idx] };
        if (field === 'baseQty') {
          row.baseQty = Math.max(0, parseFloat(rawVal) || 0);
          row.customBaseQty = true;
        } else if (field === 'wastagePct') {
          row.wastagePct = Math.max(0, parseFloat(rawVal) || 0);
          row.customWastagePct = true;
        } else if (field === 'price') {
          row.price = parseFloat(rawVal) || 0;
          row.customPrice = true;
        } else if (field === 'priceUnit') {
          row.priceUnit = rawVal;
          row.customPriceUnit = true;
        } else if (field === 'SampleNo') {
          row.SampleNo = rawVal;
          row.customSampleNo = true;
        } else if (field === 'KeyEntry9') {
          row.KeyEntry9 = rawVal;
          row.customItemName = true;
        } else {
          row[field] = rawVal;
        }

        const { wastageQty, finalQty } = computeWastageMath(
          row.baseQty,
          row.wastagePct,
          f.roundingMode
        );
        row.wastageQty = wastageQty;
        row.finalQty = finalQty;
        row.totalAmount = calcLineAmount(finalQty, row.price, row.priceUnit);

        const nextRows = [...f.rows];
        nextRows[idx] = row;
        return { ...f, rows: nextRows };
      })
    );
  };

  const addManualRow = () => {
    if (!activeFile) return;
    const defaultSheet =
      activeFile.activeSheetTab !== 'ALL'
        ? activeFile.activeSheetTab
        : activeFile.sheets[0]?.sheetName || 'Sheet1';
    const rule = activeFile.sampleRules[0] || {
      sampleNo: 'OFF003054',
      itemName: 'Hang Tag',
      base: 'PC',
      price: 0,
      priceUnit: '/DZ',
    };
    const baseQty = 100;
    const { wastageQty, finalQty } = computeWastageMath(
      baseQty,
      activeFile.wastagePct,
      activeFile.roundingMode
    );

    const newRow = {
      rowId: `${activeFile.fileId}-manual-${Date.now()}`,
      fileId: activeFile.fileId,
      fileName: activeFile.fileName,
      isManual: true,
      sourceSheet: defaultSheet,
      selected: false,
      CompanyName: '',
      CustomerName: '',
      Production: '',
      BuyerName: '',
      BrandName: '',
      ProductCategoryName: '',
      ProductSubCategoryName: '',
      CustomerReferenceNo: '',
      SampleName: '',
      SampleNo: rule.sampleNo,
      KeyEntry1: 'NEW-STYLE',
      KeyEntry2: '',
      KeyEntry3: '',
      KeyEntry4: '',
      KeyEntry5: '',
      KeyEntry6: 'M(40/42)',
      KeyEntry7: activeFile.sheets[0]?.zone || 'CB1-8',
      KeyEntry8: '',
      KeyEntry9: rule.itemName,
      baseQty,
      wastagePct: activeFile.wastagePct,
      wastageQty,
      finalQty,
      Base: rule.base,
      price: rule.price,
      priceUnit: rule.priceUnit,
      totalAmount: calcLineAmount(finalQty, rule.price, rule.priceUnit),
    };

    setFiles((prev) =>
      prev.map((f) =>
        f.fileId === activeFile.fileId
          ? { ...f, rows: [...f.rows, newRow] }
          : f
      )
    );
    showToast('Added new editable manual row.', 'success');
  };

  const toggleRowSelection = (rowId, checked) => {
    setFiles((prev) =>
      prev.map((f) => ({
        ...f,
        rows: f.rows.map((r) =>
          r.rowId === rowId ? { ...r, selected: checked } : r
        ),
      }))
    );
  };

  const toggleSelectAllVisible = (checked) => {
    const visibleIds = new Set(visibleRows.map((r) => r.rowId));
    setFiles((prev) =>
      prev.map((f) => ({
        ...f,
        rows: f.rows.map((r) =>
          visibleIds.has(r.rowId) ? { ...r, selected: checked } : r
        ),
      }))
    );
  };

  const deleteSingleRow = (rowId) => {
    setFiles((prev) =>
      prev.map((f) => ({
        ...f,
        rows: f.rows.filter((r) => r.rowId !== rowId),
      }))
    );
  };

  const deleteCheckedRows = () => {
    setFiles((prev) =>
      prev.map((f) => ({
        ...f,
        rows: f.rows.filter((r) => !r.selected),
      }))
    );
    showToast('Deleted selected rows.', 'info');
  };

  // =========================================================================
  // COLUMN WIDTH & TABLE HEIGHT DRAG RESIZERS
  // =========================================================================
  const startColumnResize = (event, colKey) => {
    event.preventDefault();
    event.stopPropagation();
    const startX = event.clientX;
    const startWidth = columnWidths[colKey] || 100;

    const onMouseMove = (e) => {
      const delta = e.clientX - startX;
      setColumnWidths((prev) => ({
        ...prev,
        [colKey]: Math.max(44, startWidth + delta),
      }));
    };

    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };

    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  const resetColumnWidths = () => {
    const reset = {};
    GRID_COLUMNS.forEach((c) => {
      reset[c.key] = c.width;
    });
    setColumnWidths(reset);
    showToast('Column widths reset to default.', 'info');
  };

  const startVerticalTableResize = (event) => {
    event.preventDefault();
    const startY = event.clientY;
    const startH = tableHeight;

    const onMouseMove = (e) => {
      const newH = Math.max(240, Math.min(1200, startH + (e.clientY - startY)));
      setTableHeight(newH);
    };

    const onMouseUp = () => {
      window.removeEventListener('mousemove', onMouseMove);
      window.removeEventListener('mouseup', onMouseUp);
    };

    window.addEventListener('mousemove', onMouseMove);
    window.addEventListener('mouseup', onMouseUp);
  };

  // =========================================================================
  // EXACT G-OFFSET.XLSX EXPORT ENGINE
  // =========================================================================
  const buildExactGOffsetSheet1 = (rows, qtyMode) => {
    const headers = demoTemplateConfig.sheet1Headers;
    const aoa = [
      [...headers],
      new Array(headers.length).fill(null), // Exact Blank Row 2 matching G-offset.xlsx
    ];

    rows.forEach((r) => {
      const parentFile =
        files.find((f) => f.fileId === r.fileId) || activeFile;
      const rounding = parentFile ? parentFile.roundingMode : 'ceil';
      const filePct = parentFile
        ? Math.max(0, Number(parentFile.wastagePct) || 0)
        : 0;
      const rowPct = Math.max(0, Number(r.wastagePct) || 0);
      const effectivePct = r.customWastagePct
        ? rowPct
        : filePct > 0
        ? filePct
        : rowPct;

      const baseVal = Math.max(0, Number(r.baseQty) || 0);
      const calc = computeWastageMath(baseVal, effectivePct, rounding);

      let qtyVal = baseVal;
      if (qtyMode === 'final') qtyVal = Number(calc.finalQty);
      else if (qtyMode === 'extra') qtyVal = Number(calc.wastageQty);

      // For any Wastage file ('extra' or 'final'), Price (Column V) is always fixed to 0
      const exportPriceVal = qtyMode === 'base' ? Number(r.price) || 0 : 0;

      aoa.push([
        r.CompanyName || null,
        r.CustomerName || null,
        r.Production || null,
        r.BuyerName || null,
        r.BrandName || null,
        r.ProductCategoryName || null,
        r.ProductSubCategoryName || null,
        r.CustomerReferenceNo || null,
        r.SampleName || null,
        r.SampleNo || '',
        r.KeyEntry1 || '',
        r.KeyEntry2 || null,
        r.KeyEntry3 || null,
        r.KeyEntry4 || null,
        r.KeyEntry5 || null,
        String(r.KeyEntry6 || ''),
        String(r.KeyEntry7 || ''),
        String(r.KeyEntry8 || ''),
        String(r.KeyEntry9 || ''),
        qtyVal,
        r.Base || 'PC',
        exportPriceVal,
        r.priceUnit || '/DZ',
      ]);
    });

    const ws = XLSX.utils.aoa_to_sheet(aoa);

    // Lock KeyEntry6 (col 15), KeyEntry7 (col 16), KeyEntry8 Barcode (col 17) as pure Text ('s')
    // and ensure BreakDownQTY (col 19) is explicitly stored as numeric ('n')
    for (let rIdx = 2; rIdx < aoa.length; rIdx++) {
      [15, 16, 17].forEach((cIdx) => {
        const ref = XLSX.utils.encode_cell({ r: rIdx, c: cIdx });
        if (ws[ref]) {
          ws[ref].t = 's';
          ws[ref].v = String(aoa[rIdx][cIdx] ?? '');
          ws[ref].z = '@';
        }
      });
      const qtyRef = XLSX.utils.encode_cell({ r: rIdx, c: 19 });
      if (ws[qtyRef]) {
        ws[qtyRef].t = 'n';
        ws[qtyRef].v = Number(aoa[rIdx][19]) || 0;
      }
    }

    ws['!cols'] = demoTemplateConfig.sheet1ColWidths.map((w) => ({ wch: w }));
    return ws;
  };

  const buildExactGOffsetSheet2 = () => {
    const headers2 = demoTemplateConfig.sheet2Headers;
    const aoa2 = [
      [...headers2],
      new Array(headers2.length).fill(null), // Blank Row 2 matching G-offset.xlsx Sheet2
    ];
    const ws2 = XLSX.utils.aoa_to_sheet(aoa2);
    ws2['!cols'] = demoTemplateConfig.sheet2ColWidths.map((w) => ({ wch: w }));
    return ws2;
  };

  const exportGOffsetWorkbook = (
    rows,
    fileStem,
    layout = 'combined',
    qtyMode = 'base',
    format = 'xlsx'
  ) => {
    if (!rows || rows.length === 0) {
      showToast('No rows available to export.', 'error');
      return;
    }

    const wb = XLSX.utils.book_new();

    if (layout === 'multitab') {
      const groups = new Map();
      rows.forEach((r) => {
        const key =
          files.length > 1
            ? `${cleanFileStem(r.fileName)}_${r.sourceSheet}`
            : r.sourceSheet;
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key).push(r);
      });

      const usedNames = new Set();
      let idx = 1;
      groups.forEach((subset, rawKey) => {
        let tabName = sanitizeTabName(rawKey, `Sheet_${idx}`);
        while (usedNames.has(tabName)) {
          tabName = sanitizeTabName(`${tabName}_${idx}`, `Tab_${idx}`);
        }
        usedNames.add(tabName);
        idx++;
        XLSX.utils.book_append_sheet(
          wb,
          buildExactGOffsetSheet1(subset, qtyMode),
          tabName
        );
      });
    } else {
      XLSX.utils.book_append_sheet(
        wb,
        buildExactGOffsetSheet1(rows, qtyMode),
        'Sheet1'
      );
    }

    XLSX.utils.book_append_sheet(wb, buildExactGOffsetSheet2(), 'Sheet2');

    const isWastageFile = qtyMode !== 'base';
    const outName = formatGPrefixFilename(fileStem, isWastageFile);

    if (format === 'csv') {
      const csv = XLSX.utils.sheet_to_csv(wb.Sheets[wb.SheetNames[0]]);
      triggerDownloadBlob(csv, `${outName}.csv`, 'text/csv;charset=utf-8;');
    } else {
      XLSX.writeFile(wb, `${outName}.xlsx`);
    }

    showToast(`Exported ${outName}.${format} (${rows.length} rows)`, 'success');
  };

  const exportDetailedWastageBreakdown = (
    rows,
    fileStem,
    format = 'xlsx'
  ) => {
    if (!rows || rows.length === 0) {
      showToast('No rows available for Wastage breakdown export.', 'error');
      return;
    }

    const wb = XLSX.utils.book_new();
    const headers = [
      'File Name',
      'Sheet Name',
      'Zone (KeyEntry7)',
      'Style (KeyEntry1)',
      'Size (KeyEntry6)',
      'Barcode (KeyEntry8)',
      'SampleNo',
      'Item (KeyEntry9)',
      'Base Qty',
      'Wastage %',
      'Wastage Extra Pcs',
      'Final ERP Qty',
      'Unit Price',
      'Price Unit',
      'Base Cost',
      'Wastage Cost',
      'Total Cost',
    ];

    const aoa = [headers];
    let sumBase = 0,
      sumExtra = 0,
      sumFinal = 0,
      sumBaseCost = 0,
      sumWastageCost = 0,
      sumTotalCost = 0;

    rows.forEach((r) => {
      const parentFile =
        files.find((f) => f.fileId === r.fileId) || activeFile;
      const rounding = parentFile ? parentFile.roundingMode : 'ceil';
      const effectivePct = r.customWastagePct
        ? r.wastagePct
        : parentFile
        ? parentFile.wastagePct
        : r.wastagePct;
      const bQty = Number(r.baseQty) || 0;
      const calc = computeWastageMath(bQty, effectivePct, rounding);
      const wPcs = calc.wastageQty;
      const fQty = calc.finalQty;
      const bCost = calcLineAmount(bQty, r.price, r.priceUnit);
      const tCost = calcLineAmount(fQty, r.price, r.priceUnit);
      const wCost = tCost - bCost;

      sumBase += bQty;
      sumExtra += wPcs;
      sumFinal += fQty;
      sumBaseCost += bCost;
      sumWastageCost += wCost;
      sumTotalCost += tCost;

      aoa.push([
        r.fileName || '',
        r.sourceSheet || '',
        r.KeyEntry7 || '',
        r.KeyEntry1 || '',
        r.KeyEntry6 || '',
        String(r.KeyEntry8 || ''),
        r.SampleNo || '',
        r.KeyEntry9 || '',
        bQty,
        Number(effectivePct) || 0,
        wPcs,
        fQty,
        Number(r.price) || 0,
        r.priceUnit || '/DZ',
        Number(bCost.toFixed(2)),
        Number(wCost.toFixed(2)),
        Number(tCost.toFixed(2)),
      ]);
    });

    aoa.push([
      'TOTAL',
      '',
      '',
      '',
      '',
      '',
      '',
      '',
      Number(sumBase.toFixed(2)),
      '',
      Number(sumExtra.toFixed(2)),
      Number(sumFinal.toFixed(2)),
      '',
      '',
      Number(sumBaseCost.toFixed(2)),
      Number(sumWastageCost.toFixed(2)),
      Number(sumTotalCost.toFixed(2)),
    ]);

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    for (let rIdx = 1; rIdx < aoa.length - 1; rIdx++) {
      const cellRef = XLSX.utils.encode_cell({ r: rIdx, c: 5 });
      if (ws[cellRef]) {
        ws[cellRef].t = 's';
        ws[cellRef].v = String(aoa[rIdx][5]);
        ws[cellRef].z = '@';
      }
    }
    ws['!cols'] = headers.map((h, i) => ({
      wch: i === 5 ? 17 : Math.max(h.length + 3, 12),
    }));
    XLSX.utils.book_append_sheet(wb, ws, 'Wastage_Breakdown');

    const outName = formatGPrefixFilename(fileStem, true, 'Wastage Breakdown');
    if (format === 'csv') {
      const csv = XLSX.utils.sheet_to_csv(ws);
      triggerDownloadBlob(csv, `${outName}.csv`, 'text/csv;charset=utf-8;');
    } else {
      XLSX.writeFile(wb, `${outName}.xlsx`);
    }
    showToast(`Exported ${outName}.${format} (${rows.length} rows)`, 'success');
  };

  const downloadSpecificSheet = (fileId, sheetName, type) => {
    const fileRec = files.find((f) => f.fileId === fileId);
    if (!fileRec) return;
    const rows = fileRec.rows.filter((r) => r.sourceSheet === sheetName);
    const stem = buildDynamicGOffsetBaseName(fileRec, sheetName);
    if (type === 'wastage') {
      exportGOffsetWorkbook(rows, stem, 'combined', 'extra', 'xlsx');
    } else {
      exportGOffsetWorkbook(rows, stem, 'combined', 'base', 'xlsx');
    }
  };

  const openExportModal = () => {
    if (files.length === 0) return;

    if (activeFileTabId === 'ALL_FILES') {
      setExportScope('ALL_FILES_COMBINED');
    } else {
      setExportScope('ACTIVE_FILE');
    }

    const defaultStem = activeFile
      ? buildDynamicGOffsetBaseName(
          activeFile,
          activeFile.activeSheetTab !== 'ALL' ? activeFile.activeSheetTab : null
        )
      : 'G-Offset (All Files)';
    setModalCustomFilename(defaultStem);
    setExportModalOpen(true);
  };

  const resolveRowsAndStemForScope = () => {
    const modalCustom = modalCustomFilename.trim();
    if (
      exportScope === 'ACTIVE_SHEET' &&
      activeFile &&
      activeFile.activeSheetTab !== 'ALL'
    ) {
      const rows = activeFile.rows.filter(
        (r) => r.sourceSheet === activeFile.activeSheetTab
      );
      const stem =
        modalCustom ||
        buildDynamicGOffsetBaseName(activeFile, activeFile.activeSheetTab);
      return { rows, labelStem: stem };
    }
    if (exportScope === 'ACTIVE_FILE' && activeFile) {
      return {
        rows: getIncludedRowsForFile(activeFile),
        labelStem:
          modalCustom || buildDynamicGOffsetBaseName(activeFile, null),
      };
    }
    if (exportScope === 'CURRENT_VISIBLE_GRID') {
      return {
        rows: visibleRows,
        labelStem:
          modalCustom ||
          (activeFile
            ? buildDynamicGOffsetBaseName(activeFile, null)
            : 'G-Offset (Filtered)'),
      };
    }
    return {
      rows: getIncludedRowsAcrossAllFiles(),
      labelStem: modalCustom || 'G-Offset (All Files)',
    };
  };

  const executeExportFromModal = (type, format) => {
    if (exportScope === 'ALL_FILES_SEPARATE') {
      files.forEach((f, i) => {
        setTimeout(() => {
          const rows = getIncludedRowsForFile(f);
          const stem = buildDynamicGOffsetBaseName(f, null);
          if (type === 'main') {
            exportGOffsetWorkbook(rows, stem, exportLayout, 'base', format);
          } else if (exportWastageMode === 'breakdown') {
            exportDetailedWastageBreakdown(rows, stem, format);
          } else {
            exportGOffsetWorkbook(
              rows,
              stem,
              exportLayout,
              exportWastageMode,
              format
            );
          }
        }, i * 380);
      });
      return;
    }

    const { rows, labelStem } = resolveRowsAndStemForScope();
    if (type === 'main') {
      exportGOffsetWorkbook(rows, labelStem, exportLayout, 'base', format);
    } else if (exportWastageMode === 'breakdown') {
      exportDetailedWastageBreakdown(rows, labelStem, format);
    } else {
      exportGOffsetWorkbook(
        rows,
        labelStem,
        exportLayout,
        exportWastageMode,
        format
      );
    }
  };

  const executeBothExportsFromModal = () => {
    executeExportFromModal('main', 'xlsx');
    setTimeout(() => {
      executeExportFromModal('wastage', 'xlsx');
    }, 380);
  };

  const modalWastageAllowed = hasAnyActiveWastage(
    activeFileTabId === 'ALL_FILES' ? null : activeFile
  );

  // =========================================================================
  // 4. RENDER
  // =========================================================================
  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased flex flex-col">
      {/* Toast Notification Stack */}
      <div className="fixed bottom-5 right-5 z-50 flex flex-col gap-2 pointer-events-none">
        {toasts.map((t) => {
          const badgeStyle =
            t.type === 'success'
              ? 'bg-slate-900 text-white border-emerald-500'
              : t.type === 'error'
              ? 'bg-rose-950 text-white border-rose-500'
              : 'bg-slate-900 text-white border-indigo-500';
          return (
            <div
              key={t.id}
              className={`pointer-events-auto flex items-center gap-2.5 px-4 py-3 rounded-xl border-l-4 shadow-xl text-xs font-medium max-w-md transition-all ${badgeStyle}`}
            >
              {t.type === 'success' && (
                <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
              )}
              {t.type === 'error' && (
                <AlertCircle className="w-4 h-4 text-rose-400 shrink-0" />
              )}
              {t.type === 'info' && (
                <Info className="w-4 h-4 text-indigo-400 shrink-0" />
              )}
              <span>{t.message}</span>
            </div>
          );
        })}
      </div>

      {/* Hidden File Inputs */}
      <input
        ref={mainFileInputRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={handleFilesSelected}
      />
      <input
        ref={topFileInputRef}
        type="file"
        multiple
        accept=".xlsx,.xls,.csv"
        className="hidden"
        onChange={handleFilesSelected}
      />
      <input
        ref={templateInputRef}
        type="file"
        accept=".xlsx,.xls"
        className="hidden"
        onChange={handleCustomDemoTemplateUpload}
      />

      {/* Top Container with AutoWeb Pro Hero Header */}
      <div className="max-w-[1900px] w-full mx-auto px-4 sm:px-6 pt-5 pb-4 space-y-4">
        <header className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2 max-w-3xl">
              <Link
                to="/buyer/sumec"
                className="inline-flex items-center gap-1.5 text-xs font-semibold text-indigo-300 hover:text-white transition"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                <span>Back to Sumec Workspace</span>
              </Link>

              <div className="flex flex-wrap items-center gap-2.5">
                <div className="w-10 h-10 rounded-xl bg-indigo-600/90 border border-indigo-400/30 flex items-center justify-center shrink-0">
                  <Layers className="w-5 h-5 text-white" />
                </div>
                <h1 className="text-xl sm:text-2xl font-bold tracking-tight text-white">
                  Offset &amp; Hangtag ERP + Wastage Automator
                </h1>
                <span className="inline-flex items-center px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-indigo-500/20 text-indigo-200 border border-indigo-400/30">
                  Tab-Wise Multi-File &amp; Multi-Sheet
                </span>
              </div>

              <p className="text-xs sm:text-sm text-slate-300 leading-relaxed">
                Upload One or Multiple Buyer Bookings &bull; Switch File &amp;
                Sheet Tabs &bull; Auto-Calculate Wastage % &bull; Export
                Separate <span className="font-mono text-indigo-200">G-offset.xlsx</span> ERP
                &amp; Wastage Files
              </p>
            </div>

            {/* Hero Action Controls */}
            <div className="flex flex-wrap items-center gap-2.5">
              <button
                type="button"
                onClick={() => topFileInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white shadow-sm transition cursor-pointer"
              >
                <Plus className="w-4 h-4" />
                <span>
                  {files.length > 0
                    ? '+ Upload More Files'
                    : 'Upload Buyer Files'}
                </span>
              </button>

              {files.length > 0 && (
                <>
                  <button
                    type="button"
                    onClick={openExportModal}
                    className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl text-xs font-bold bg-emerald-600 hover:bg-emerald-700 text-white shadow-sm transition cursor-pointer"
                  >
                    <Download className="w-4 h-4" />
                    <span>Download Center</span>
                  </button>

                  <button
                    type="button"
                    onClick={closeAllFiles}
                    className="inline-flex items-center gap-1.5 px-3 py-2.5 rounded-xl text-xs font-medium bg-white/10 hover:bg-rose-600/80 text-slate-200 hover:text-white border border-white/15 transition cursor-pointer"
                    title="Close all open files and return to start screen"
                  >
                    <X className="w-3.5 h-3.5" />
                    <span>Close All</span>
                  </button>
                </>
              )}
            </div>
          </div>
        </header>

        {/* ================================================================= */}
        {/* VIEW 1: EMPTY MULTI-FILE DROPZONE (WHEN NO FILES LOADED)          */}
        {/* ================================================================= */}
        {files.length === 0 ? (
          <div className="max-w-3xl mx-auto py-6">
            <div
              onClick={() => mainFileInputRef.current?.click()}
              onDragOver={(e) => {
                e.preventDefault();
                setIsDraggingMain(true);
              }}
              onDragLeave={() => setIsDraggingMain(false)}
              onDrop={(e) => {
                e.preventDefault();
                setIsDraggingMain(false);
                const dropped = Array.from(e.dataTransfer?.files || []);
                if (dropped.length > 0) processMultipleFiles(dropped);
              }}
              className={`bg-white rounded-2xl border-2 border-dashed p-8 sm:p-12 text-center shadow-xs transition-all cursor-pointer group ${
                isDraggingMain
                  ? 'border-indigo-500 bg-indigo-50/40'
                  : 'border-slate-300 hover:border-indigo-500 hover:bg-indigo-50/20'
              }`}
            >
              <div className="w-16 h-16 mx-auto rounded-2xl bg-indigo-50 group-hover:bg-indigo-100 text-indigo-600 flex items-center justify-center border border-indigo-100 transition">
                <FileSpreadsheet className="w-8 h-8" />
              </div>

              <h2 className="mt-5 text-xl sm:text-2xl font-bold text-slate-900">
                Drop one or multiple Buyer Booking Excel/CSV files here, or
                click to browse
              </h2>
              <p className="mt-2 text-sm text-slate-500 max-w-lg mx-auto leading-relaxed">
                Upload single or multiple buyer workbooks at once. Every sheet
                inside your workbook is automatically detected and exported in
                the exact{' '}
                <code className="font-mono text-indigo-700 font-semibold">
                  G-offset.xlsx
                </code>{' '}
                demo structure.
              </p>

              <div className="mt-6 flex flex-wrap items-center justify-center gap-3">
                <span className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-semibold bg-indigo-600 group-hover:bg-indigo-700 text-white shadow-xs transition">
                  <Upload className="w-4 h-4" />
                  <span>Select Buyer Files (.xlsx, .xls, .csv)</span>
                </span>

                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    downloadDemoBuyerExcelFile();
                  }}
                  className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl text-xs font-bold bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-300 transition cursor-pointer"
                  title="Download a real 2-sheet Buyer Booking Excel file (.xlsx) so you can inspect or upload it"
                >
                  <Download className="w-3.5 h-3.5 text-amber-600" />
                  <span>Download Demo Buyer Excel (.xlsx)</span>
                </button>

                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    templateInputRef.current?.click();
                  }}
                  className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl text-xs font-semibold bg-slate-100 hover:bg-slate-200 text-slate-700 border border-slate-300 transition cursor-pointer"
                  title="Optional: Upload a custom G-offset demo file to verify/adopt its headers and column widths"
                >
                  <span>Template: {demoTemplateConfig.name}</span>
                </button>
              </div>

              {/* Capabilities Summary Cards */}
              <div className="mt-8 pt-6 border-t border-slate-100 grid grid-cols-1 sm:grid-cols-3 gap-3 text-left">
                <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200/70">
                  <div className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
                    <span className="w-2 h-2 rounded-full bg-indigo-600" />
                    <span>All Sheets Auto-Detected</span>
                  </div>
                  <p className="mt-1 text-[11px] text-slate-500">
                    Scans every sheet tab (CB1-8, CB10, etc.), expands merged
                    cells, and ignores trailing Total columns.
                  </p>
                </div>

                <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200/70">
                  <div className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
                    <span className="w-2 h-2 rounded-full bg-amber-500" />
                    <span>Live Wastage &amp; Editable Grid</span>
                  </div>
                  <p className="mt-1 text-[11px] text-slate-500">
                    Type any wastage %, edit SampleNo &amp; prices, and edit or
                    drag-resize any column or table height.
                  </p>
                </div>

                <div className="p-3.5 rounded-xl bg-slate-50 border border-slate-200/70">
                  <div className="text-xs font-bold text-slate-800 flex items-center gap-1.5">
                    <span className="w-2 h-2 rounded-full bg-emerald-600" />
                    <span>Exact G-offset Demo Output</span>
                  </div>
                  <p className="mt-1 text-[11px] text-slate-500">
                    Both Main ERP and Separate Wastage files export in the
                    exact G-offset.xlsx Sheet1 + Sheet2 layout.
                  </p>
                </div>
              </div>
            </div>
          </div>
        ) : (
          /* ================================================================= */
          /* VIEW 2: TAB-WISE MULTI-FILE & MULTI-SHEET WORKSPACE               */
          /* ================================================================= */
          <div className="space-y-4">
            {/* LEVEL 1 & LEVEL 2: BROWSER FILE TABS + SHEET SUB-TABS CARD */}
            <div className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
              {/* File Tabs Bar */}
              <div className="bg-slate-100/90 border-b border-slate-200 px-3 sm:px-4 pt-2.5 flex items-end gap-1.5 overflow-x-auto">
                {files.map((f) => {
                  const isActive = activeFileTabId === f.fileId;
                  return (
                    <div
                      key={f.fileId}
                      onClick={() => {
                        setActiveFileTabId(f.fileId);
                        setSelectedSampleFilter('ALL');
                      }}
                      className={`group flex items-center gap-2 px-3.5 py-2 rounded-t-xl text-xs font-semibold border-t border-x transition cursor-pointer select-none shrink-0 ${
                        isActive
                          ? 'bg-white text-indigo-700 border-slate-200 -mb-px z-10'
                          : 'bg-slate-200/70 hover:bg-white/70 text-slate-700 border-transparent'
                      }`}
                    >
                      <FileSpreadsheet
                        className={`w-3.5 h-3.5 ${
                          isActive ? 'text-indigo-600' : 'text-slate-500'
                        }`}
                      />
                      <span
                        className="max-w-[200px] truncate"
                        title={f.fileName}
                      >
                        {f.fileName}
                      </span>
                      <span
                        className={`px-1.5 py-0.2 rounded-full text-[10px] font-mono font-bold ${
                          isActive
                            ? 'bg-indigo-100 text-indigo-700'
                            : 'bg-slate-300/80 text-slate-700'
                        }`}
                      >
                        {f.sheets.length}S &bull; {f.rows.length}R
                      </span>
                      <button
                        type="button"
                        onClick={(e) => closeFileTab(e, f.fileId)}
                        className="ml-0.5 p-0.5 rounded hover:bg-rose-100 text-slate-400 hover:text-rose-600 transition cursor-pointer"
                        title="Close file tab"
                      >
                        &times;
                      </button>
                    </div>
                  );
                })}

                {files.length >= 2 && (
                  <div
                    onClick={() => {
                      setActiveFileTabId('ALL_FILES');
                      setSelectedSampleFilter('ALL');
                    }}
                    className={`flex items-center gap-2 px-3.5 py-2 rounded-t-xl text-xs font-bold border-t border-x transition cursor-pointer select-none shrink-0 ${
                      activeFileTabId === 'ALL_FILES'
                        ? 'bg-white text-emerald-700 border-slate-200 -mb-px z-10'
                        : 'bg-emerald-100/70 hover:bg-emerald-100 text-emerald-800 border-transparent'
                    }`}
                  >
                    <span>All Files Combined</span>
                    <span className="px-1.5 py-0.2 rounded-full text-[10px] font-mono font-bold bg-emerald-200/80 text-emerald-900">
                      {files.length}F &bull;{' '}
                      {files.reduce((acc, f) => acc + f.rows.length, 0)}R
                    </span>
                  </div>
                )}
              </div>

              {/* Sheet Sub-Tabs Bar */}
              <div className="px-4 py-3 bg-white flex flex-wrap items-center justify-between gap-2.5">
                <div className="flex flex-wrap items-center gap-1.5">
                  {activeFileTabId === 'ALL_FILES' ? (
                    <span className="px-3 py-1 rounded-xl text-xs font-bold bg-emerald-50 text-emerald-800 border border-emerald-200">
                      Showing All Included Sheets Across {files.length} Open
                      Files
                    </span>
                  ) : (
                    activeFile?.sheets.map((s) => {
                      const active = activeFile.activeSheetTab === s.sheetName;
                      const count = activeFile.rows.filter(
                        (r) => r.sourceSheet === s.sheetName
                      ).length;
                      const showWastageBtn = hasAnyActiveWastage(activeFile);

                      return (
                        <div
                          key={s.sheetName}
                          className={`inline-flex items-center rounded-xl border text-xs font-semibold transition ${
                            !s.included
                              ? 'bg-slate-100/70 border-slate-200 text-slate-400 opacity-75'
                              : active
                              ? 'bg-indigo-50 border-indigo-400 text-indigo-800'
                              : 'bg-slate-50 border-slate-200 text-slate-700 hover:bg-slate-100/70'
                          }`}
                        >
                          <label
                            className="pl-2.5 pr-1 py-1.5 flex items-center cursor-pointer"
                            title="Check to include in Download Center export"
                          >
                            <input
                              type="checkbox"
                              checked={s.included}
                              onChange={(e) =>
                                toggleSheetInclusion(
                                  activeFile.fileId,
                                  s.sheetName,
                                  e.target.checked
                                )
                              }
                              className="w-3.5 h-3.5 rounded border-slate-300 text-indigo-600 cursor-pointer"
                            />
                          </label>
                          <button
                            type="button"
                            onClick={() => switchSheetSubTab(s.sheetName)}
                            className="px-2 py-1.5 flex items-center gap-1.5 cursor-pointer"
                          >
                            <span>{s.sheetName}</span>
                            <span className="px-1.5 py-0.2 rounded bg-white border border-slate-200/80 text-slate-600 font-mono text-[10px] font-bold">
                              {count}
                            </span>
                          </button>
                          <button
                            type="button"
                            onClick={() =>
                              downloadSpecificSheet(
                                activeFile.fileId,
                                s.sheetName,
                                'main'
                              )
                            }
                            className={`${
                              showWastageBtn ? 'px-1.5' : 'pr-2.5 pl-1.5'
                            } py-1.5 border-l border-slate-200/80 text-[10px] font-bold text-indigo-600 hover:text-indigo-800 cursor-pointer`}
                            title={`Download ONLY ${s.sheetName} Main G-offset (.xlsx)`}
                          >
                            &darr; Main
                          </button>
                          {showWastageBtn && (
                            <button
                              type="button"
                              onClick={() =>
                                downloadSpecificSheet(
                                  activeFile.fileId,
                                  s.sheetName,
                                  'wastage'
                                )
                              }
                              className="pr-2.5 pl-1.5 py-1.5 border-l border-slate-200/80 text-[10px] font-bold text-amber-600 hover:text-amber-800 cursor-pointer"
                              title={`Download ONLY ${s.sheetName} Wastage G-offset (.xlsx)`}
                            >
                              &darr; Wastage
                            </button>
                          )}
                        </div>
                      );
                    })
                  )}
                </div>

                <div className="flex items-center gap-2.5 text-xs">
                  <div className="flex items-center gap-1.5 bg-slate-50 border border-slate-200 rounded-xl px-2.5 py-1.5">
                    <span className="text-[11px] font-semibold text-slate-500">
                      Output Name:
                    </span>
                    <input
                      type="text"
                      value={currentQuickOutputName}
                      onChange={(e) =>
                        handleQuickOutputNameChange(e.target.value)
                      }
                      placeholder="G-Offset (543405 CB-10)"
                      className="w-48 sm:w-64 text-xs font-mono font-semibold text-slate-800 bg-transparent focus:outline-none focus:text-indigo-700"
                      title="Edit custom output base file name for downloads"
                    />
                  </div>
                  {activeFileTabId === 'ALL_FILES' ? (
                    <span className="hidden xl:inline text-[11px] font-medium text-slate-500">
                      Combined Multi-File View
                    </span>
                  ) : (
                    activeFile && (
                      <span className="hidden xl:inline text-[11px] font-medium text-slate-500">
                        Active File: {activeFile.fileName} &bull; Checked
                        Sheets:{' '}
                        {activeFile.sheets.filter((s) => s.included).length}/
                        {activeFile.sheets.length} &bull; Wastage:{' '}
                        {activeFile.wastagePct}%
                      </span>
                    )
                  )}
                </div>
              </div>
            </div>

            {/* WASTAGE % AUTO-CALCULATOR & SAMPLE / PRICE MANAGER */}
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
              <div className="px-5 py-3 bg-slate-50/90 border-b border-slate-200 flex items-center justify-between">
                <div className="flex items-center gap-2">
                  <SlidersHorizontal className="w-4 h-4 text-indigo-600" />
                  <h2 className="text-xs font-bold uppercase tracking-wider text-slate-700">
                    Wastage % Auto-Calculator &amp; Sample / Price Manager
                  </h2>
                </div>
                <button
                  type="button"
                  onClick={() => setControlsOpen((o) => !o)}
                  className="inline-flex items-center gap-1 text-xs font-semibold text-slate-600 hover:text-indigo-600 cursor-pointer"
                >
                  <span>{controlsOpen ? 'Hide Controls' : 'Show Controls'}</span>
                  {controlsOpen ? (
                    <ChevronUp className="w-3.5 h-3.5" />
                  ) : (
                    <ChevronDown className="w-3.5 h-3.5" />
                  )}
                </button>
              </div>

              {controlsOpen && (
                <div className="p-5 sm:p-6 grid grid-cols-1 lg:grid-cols-12 gap-5">
                  {/* Left 5 Columns: Wastage % Calculator & Scope */}
                  <div className="lg:col-span-5 flex flex-col justify-between gap-4 border-b lg:border-b-0 lg:border-r border-slate-100 pb-4 lg:pb-0 lg:pr-5">
                    <div className="space-y-3">
                      <div className="flex flex-wrap items-center justify-between gap-2">
                        <label className="text-xs font-bold text-slate-800">
                          Wastage % &amp; Rounding Mode
                        </label>
                        <div className="inline-flex rounded-xl bg-slate-100 p-0.5 border border-slate-200 text-[11px] font-semibold">
                          <button
                            type="button"
                            onClick={() => setWastageScope('ACTIVE_FILE')}
                            className={`px-2.5 py-1 rounded-lg transition cursor-pointer ${
                              wastageScope === 'ACTIVE_FILE'
                                ? 'bg-white text-indigo-700 shadow-2xs'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            Active File Tab
                          </button>
                          <button
                            type="button"
                            onClick={() => setWastageScope('ALL_FILES')}
                            className={`px-2.5 py-1 rounded-lg transition cursor-pointer ${
                              wastageScope === 'ALL_FILES'
                                ? 'bg-white text-indigo-700 shadow-2xs'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            All Open Files
                          </button>
                        </div>
                      </div>

                      <div className="grid grid-cols-2 gap-2.5">
                        <div className="relative">
                          <input
                            type="number"
                            step="0.1"
                            min="0"
                            max="500"
                            value={activeFile?.wastagePct ?? 0}
                            onChange={(e) =>
                              handleWastagePercentInput(e.target.value)
                            }
                            className="w-full pl-3 pr-8 py-2 text-base font-mono font-bold text-slate-900 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 tabular-nums"
                          />
                          <span className="absolute right-3 top-1/2 -translate-y-1/2 text-xs font-bold text-slate-400">
                            %
                          </span>
                        </div>

                        <select
                          value={activeFile?.roundingMode ?? 'ceil'}
                          onChange={(e) =>
                            handleRoundingModeChange(e.target.value)
                          }
                          className="px-3 py-2 text-xs font-semibold text-slate-800 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 cursor-pointer"
                        >
                          <option value="ceil">Round Up (CEILING)</option>
                          <option value="round">Nearest Integer (ROUND)</option>
                          <option value="exact">Exact Decimal</option>
                        </select>
                      </div>

                      {/* Quick Preset Chips */}
                      <div className="flex flex-wrap items-center gap-1.5">
                        <span className="text-[11px] font-medium text-slate-500">
                          Presets:
                        </span>
                        {WASTAGE_PRESETS.map((p) => {
                          const isCurrent =
                            Number(activeFile?.wastagePct ?? 0) === p;
                          return (
                            <button
                              key={p}
                              type="button"
                              onClick={() => handleWastagePercentInput(p)}
                              className={`px-2.5 py-0.5 rounded-lg text-xs font-mono border transition cursor-pointer ${
                                isCurrent
                                  ? 'font-bold bg-indigo-600 text-white border-indigo-600'
                                  : 'font-semibold bg-slate-50 text-slate-700 border-slate-200 hover:bg-slate-100'
                              }`}
                            >
                              {p}%
                            </button>
                          );
                        })}
                      </div>
                    </div>

                    {/* Bulk Fill G-offset ERP Header Fields */}
                    <div className="pt-3 border-t border-slate-100">
                      <button
                        type="button"
                        onClick={() => setErpHeaderOpen((o) => !o)}
                        className="w-full flex items-center justify-between text-xs font-semibold text-slate-700 hover:text-indigo-600 cursor-pointer"
                      >
                        <span>
                          Bulk Fill G-offset ERP Header Fields (Company, Buyer,
                          Brand...)
                        </span>
                        <span className="text-slate-400 text-[11px]">
                          {erpHeaderOpen ? 'Hide' : 'Show'}
                        </span>
                      </button>

                      {erpHeaderOpen && (
                        <div className="mt-2.5 grid grid-cols-2 sm:grid-cols-3 gap-2">
                          {BULK_META_FIELDS.map((mf) => (
                            <input
                              key={mf.key}
                              type="text"
                              value={bulkMetaValues[mf.key] || ''}
                              onChange={(e) =>
                                handleBulkMetadataInput(mf.key, e.target.value)
                              }
                              placeholder={mf.placeholder}
                              className="px-2.5 py-1.5 text-xs rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                          ))}
                        </div>
                      )}
                    </div>
                  </div>

                  {/* Right 7 Columns: Sample & Price Manager */}
                  <div className="lg:col-span-7 flex flex-col justify-between">
                    <div>
                      <div className="flex flex-wrap items-center justify-between gap-2 mb-2.5">
                        <div>
                          <h3 className="text-xs font-bold text-slate-800">
                            Sample &amp; Price Manager (Syncs Live Across Active
                            File Tab)
                          </h3>
                          <p className="text-[11px] text-slate-500">
                            Change SampleNo, Item Name (KeyEntry9), Base, Unit
                            Price, or Price Unit — or add new trims across all
                            SKUs.
                          </p>
                        </div>
                        <button
                          type="button"
                          onClick={addSampleItemRule}
                          className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white transition cursor-pointer"
                        >
                          <Plus className="w-3.5 h-3.5" />
                          <span>Add Sample Item</span>
                        </button>
                      </div>

                      <div className="overflow-x-auto border border-slate-200 rounded-xl">
                        <table className="w-full text-left border-collapse text-xs">
                          <thead>
                            <tr className="bg-slate-50/90 border-b border-slate-200 text-[11px] font-semibold text-slate-600 uppercase">
                              <th className="py-2 px-2.5 w-11 text-center">
                                ON
                              </th>
                              <th className="py-2 px-2.5">SampleNo</th>
                              <th className="py-2 px-2.5">Item (KeyEntry9)</th>
                              <th className="py-2 px-2.5 w-20">Base</th>
                              <th className="py-2 px-2.5 w-28">Unit Price</th>
                              <th className="py-2 px-2.5 w-24">Price Unit</th>
                              <th className="py-2 px-2.5 w-10 text-center">
                                Del
                              </th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100">
                            {activeFile?.sampleRules.map((rule) => (
                              <tr
                                key={rule.id}
                                className="hover:bg-slate-50/80"
                              >
                                <td className="py-1.5 px-2.5 text-center">
                                  <input
                                    type="checkbox"
                                    checked={rule.active}
                                    onChange={(e) =>
                                      updateSampleRule(
                                        rule.id,
                                        'active',
                                        e.target.checked
                                      )
                                    }
                                    className="w-3.5 h-3.5 rounded border-slate-300 text-indigo-600 cursor-pointer"
                                  />
                                </td>
                                <td className="py-1.5 px-2">
                                  <input
                                    type="text"
                                    value={rule.sampleNo}
                                    onChange={(e) =>
                                      updateSampleRule(
                                        rule.id,
                                        'sampleNo',
                                        e.target.value
                                      )
                                    }
                                    className="w-full px-2 py-1 text-xs font-mono font-semibold rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                                  />
                                </td>
                                <td className="py-1.5 px-2">
                                  <input
                                    type="text"
                                    value={rule.itemName}
                                    onChange={(e) =>
                                      updateSampleRule(
                                        rule.id,
                                        'itemName',
                                        e.target.value
                                      )
                                    }
                                    className="w-full px-2 py-1 text-xs font-medium rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                                  />
                                </td>
                                <td className="py-1.5 px-2">
                                  <input
                                    type="text"
                                    value={rule.base}
                                    onChange={(e) =>
                                      updateSampleRule(
                                        rule.id,
                                        'base',
                                        e.target.value
                                      )
                                    }
                                    className="w-full px-2 py-1 text-xs text-center font-mono rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                                  />
                                </td>
                                <td className="py-1.5 px-2">
                                  <input
                                    type="number"
                                    step="0.01"
                                    value={rule.price}
                                    onChange={(e) =>
                                      updateSampleRule(
                                        rule.id,
                                        'price',
                                        e.target.value
                                      )
                                    }
                                    className="w-full px-2 py-1 text-xs text-right font-mono font-semibold rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 tabular-nums"
                                  />
                                </td>
                                <td className="py-1.5 px-2">
                                  <select
                                    value={rule.priceUnit}
                                    onChange={(e) =>
                                      updateSampleRule(
                                        rule.id,
                                        'priceUnit',
                                        e.target.value
                                      )
                                    }
                                    className="w-full px-1.5 py-1 text-xs font-semibold rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 cursor-pointer"
                                  >
                                    {PRICE_UNITS.map((u) => (
                                      <option key={u} value={u}>
                                        {u}
                                      </option>
                                    ))}
                                  </select>
                                </td>
                                <td className="py-1.5 px-2.5 text-center">
                                  <button
                                    type="button"
                                    onClick={() => deleteSampleRule(rule.id)}
                                    className="text-slate-400 hover:text-rose-600 font-bold text-sm cursor-pointer"
                                    title="Remove sample rule"
                                  >
                                    &times;
                                  </button>
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>
                  </div>
                </div>
              )}
            </section>

            {/* LIVE KPI STRIP FOR ACTIVE FILE / SHEET TAB */}
            <section className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-5 gap-3">
              <div className="bg-white rounded-2xl border border-slate-200/90 px-4 py-3 shadow-xs">
                <div className="text-[11px] font-medium text-slate-500">
                  Active Tab Rows
                </div>
                <div className="text-lg font-mono font-bold text-slate-900 tabular-nums mt-0.5">
                  {formatNum(kpis.visibleCount)}
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 px-4 py-3 shadow-xs">
                <div className="text-[11px] font-medium text-slate-500">
                  Total Base Qty
                </div>
                <div className="text-lg font-mono font-bold text-slate-800 tabular-nums mt-0.5">
                  {formatNum(kpis.sumBase)}
                </div>
              </div>

              <div className="bg-amber-50/80 rounded-2xl border border-amber-200 px-4 py-3 shadow-xs">
                <div className="text-[11px] font-medium text-amber-800">
                  Wastage Extra Pcs
                </div>
                <div className="text-lg font-mono font-bold text-amber-700 tabular-nums mt-0.5">
                  +{formatNum(kpis.sumExtra)}
                </div>
              </div>

              <div className="bg-indigo-600 rounded-2xl border border-indigo-500 px-4 py-3 shadow-xs text-white">
                <div className="text-[11px] font-medium text-indigo-100">
                  Final ERP Qty (BreakDownQTY)
                </div>
                <div className="text-lg font-mono font-bold text-white tabular-nums mt-0.5">
                  {formatNum(kpis.sumFinal)}
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 px-4 py-3 shadow-xs col-span-2 sm:col-span-1">
                <div className="text-[11px] font-medium text-slate-500">
                  Estimated Total Amount
                </div>
                <div className="text-lg font-mono font-bold text-emerald-700 tabular-nums mt-0.5">
                  $
                  {kpis.sumAmt.toLocaleString('en-US', {
                    minimumFractionDigits: 2,
                    maximumFractionDigits: 2,
                  })}
                </div>
              </div>
            </section>

            {/* 100% INLINE-EDITABLE & DRAG-RESIZEABLE GRID */}
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden flex flex-col">
              {/* Grid Toolbar */}
              <div className="px-4 py-3 bg-slate-50/90 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2.5">
                <div className="flex flex-wrap items-center gap-2">
                  <select
                    value={selectedSampleFilter}
                    onChange={(e) => setSelectedSampleFilter(e.target.value)}
                    className="px-3 py-1.5 text-xs font-semibold rounded-xl bg-white border border-slate-200 text-slate-700 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 cursor-pointer"
                  >
                    <option value="ALL">All Samples</option>
                    {sampleFilterOptions.map(([sNo, item]) => (
                      <option key={sNo} value={sNo}>
                        {sNo}
                        {item ? ` (${item})` : ''}
                      </option>
                    ))}
                  </select>

                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Search style, size, zone, barcode..."
                      className="pl-8 pr-3 py-1.5 text-xs rounded-xl bg-white border border-slate-200 text-slate-800 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 w-52 sm:w-64"
                    />
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={addManualRow}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-semibold bg-white hover:bg-slate-100 text-slate-800 border border-slate-200 transition cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5 text-indigo-600" />
                    <span>Add Manual Row</span>
                  </button>

                  {checkedRowsCount > 0 && (
                    <button
                      type="button"
                      onClick={deleteCheckedRows}
                      className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-semibold bg-rose-50 hover:bg-rose-100 text-rose-700 border border-rose-200 transition cursor-pointer"
                    >
                      <Trash2 className="w-3.5 h-3.5" />
                      <span>Delete Checked ({checkedRowsCount})</span>
                    </button>
                  )}

                  <label className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-white border border-slate-200 text-slate-700 hover:bg-slate-50 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={showAll23Cols}
                      onChange={(e) => setShowAll23Cols(e.target.checked)}
                      className="w-3.5 h-3.5 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500 cursor-pointer"
                    />
                    <span>Show All 23 G-offset ERP Columns</span>
                  </label>

                  <button
                    type="button"
                    onClick={resetColumnWidths}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-medium bg-white hover:bg-slate-100 text-slate-600 border border-slate-200 transition cursor-pointer"
                    title="Reset column widths to default"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    <span>Reset Widths</span>
                  </button>
                </div>
              </div>

              {/* Helper Banner */}
              <div className="px-4 py-1.5 bg-indigo-50/60 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-2 text-[11px] text-slate-600">
                <span>
                  <strong>Editable &amp; Resizeable:</strong> Click any cell to
                  edit directly. Drag any column header&apos;s right edge to
                  resize width, or drag the bottom bar to resize table height.
                </span>
                <span className="font-mono font-semibold text-indigo-700">
                  {visibleRows.length} rows displayed
                </span>
              </div>

              {/* Scrollable Grid */}
              <div
                style={{ height: `${tableHeight}px` }}
                className="overflow-auto relative bg-white"
              >
                <table
                  style={{ tableLayout: 'fixed', borderCollapse: 'separate', borderSpacing: 0 }}
                  className="text-left text-xs tabular-nums"
                >
                  <thead className="bg-slate-50/90 text-slate-700 text-[11px] font-bold uppercase tracking-wider sticky top-0 z-20 shadow-[0_1px_0_0_#cbd5e1]">
                    <tr>
                      {visibleGridColumns.map((col) => {
                        const w = columnWidths[col.key] || col.width;
                        const alignClass =
                          col.align === 'right'
                            ? 'text-right'
                            : col.align === 'center'
                            ? 'text-center'
                            : 'text-left';

                        if (col.key === '__select') {
                          return (
                            <th
                              key={col.key}
                              style={{ width: `${w}px`, minWidth: `${w}px` }}
                              className="py-2.5 px-2 text-center border-r border-slate-200"
                            >
                              <input
                                type="checkbox"
                                onChange={(e) =>
                                  toggleSelectAllVisible(e.target.checked)
                                }
                                className="w-3.5 h-3.5 rounded border-slate-300 text-indigo-600 cursor-pointer"
                              />
                            </th>
                          );
                        }

                        return (
                          <th
                            key={col.key}
                            style={{ width: `${w}px`, minWidth: `${w}px` }}
                            className={`relative py-2.5 px-2.5 ${alignClass} border-r border-slate-200 select-none overflow-hidden text-ellipsis`}
                          >
                            <span className="block truncate">{col.label}</span>
                            <div
                              onMouseDown={(e) => startColumnResize(e, col.key)}
                              className="group/resizer absolute top-0 right-0 w-2 h-full cursor-col-resize select-none flex items-center justify-center z-30"
                            >
                              <span className="w-0.5 h-3/5 bg-slate-300 group-hover/resizer:bg-indigo-600 group-hover/resizer:w-[3px] group-hover/resizer:h-4/5 rounded transition-all" />
                            </div>
                          </th>
                        );
                      })}
                    </tr>
                  </thead>

                  <tbody className="divide-y divide-slate-100">
                    {visibleRows.length === 0 ? (
                      <tr>
                        <td
                          colSpan={visibleGridColumns.length}
                          className="py-12 text-center text-slate-400 text-xs"
                        >
                          No matching booking rows in this tab view.
                        </td>
                      </tr>
                    ) : (
                      visibleRows.map((r, idx) => (
                        <tr
                          key={r.rowId}
                          className={`hover:bg-indigo-50/30 transition-colors ${
                            r.selected ? 'bg-indigo-50/60' : ''
                          }`}
                        >
                          {visibleGridColumns.map((col) => {
                            const w = columnWidths[col.key] || col.width;
                            const cellStyle = {
                              width: `${w}px`,
                              minWidth: `${w}px`,
                            };

                            if (col.key === '__select') {
                              return (
                                <td
                                  key={col.key}
                                  style={cellStyle}
                                  className="py-1.5 px-2 text-center border-r border-slate-100"
                                >
                                  <input
                                    type="checkbox"
                                    checked={!!r.selected}
                                    onChange={(e) =>
                                      toggleRowSelection(
                                        r.rowId,
                                        e.target.checked
                                      )
                                    }
                                    className="w-3.5 h-3.5 rounded border-slate-300 text-indigo-600 cursor-pointer"
                                  />
                                </td>
                              );
                            }

                            if (col.key === '__index') {
                              return (
                                <td
                                  key={col.key}
                                  style={cellStyle}
                                  className="py-1.5 px-2 text-center font-mono text-slate-400 font-medium border-r border-slate-100"
                                >
                                  {idx + 1}
                                </td>
                              );
                            }

                            if (col.key === 'fileName') {
                              return (
                                <td
                                  key={col.key}
                                  style={cellStyle}
                                  className="py-1.5 px-2 text-slate-600 font-medium border-r border-slate-100 truncate"
                                  title={r.fileName}
                                >
                                  {r.fileName}
                                </td>
                              );
                            }

                            if (col.key === 'wastageQty') {
                              return (
                                <td
                                  key={col.key}
                                  style={cellStyle}
                                  className="py-1.5 px-2.5 text-right font-mono font-semibold text-amber-700 bg-amber-50/40 border-r border-slate-100 truncate"
                                >
                                  +{formatNum(r.wastageQty)}
                                </td>
                              );
                            }

                            if (col.key === 'finalQty') {
                              return (
                                <td
                                  key={col.key}
                                  style={cellStyle}
                                  className="py-1.5 px-2.5 text-right font-mono font-bold text-indigo-700 bg-indigo-50/40 border-r border-slate-100 truncate"
                                >
                                  {formatNum(r.finalQty)}
                                </td>
                              );
                            }

                            if (col.key === 'totalAmount') {
                              return (
                                <td
                                  key={col.key}
                                  style={cellStyle}
                                  className="py-1.5 px-2.5 text-right font-mono font-bold text-emerald-700 border-r border-slate-100 truncate"
                                >
                                  $
                                  {Number(r.totalAmount).toLocaleString(
                                    'en-US',
                                    {
                                      minimumFractionDigits: 2,
                                      maximumFractionDigits: 2,
                                    }
                                  )}
                                </td>
                              );
                            }

                            if (col.key === '__actions') {
                              return (
                                <td
                                  key={col.key}
                                  style={cellStyle}
                                  className="py-1.5 px-2 text-center"
                                >
                                  <button
                                    type="button"
                                    onClick={() => deleteSingleRow(r.rowId)}
                                    className="text-slate-400 hover:text-rose-600 font-bold cursor-pointer"
                                    title="Delete row"
                                  >
                                    &times;
                                  </button>
                                </td>
                              );
                            }

                            if (col.key === 'priceUnit') {
                              return (
                                <td
                                  key={col.key}
                                  style={cellStyle}
                                  className="py-1 px-1.5 border-r border-slate-100"
                                >
                                  <select
                                    value={r.priceUnit}
                                    onChange={(e) =>
                                      handleCellEdit(
                                        r.rowId,
                                        'priceUnit',
                                        e.target.value
                                      )
                                    }
                                    className="w-full bg-transparent hover:bg-white hover:border-slate-300 focus:bg-indigo-50/60 focus:border-indigo-500 border border-transparent rounded px-1 py-0.5 text-xs text-center font-semibold focus:outline-none cursor-pointer"
                                  >
                                    {PRICE_UNITS.map((u) => (
                                      <option key={u} value={u}>
                                        {u}
                                      </option>
                                    ))}
                                  </select>
                                </td>
                              );
                            }

                            const isNumeric =
                              col.key === 'baseQty' ||
                              col.key === 'wastagePct' ||
                              col.key === 'price';
                            const alignClass =
                              col.align === 'right'
                                ? 'text-right'
                                : col.align === 'center'
                                ? 'text-center'
                                : 'text-left';
                            const monoClass =
                              isNumeric ||
                              col.key === 'KeyEntry8' ||
                              col.key === 'SampleNo'
                                ? 'font-mono'
                                : '';

                            return (
                              <td
                                key={col.key}
                                style={cellStyle}
                                className="py-1 px-1.5 border-r border-slate-100 overflow-hidden"
                              >
                                <input
                                  type={isNumeric ? 'number' : 'text'}
                                  step={isNumeric ? 'any' : undefined}
                                  value={r[col.key] ?? ''}
                                  onChange={(e) =>
                                    handleCellEdit(
                                      r.rowId,
                                      col.key,
                                      e.target.value
                                    )
                                  }
                                  className={`w-full bg-transparent hover:bg-white hover:border-slate-300 focus:bg-indigo-50/60 focus:border-indigo-500 border border-transparent rounded px-1.5 py-0.5 text-xs focus:outline-none ${alignClass} ${monoClass}`}
                                />
                              </td>
                            );
                          })}
                        </tr>
                      ))
                    )}
                  </tbody>
                </table>
              </div>

              {/* Bottom Vertical Table Height Resize Handle */}
              <div
                onMouseDown={startVerticalTableResize}
                className="h-3 bg-slate-50 hover:bg-indigo-100/70 border-t border-slate-200 cursor-ns-resize select-none flex items-center justify-center transition-colors"
                title="Drag up or down to resize table height"
              >
                <span className="w-11 h-1 rounded-full bg-slate-400" />
              </div>
            </section>
          </div>
        )}
      </div>

      {/* ===================================================================== */}
      {/* DOWNLOAD CENTER / EXPORT MODAL                                        */}
      {/* ===================================================================== */}
      {exportModalOpen && (
        <div className="fixed inset-0 z-50 bg-slate-900/60 backdrop-blur-xs flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl border border-slate-200 max-w-3xl w-full shadow-2xl overflow-hidden">
            {/* Modal Header */}
            <div className="px-6 py-4 bg-gradient-to-r from-slate-900 via-indigo-950 to-slate-900 text-white flex items-center justify-between">
              <div>
                <h3 className="text-base font-bold">
                  Download Center &mdash; Exact{' '}
                  <code className="font-mono text-indigo-300">
                    G-offset.xlsx
                  </code>{' '}
                  Demo Format
                </h3>
                <p className="text-xs text-slate-300 mt-0.5">
                  Every downloaded workbook preserves the exact 23-column Sheet1
                  (blank Row 2, data from Row 3, text barcodes) + 21-column
                  Sheet2
                </p>
              </div>
              <button
                type="button"
                onClick={() => setExportModalOpen(false)}
                className="p-1.5 rounded-xl text-slate-400 hover:text-white hover:bg-white/10 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Modal Body */}
            <div className="p-6 space-y-5 max-h-[82vh] overflow-y-auto">
              {/* Scope, Layout, Filename & Sheet Picker */}
              <div className="p-4 rounded-2xl bg-slate-50 border border-slate-200 grid grid-cols-1 sm:grid-cols-2 gap-3.5">
                <div>
                  <label className="block text-xs font-bold text-slate-800 mb-1">
                    1. Select Tab / File Scope
                  </label>
                  <select
                    value={exportScope}
                    onChange={(e) => setExportScope(e.target.value)}
                    className="w-full px-3 py-2 text-xs font-semibold rounded-xl bg-white border border-slate-200 text-slate-800 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 cursor-pointer"
                  >
                    {activeFileTabId !== 'ALL_FILES' && activeFile && (
                      <>
                        <option value="ACTIVE_FILE">
                          All Checked Sheets in File (
                          {activeFile.sheets.filter((s) => s.included).length}/
                          {activeFile.sheets.length} Sheets &mdash;{' '}
                          {activeFile.fileName})
                        </option>
                        {activeFile.activeSheetTab &&
                          activeFile.activeSheetTab !== 'ALL' && (
                            <option value="ACTIVE_SHEET">
                              Single Active Sheet Tab Only (
                              {activeFile.activeSheetTab})
                            </option>
                          )}
                      </>
                    )}
                    {files.length >= 2 && (
                      <>
                        <option value="ALL_FILES_COMBINED">
                          All Open File Tabs &mdash; Combined into 1 G-offset
                          File ({files.length} Files)
                        </option>
                        <option value="ALL_FILES_SEPARATE">
                          All Open File Tabs &mdash; Download Separately
                          File-by-File ({files.length} Files)
                        </option>
                      </>
                    )}
                    <option value="CURRENT_VISIBLE_GRID">
                      Current Filtered Table View Only
                    </option>
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-bold text-slate-800 mb-1">
                    2. Workbook Sheet Structure
                  </label>
                  <select
                    value={exportLayout}
                    onChange={(e) => setExportLayout(e.target.value)}
                    className="w-full px-3 py-2 text-xs font-semibold rounded-xl bg-white border border-slate-200 text-slate-800 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 cursor-pointer"
                  >
                    <option value="combined">
                      Combine Selected Sheets into Sheet1 + Sheet2 (Exact Demo)
                    </option>
                    <option value="multitab">
                      Keep Each Buyer Sheet as Separate Tab + Sheet2
                    </option>
                  </select>
                </div>

                {/* Custom Output Filename Rename Box */}
                <div className="sm:col-span-2 pt-2.5 border-t border-slate-200/80">
                  <div className="flex flex-wrap items-center justify-between gap-2 mb-1">
                    <label className="text-xs font-bold text-slate-800">
                      3. Output File Name (Rename Before Download)
                    </label>
                    <button
                      type="button"
                      onClick={resetCustomOutputFilename}
                      className="text-[11px] font-semibold text-indigo-600 hover:underline cursor-pointer"
                    >
                      Reset to Default (G-Offset (...))
                    </button>
                  </div>
                  <div className="flex items-center gap-2">
                    <input
                      type="text"
                      value={modalCustomFilename}
                      onChange={(e) =>
                        handleModalOutputNameChange(e.target.value)
                      }
                      placeholder="e.g. G-Offset (543405 CB-10)"
                      className="flex-1 px-3 py-2 text-xs font-mono font-semibold rounded-xl bg-white border border-slate-200 text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                    />
                    <span className="text-[11px] text-slate-500 shrink-0">
                      Wastage adds{' '}
                      <code className="font-mono text-amber-700">
                        {' '}
                        Wastage.xlsx
                      </code>
                    </span>
                  </div>
                </div>

                {/* Interactive Sheet Picker */}
                <div className="sm:col-span-2 pt-2.5 border-t border-slate-200/80">
                  <div className="flex flex-wrap items-center justify-between gap-2 mb-1.5">
                    <span className="text-[11px] font-bold text-slate-700">
                      4. Choose Which Sheets to Include in Export (Both Sheets
                      Checked by Default):
                    </span>
                    <div className="flex items-center gap-2 text-[11px]">
                      <button
                        type="button"
                        onClick={() => setAllSheetsIncluded(true)}
                        className="font-semibold text-indigo-600 hover:underline cursor-pointer"
                      >
                        Select All Sheets
                      </button>
                      <span className="text-slate-300">|</span>
                      <button
                        type="button"
                        onClick={() => setAllSheetsIncluded(false)}
                        className="font-semibold text-slate-500 hover:underline cursor-pointer"
                      >
                        Uncheck All
                      </button>
                    </div>
                  </div>
                  <div className="flex flex-wrap gap-1.5">
                    {(activeFileTabId === 'ALL_FILES'
                      ? files
                      : [activeFile].filter(Boolean)
                    ).map((f) =>
                      f.sheets.map((s) => {
                        const rowCount = f.rows.filter(
                          (r) => r.sourceSheet === s.sheetName
                        ).length;
                        return (
                          <label
                            key={`${f.fileId}_${s.sheetName}`}
                            className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-xl border text-xs font-medium cursor-pointer transition ${
                              s.included
                                ? 'bg-indigo-50 border-indigo-300 text-indigo-900'
                                : 'bg-white border-slate-200 text-slate-400'
                            }`}
                          >
                            <input
                              type="checkbox"
                              checked={s.included}
                              onChange={(e) =>
                                toggleSheetInclusion(
                                  f.fileId,
                                  s.sheetName,
                                  e.target.checked
                                )
                              }
                              className="w-3.5 h-3.5 rounded border-slate-300 text-indigo-600 cursor-pointer"
                            />
                            <span>
                              {files.length > 1 ? `${f.fileName} → ` : ''}
                              {s.sheetName}
                            </span>
                            <span className="text-[10px] font-mono font-bold opacity-75">
                              ({rowCount} rows)
                            </span>
                          </label>
                        );
                      })
                    )}
                  </div>
                </div>
              </div>

              {/* Option 1: Main Booking File */}
              <div className="rounded-2xl border border-indigo-200 bg-indigo-50/30 p-4 space-y-3">
                <div>
                  <h4 className="text-sm font-bold text-slate-900">
                    Option 1: Main Booking File (
                    <code className="font-mono text-indigo-700">
                      G-offset.xlsx
                    </code>{' '}
                    Format &mdash; Base Qty)
                  </h4>
                  <p className="text-xs text-slate-600 mt-0.5">
                    Exports the exact{' '}
                    <code className="font-mono text-indigo-700">
                      G-offset.xlsx
                    </code>{' '}
                    schema where{' '}
                    <code className="font-mono">BreakDownQTY</code> (Column T)
                    contains the original buyer Base Quantities (0% wastage).
                  </p>
                </div>

                <div className="flex flex-wrap items-center justify-end gap-2 pt-1">
                  <button
                    type="button"
                    onClick={() => executeExportFromModal('main', 'xlsx')}
                    className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-bold bg-indigo-600 hover:bg-indigo-700 text-white shadow-xs transition cursor-pointer"
                  >
                    <span>Download Main G-offset File (.xlsx)</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => executeExportFromModal('main', 'csv')}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-white hover:bg-slate-100 text-slate-800 border border-slate-200 transition cursor-pointer"
                  >
                    <span>Download Main (.csv)</span>
                  </button>
                </div>
              </div>

              {/* Option 2: Separate Wastage File (Shown when Wastage % > 0) */}
              {modalWastageAllowed && (
                <>
                  <div className="rounded-2xl border border-amber-200 bg-amber-50/40 p-4 space-y-3">
                    <div className="flex flex-wrap items-start justify-between gap-2">
                      <div>
                        <h4 className="text-sm font-bold text-slate-900">
                          Option 2: Separate Wastage File (
                          <code className="font-mono text-amber-800">
                            G-offset.xlsx
                          </code>{' '}
                          Format)
                        </h4>
                        <p className="text-xs text-slate-600 mt-0.5">
                          Exports a separate{' '}
                          <code className="font-mono text-amber-800">
                            G-offset.xlsx
                          </code>{' '}
                          file formatted identically to your demo workbook, with
                          your auto-calculated Wastage % applied.
                        </p>
                      </div>
                      <div className="w-full sm:w-auto">
                        <label className="block text-[10px] font-bold uppercase text-amber-900 mb-0.5">
                          Wastage File Quantity Mode
                        </label>
                        <select
                          value={exportWastageMode}
                          onChange={(e) => setExportWastageMode(e.target.value)}
                          className="w-full sm:w-56 px-2.5 py-1.5 text-xs font-semibold rounded-xl bg-white border border-amber-300 text-slate-800 cursor-pointer"
                        >
                          <option value="extra">
                            Wastage Extra Pcs Only (Wastage Qty)
                          </option>
                          <option value="final">
                            Combined Qty (Base + Wastage %)
                          </option>
                          <option value="breakdown">
                            Detailed Wastage Breakdown Report
                          </option>
                        </select>
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center justify-end gap-2 pt-1">
                      <button
                        type="button"
                        onClick={() =>
                          executeExportFromModal('wastage', 'xlsx')
                        }
                        className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-bold bg-amber-600 hover:bg-amber-700 text-white shadow-xs transition cursor-pointer"
                      >
                        <span>Download Separate Wastage G-offset (.xlsx)</span>
                      </button>
                      <button
                        type="button"
                        onClick={() => executeExportFromModal('wastage', 'csv')}
                        className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-white hover:bg-slate-100 text-slate-800 border border-slate-200 transition cursor-pointer"
                      >
                        <span>Download Wastage (.csv)</span>
                      </button>
                    </div>
                  </div>

                  {/* Option 3: Download Both Separately */}
                  <div className="pt-2 border-t border-slate-200 flex flex-wrap items-center justify-between gap-3">
                    <span className="text-xs text-slate-500">
                      Download both the Main G-offset file and the Separate
                      Wastage G-offset file together:
                    </span>
                    <button
                      type="button"
                      onClick={executeBothExportsFromModal}
                      className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl text-xs sm:text-sm font-bold bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs transition cursor-pointer"
                    >
                      <span>Download Both G-offset Files Separately (.xlsx)</span>
                    </button>
                  </div>
                </>
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
export const TOOL_META = {
  paths: ['/tools/sumec-hangtag-automator'],
};