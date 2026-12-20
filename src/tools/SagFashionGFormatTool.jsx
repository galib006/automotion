import React, { useState, useMemo, useRef } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import Tesseract from 'tesseract.js';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Download,
  Undo2,
  Plus,
  Trash2,
  Search,
  ChevronDown,
  ChevronUp,
  X,
  AlertCircle,
  CheckCircle2,
  SlidersHorizontal,
} from 'lucide-react';

// Configure PDF.js worker
pdfjsLib.GlobalWorkerOptions.workerSrc = `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js`;

const SHEET1_HEADERS = [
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

const EMPTY_LEADING_INDICES = [0, 1, 2, 3, 4, 5, 6, 7, 8, 10, 12];

const INITIAL_COL_WIDTHS = SHEET1_HEADERS.map((_, i) => {
  if (i === 11) return 210;
  if (i === 14) return 220;
  if (i === 17) return 230;
  if (i === 18) return 280;
  if (i === 9) return 100;
  if (i === 13) return 95;
  if (i >= 19) return 85;
  return 105;
});

function cleanStr(val) {
  if (val === null || val === undefined) return '';
  return String(val).replace(/\r?\n/g, ' ').replace(/\s+/g, ' ').trim();
}

function extractNote(raw) {
  const s = cleanStr(raw);
  const m = s.match(/\(([^)]+)\)?/);
  return m ? m[1].replace(/\)+$/, '').trim() : '';
}

function resolveDescription(itemText, sheetName) {
  const cleanItem = cleanStr(itemText);
  if (cleanItem) return cleanItem;
  const lowerSheet = String(sheetName || '').toLowerCase();
  if (lowerSheet.includes('round') || lowerSheet.includes('ceceba')) {
    return 'ROUND Drawstring with silicon deepth ending';
  }
  if (lowerSheet.includes('tube') || lowerSheet.includes('bugatti')) {
    return 'Tube Drawstring with silicon deepth ending';
  }
  return cleanStr(sheetName) || 'Drawstring';
}

function makeId() {
  return typeof crypto !== 'undefined' && crypto.randomUUID
    ? crypto.randomUUID()
    : `row-${Date.now()}-${Math.random().toString(36).slice(2, 9)}`;
}

export default function SagFashionGFormatTool() {
  const fileInputRef = useRef(null);

  const [rowsData, setRowsData] = useState([]);
  const [undoStack, setUndoStack] = useState([]);
  const [activeOrderFilter, setActiveOrderFilter] = useState('');
  const [lastUploadedBaseName, setLastUploadedBaseName] = useState('Order');

  const [filePrefix, setFilePrefix] = useState('G');
  const [roundingMode, setRoundingMode] = useState('exact');
  const [hideEmptyCols, setHideEmptyCols] = useState(true);
  const [searchBox, setSearchBox] = useState('');
  const [clearColVal, setClearColVal] = useState('');

  const [ruleBuyer, setRuleBuyer] = useState('SAG-CCB-05');
  const [ruleRoundSample, setRuleRoundSample] = useState('DS000792');
  const [ruleOtherSample, setRuleOtherSample] = useState('DS000793');

  const [scopeAllSheets, setScopeAllSheets] = useState(true);
  const [middleFormatMode, setMiddleFormatMode] = useState(true);

  const [showSampleRules, setShowSampleRules] = useState(false);
  const [showEndingPanel, setShowEndingPanel] = useState(true);
  const [showSummaryPanel, setShowSummaryPanel] = useState(true);
  const [isDragging, setIsDragging] = useState(false);
  const [status, setStatus] = useState({ msg: '', isError: false, visible: false });
  const [colWidths, setColWidths] = useState(INITIAL_COL_WIDTHS);

  const showStatus = (msg, isError = false) => {
    setStatus({ msg, isError, visible: true });
  };

  const pushUndo = (currentRows) => {
    setUndoStack((prev) => {
      const next = [...prev, JSON.stringify(currentRows)];
      return next.length > 25 ? next.slice(next.length - 25) : next;
    });
  };

  const undoAction = () => {
    setUndoStack((prev) => {
      if (!prev.length) return prev;
      const last = prev[prev.length - 1];
      setRowsData(JSON.parse(last));
      showStatus('Undid last action.');
      return prev.slice(0, -1);
    });
  };

  const applyRounding = (val, mode = roundingMode) => {
    const num = parseFloat(val);
    if (isNaN(num)) return val;
    if (mode === 'round') return Math.ceil(num);
    if (mode === 'nearest') return Math.round(num);
    return Number.isInteger(num) ? num : parseFloat(num.toFixed(2));
  };

  const resolveSampleNo = (buyerCode, description, sheetName) => {
    const buyer = cleanStr(buyerCode).toUpperCase();
    const rBuyer = cleanStr(ruleBuyer).toUpperCase();
    const rRound = cleanStr(ruleRoundSample) || 'DS000792';
    const rOther = cleanStr(ruleOtherSample) || 'DS000793';

    const combined = `${description} ${sheetName}`.toLowerCase();
    const isRound = combined.includes('round');

    if (rBuyer && buyer === rBuyer) {
      return isRound ? rRound : rOther;
    }
    return isRound ? 'DS000707' : 'DS000708';
  };

  const handleRoundingChange = (newMode) => {
    setRoundingMode(newMode);
    setRowsData((prev) =>
      prev.map((r) => {
        if (r._rawQty !== undefined && r._rawQty !== '') {
          const nextCols = [...r.cols];
          nextCols[19] = String(applyRounding(r._rawQty, newMode));
          return { ...r, cols: nextCols };
        }
        return r;
      })
    );
  };

  const reapplySampleRules = (
    nextBuyer = ruleBuyer,
    nextRound = ruleRoundSample,
    nextOther = ruleOtherSample
  ) => {
    pushUndo(rowsData);
    const rBuyer = cleanStr(nextBuyer).toUpperCase();
    const rRound = cleanStr(nextRound) || 'DS000792';
    const rOther = cleanStr(nextOther) || 'DS000793';

    setRowsData((prev) =>
      prev.map((r) => {
        const buyer = cleanStr(r._buyerCode).toUpperCase();
        const combined = `${r.cols[18]} ${r._orderGroup}`.toLowerCase();
        const isRound = combined.includes('round');
        const nextSample = rBuyer && buyer === rBuyer
          ? isRound ? rRound : rOther
          : isRound ? 'DS000707' : 'DS000708';
        const nextCols = [...r.cols];
        nextCols[9] = nextSample;
        return { ...r, cols: nextCols };
      })
    );
    showStatus('Updated Sample No. rules across loaded rows.');
  };

  // Derived lists & filters
  const orderGroups = useMemo(
    () => [...new Set(rowsData.map((r) => r._orderGroup))],
    [rowsData]
  );

  const effectiveActiveOrder = useMemo(() => {
    if (!orderGroups.length) return '';
    return activeOrderFilter && orderGroups.includes(activeOrderFilter)
      ? activeOrderFilter
      : orderGroups[0];
  }, [orderGroups, activeOrderFilter]);

  const filteredRows = useMemo(() => {
    const q = searchBox.trim().toLowerCase();
    return rowsData.filter(
      (r) =>
        (!effectiveActiveOrder || r._orderGroup === effectiveActiveOrder) &&
        (!q || r.cols.some((c) => String(c).toLowerCase().includes(q)))
    );
  }, [rowsData, effectiveActiveOrder, searchBox]);

  const endingColorSummary = useMemo(() => {
    const pool = scopeAllSheets ? rowsData : filteredRows;
    const map = new Map();
    pool.forEach((r) => {
      const key = r._endingColor || '(No 2-Ending Color)';
      const q = parseFloat(r.cols[19]) || 0;
      if (!map.has(key)) {
        map.set(key, {
          key,
          sheets: new Set(),
          middleInput: r._middleInput || '',
          previewSet: new Set(),
          rows: 0,
          qty: 0,
        });
      }
      const item = map.get(key);
      item.sheets.add(r._orderGroup);
      if (r.cols[17]) item.previewSet.add(r.cols[17]);
      item.rows += 1;
      item.qty += q;
    });
    return [...map.values()];
  }, [rowsData, filteredRows, scopeAllSheets]);

  const descriptionSummary = useMemo(() => {
    const map = new Map();
    filteredRows.forEach((r) => {
      const q = parseFloat(r.cols[19]) || 0;
      const p = parseFloat(r.cols[21]) || 0;
      const key = `${r._orderGroup}||${r.cols[18]}`;
      if (!map.has(key)) {
        map.set(key, {
          key,
          order: r._orderGroup,
          desc: r.cols[18] || '(No Desc)',
          sampleNo: r.cols[9],
          price: r.cols[21],
          unit: r.cols[22],
          rows: 0,
          qty: 0,
          val: 0,
        });
      }
      const s = map.get(key);
      s.rows += 1;
      s.qty += q;
      s.val += q * p;
    });
    return [...map.values()];
  }, [filteredRows]);

  const kpis = useMemo(() => {
    let totalQty = 0;
    let totalVal = 0;
    filteredRows.forEach((r) => {
      const q = parseFloat(r.cols[19]) || 0;
      const p = parseFloat(r.cols[21]) || 0;
      totalQty += q;
      totalVal += q * p;
    });
    const uniqueArticles = new Set(filteredRows.map((r) => r.cols[14]).filter(Boolean)).size;
    const uniqueEnding = endingColorSummary.filter((item) => item.key !== '(No 2-Ending Color)').length;
    return {
      orders: orderGroups.length,
      rows: filteredRows.length,
      qty: totalQty,
      value: totalVal,
      articles: uniqueArticles,
      endingColors: uniqueEnding,
    };
  }, [filteredRows, orderGroups, endingColorSummary]);

  const filenamePreview = `${cleanStr(filePrefix) || 'G'} - ${effectiveActiveOrder || lastUploadedBaseName}.xlsx`;

  // File parsing helpers
  const parseSpreadsheetLocal = async (file) => {
    const buffer = await file.arrayBuffer();
    const wb = XLSX.read(buffer, { type: 'array' });
    const extracted = [];

    for (const sheetName of wb.SheetNames) {
      const ws = wb.Sheets[sheetName];
      const aoa = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
      if (!aoa || aoa.length < 2) continue;

      let headerIdx = -1;
      for (let r = 0; r < Math.min(aoa.length, 30); r++) {
        const line = aoa[r].map((c) => cleanStr(c).toLowerCase()).join(' ');
        if (line.includes('order no') || line.includes('quantity size')) {
          headerIdx = r;
          break;
        }
      }
      if (headerIdx === -1) continue;

      const hdr = aoa[headerIdx].map((c) => cleanStr(c).toLowerCase());
      const subHdr = (aoa[headerIdx + 1] || []).map((c) => cleanStr(c));
      const lenRow = (aoa[headerIdx + 2] || []).map((c) => cleanStr(c));

      const colBuyer = hdr.findIndex((h) => h === 'buyer');
      const colOrder = hdr.findIndex((h) => h.includes('order no') || h === 'po');
      const colArticle = hdr.findIndex((h) => h.includes('article') || h.includes('style'));
      const colItem = hdr.findIndex((h) => h === 'item' || h.includes('description'));
      const colDrawstring = hdr.findIndex((h) => h.includes('drawstring color'));
      const colEndingColor = hdr.findIndex(
        (h) => h.includes('2 ending silicon') || h.includes('ending color') || h === 'color'
      );
      const colMiddle = hdr.findIndex((h) => h.includes('middle silicon'));
      const colPrice = hdr.findIndex((h) => h.includes('unit price'));
      const colSizeStart = hdr.findIndex(
        (h) => h.includes('quantity size') || h.includes('size wize') || h.includes('size')
      );

      const sizeCols = [];
      let lastLen = '';
      if (colSizeStart !== -1) {
        const maxC = Math.max(subHdr.length, lenRow.length);
        for (let c = colSizeStart; c < maxC; c++) {
          const hVal = (hdr[c] || '').toLowerCase();
          if (c > colSizeStart && (hVal.includes('unit') || hVal.includes('total'))) break;
          const sz = subHdr[c];
          if (!sz) {
            if (sizeCols.length > 0 && !subHdr[c + 1]) break;
            continue;
          }
          let lv = lenRow[c];
          if (lv) {
            lv = String(lv).toLowerCase().includes('cm') ? lv : `${lv} cm`;
            lastLen = lv;
          } else {
            lv = lastLen;
          }
          sizeCols.push({ index: c, size: sz, length: lv });
        }
      }

      let defaultPrice = '';
      if (colPrice !== -1) {
        for (let r = headerIdx + 1; r <= headerIdx + 3 && r < aoa.length; r++) {
          const pv = cleanStr(aoa[r][colPrice]);
          if (pv && !isNaN(parseFloat(pv))) {
            defaultPrice = pv;
            break;
          }
        }
      }

      let lastBuyer = '';
      let lastOrder = '';
      let lastItem = '';
      const lowerSheet = sheetName.toLowerCase();
      const defaultPriceBySheet =
        lowerSheet.includes('round') || lowerSheet.includes('ceceba') ? '0.17' : '0.16';

      for (let r = headerIdx + 3; r < aoa.length; r++) {
        const row = aoa[r];
        if (!row) continue;
        const joined = row.map((c) => cleanStr(c)).join(' ').toLowerCase();
        if (
          joined.startsWith('g.total') ||
          joined.startsWith('total') ||
          joined.includes('from ashif')
        ) {
          break;
        }
        if (row.every((c) => cleanStr(c) === '')) continue;

        if (colBuyer !== -1 && cleanStr(row[colBuyer])) lastBuyer = cleanStr(row[colBuyer]);
        if (colOrder !== -1 && cleanStr(row[colOrder])) {
          lastOrder = cleanStr(row[colOrder]).split('.')[0];
        }
        if (colItem !== -1 && cleanStr(row[colItem])) lastItem = cleanStr(row[colItem]);

        const fullArticle = colArticle !== -1 ? cleanStr(row[colArticle]) : '';
        const drawstringColor = colDrawstring !== -1 ? cleanStr(row[colDrawstring]) : '';
        const endingSiliconColor = colEndingColor !== -1 ? cleanStr(row[colEndingColor]) : '';
        const rawMid = colMiddle !== -1 ? cleanStr(row[colMiddle]) : '';
        const articleNote = extractNote(fullArticle);

        if (!fullArticle && !drawstringColor && !endingSiliconColor) continue;

        const desc = resolveDescription(colItem !== -1 ? lastItem : '', sheetName);
        const sampleNo = resolveSampleNo(lastBuyer, desc, sheetName);

        const directMid =
          rawMid && !/pls\s*see\s*below|see\s*below|n\/a|none|-/i.test(rawMid) ? rawMid : '';
        const baseSilicon = endingSiliconColor || directMid || articleNote;
        const keyEntry8 = directMid
          ? baseSilicon
            ? `${baseSilicon} | Middle silicon (${directMid})`
            : `Middle silicon (${directMid})`
          : baseSilicon;

        const finalPrice = defaultPrice || defaultPriceBySheet;

        for (const sc of sizeCols) {
          const qtyVal = parseFloat(row[sc.index]);
          if (isNaN(qtyVal) || qtyVal <= 0) continue;

          const cols = Array(23).fill('');
          cols[9] = sampleNo;
          cols[11] = drawstringColor;
          cols[13] = lastOrder;
          cols[14] = fullArticle;
          cols[15] = sc.size;
          cols[16] = sc.length;
          cols[17] = keyEntry8;
          cols[18] = desc;
          cols[19] = String(applyRounding(qtyVal));
          cols[20] = 'PC';
          cols[21] = finalPrice;
          cols[22] = '/DZ';

          extracted.push({
            id: makeId(),
            _orderGroup: sheetName,
            _buyerCode: lastBuyer,
            _rawQty: qtyVal,
            _endingColor: endingSiliconColor,
            _baseSilicon: baseSilicon,
            _middleInput: directMid,
            cols,
          });
        }
      }
    }
    return extracted;
  };

  const parseRawTextLines = (text, groupName) => {
    const lines = text.split(/\r?\n/).map(cleanStr).filter(Boolean);
    const out = [];
    for (const line of lines) {
      const m = line.match(/\b(\d{1,5})\s*(pcs|pc|dz)?\b$/i);
      if (m && line.length > 6) {
        const q = parseFloat(m[1]);
        if (q > 0 && q < 100000) {
          const desc = resolveDescription('', groupName);
          const cols = Array(23).fill('');
          cols[9] = resolveSampleNo('', desc, groupName);
          cols[18] = desc;
          cols[19] = String(applyRounding(q));
          cols[20] = 'PC';
          cols[21] = '0.17';
          cols[22] = '/DZ';
          out.push({
            id: makeId(),
            _orderGroup: groupName,
            _buyerCode: '',
            _rawQty: q,
            _endingColor: '',
            _baseSilicon: '',
            _middleInput: '',
            cols,
          });
        }
      }
    }
    return out;
  };

  const parsePdfLocal = async (file) => {
    const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
    let text = '';
    for (let p = 1; p <= pdf.numPages; p++) {
      const page = await pdf.getPage(p);
      const content = await page.getTextContent();
      text += content.items.map((i) => i.str).join(' ') + '\n';
    }
    return parseRawTextLines(text, file.name.replace(/\.pdf$/i, ''));
  };

    const parseImageOcrLocal = async (file) => {
    showStatus(
      `Image OCR is disabled because tesseract.js is not installed. Please upload Excel, CSV, or PDF for ${file.name}.`,
      true
    );
    return [];
  };


  const handleFiles = async (fileList) => {
    if (!fileList || !fileList.length) return;
    pushUndo(rowsData);
    const newRows = [];
    const files = Array.from(fileList);
    setLastUploadedBaseName(files[0].name.replace(/\.[^.]+$/, ''));

    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      const ext = f.name.split('.').pop().toLowerCase();
      showStatus(`Parsing (${i + 1}/${files.length}): ${f.name} locally...`);
      try {
        if (['xlsx', 'xls', 'csv'].includes(ext)) {
          newRows.push(...(await parseSpreadsheetLocal(f)));
        } else if (ext === 'pdf') {
          newRows.push(...(await parsePdfLocal(f)));
        } else if (['png', 'jpg', 'jpeg', 'webp'].includes(ext)) {
          newRows.push(...(await parseImageOcrLocal(f)));
        }
      } catch (err) {
        console.error(err);
        showStatus(`Error reading ${f.name}: ${err.message}`, true);
      }
    }

    if (newRows.length) {
      setRowsData(newRows);
      const groups = [...new Set(newRows.map((r) => r._orderGroup))];
      setActiveOrderFilter(groups[0] || '');
      showStatus(`Parsed ${newRows.length} rows across ${groups.length} sheet(s) locally.`);
    } else {
      showStatus('No rows detected. Check file format.', true);
    }
  };

  // Editing handlers
  const updateCell = (id, ci, val) => {
    pushUndo(rowsData);
    setRowsData((prev) =>
      prev.map((r) => {
        if (r.id !== id) return r;
        const nextCols = [...r.cols];
        nextCols[ci] = val;
        return {
          ...r,
          cols: nextCols,
          _rawQty: ci === 19 ? parseFloat(val) || 0 : r._rawQty,
          _endingColor: ci === 11 ? val : r._endingColor,
        };
      })
    );
  };

  const applyMiddleSiliconForEndingColor = (endingKey, middleVal) => {
    pushUndo(rowsData);
    const trimmed = cleanStr(middleVal);
    const formattedMid = trimmed
      ? middleFormatMode
        ? `Middle silicon (${trimmed})`
        : trimmed
      : '';

    setRowsData((prev) =>
      prev.map((r) => {
        const key = r._endingColor || '(No 2-Ending Color)';
        if (key !== endingKey) return r;
        const base = cleanStr(r._baseSilicon);
        const nextCols = [...r.cols];
        if (!formattedMid) nextCols[17] = base;
        else if (!base) nextCols[17] = formattedMid;
        else nextCols[17] = `${base} | ${formattedMid}`;
        return { ...r, _middleInput: trimmed, cols: nextCols };
      })
    );
  };

  const bulkUpdateGroup = (order, desc, colIdx, val) => {
    pushUndo(rowsData);
    setRowsData((prev) =>
      prev.map((r) => {
        if (r._orderGroup === order && (r.cols[18] || '(No Desc)') === desc) {
          const nextCols = [...r.cols];
          nextCols[colIdx] = val;
          return { ...r, cols: nextCols };
        }
        return r;
      })
    );
  };

  const clearColumnByIndex = (colIdx) => {
    if (isNaN(colIdx) || colIdx < 0 || colIdx > 22) return;
    pushUndo(rowsData);
    const visibleIds = new Set(filteredRows.map((r) => r.id));
    setRowsData((prev) =>
      prev.map((r) => {
        if (!visibleIds.has(r.id)) return r;
        const nextCols = [...r.cols];
        nextCols[colIdx] = '';
        return {
          ...r,
          cols: nextCols,
          _endingColor: colIdx === 11 ? '' : r._endingColor,
          _baseSilicon: colIdx === 17 ? '' : r._baseSilicon,
          _middleInput: colIdx === 17 ? '' : r._middleInput,
          _rawQty: colIdx === 19 ? 0 : r._rawQty,
        };
      })
    );
    showStatus(`Cleared column ${SHEET1_HEADERS[colIdx]} for active tab (Undo available).`);
  };

  const addEmptyRow = () => {
    pushUndo(rowsData);
    const cols = Array(23).fill('');
    cols[20] = 'PC';
    cols[22] = '/DZ';
    const grp = effectiveActiveOrder || 'Manual';
    setRowsData((prev) => [
      ...prev,
      {
        id: makeId(),
        _orderGroup: grp,
        _buyerCode: '',
        _rawQty: 0,
        _endingColor: '',
        _baseSilicon: '',
        _middleInput: '',
        cols,
      },
    ]);
  };

  const deleteRow = (id) => {
    pushUndo(rowsData);
    setRowsData((prev) => prev.filter((r) => r.id !== id));
  };

  const clearAllData = () => {
    if (!rowsData.length) return;
    pushUndo(rowsData);
    setRowsData([]);
    setActiveOrderFilter('');
  };

  const startResize = (e, colIdx) => {
    e.preventDefault();
    const startX = e.pageX;
    const startW = colWidths[colIdx];
    const onMove = (mv) => {
      const nextW = Math.max(70, startW + (mv.pageX - startX));
      setColWidths((prev) => {
        const copy = [...prev];
        copy[colIdx] = nextW;
        return copy;
      });
    };
    const onUp = () => {
      window.removeEventListener('mousemove', onMove);
      window.removeEventListener('mouseup', onUp);
    };
    window.addEventListener('mousemove', onMove);
    window.addEventListener('mouseup', onUp);
  };

  // Exports
  const buildWorkbook = (rowsSubset) => {
    const wb = XLSX.utils.book_new();
    const ws1 = XLSX.utils.aoa_to_sheet([
      SHEET1_HEADERS,
      Array(23).fill(''),
      ...rowsSubset.map((r) => r.cols),
    ]);
    ws1['!cols'] = colWidths.map((w) => ({ wpx: w }));
    XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([SHEET2_HEADERS]), 'Sheet2');
    return wb;
  };

  const exportCurrentXlsx = () => {
    if (!filteredRows.length) return showStatus('Nothing to export.', true);
    const prefix = cleanStr(filePrefix) || 'G';
    XLSX.writeFile(
      buildWorkbook(filteredRows),
      `${prefix} - ${effectiveActiveOrder || lastUploadedBaseName}.xlsx`
    );
  };

  const exportSeparateXlsx = () => {
    if (!rowsData.length) return showStatus('Nothing to export.', true);
    const prefix = cleanStr(filePrefix) || 'G';
    orderGroups.forEach((g) => {
      XLSX.writeFile(
        buildWorkbook(rowsData.filter((r) => r._orderGroup === g)),
        `${prefix} - ${g}.xlsx`
      );
    });
  };

  const exportCsv = () => {
    if (!filteredRows.length) return showStatus('Nothing to export.', true);
    const csv = XLSX.utils.sheet_to_csv(
      XLSX.utils.aoa_to_sheet([
        SHEET1_HEADERS,
        Array(23).fill(''),
        ...filteredRows.map((r) => r.cols),
      ])
    );
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8;' }));
    a.download = `${cleanStr(filePrefix) || 'G'} - ${effectiveActiveOrder || lastUploadedBaseName}.csv`;
    a.click();
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased p-4 sm:p-6 space-y-5">
      <div className="max-w-[1600px] mx-auto space-y-5">
        {/* Hero Header Card */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/sag"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-200 hover:text-white transition"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Sag Fashion
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-11 h-11 rounded-2xl bg-indigo-600/90 flex items-center justify-center font-bold text-lg shadow-lg border border-indigo-400/30">
                  G
                </div>
                <div>
                  <h1 className="text-xl sm:text-2xl font-bold tracking-tight">
                    WorkOrder to G-Format Automator
                  </h1>
                  <p className="text-xs sm:text-sm text-indigo-200/90">
                    100% Local • Exact 2-Ending Silicon KeyEntry8 • Dynamic Sheet Tabs • 1-Click Clear Col
                  </p>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={exportCurrentXlsx}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold shadow-sm transition cursor-pointer"
              >
                <FileSpreadsheet className="w-4 h-4" />
                Export Active Tab (.xlsx)
              </button>
              <button
                type="button"
                onClick={exportSeparateXlsx}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold shadow-sm transition cursor-pointer"
              >
                <Download className="w-4 h-4" />
                Export All Tabs (.xlsx)
              </button>
              <button
                type="button"
                onClick={exportCsv}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-slate-800 hover:bg-slate-700 text-white border border-slate-700 text-xs font-medium transition cursor-pointer"
              >
                Export CSV
              </button>
            </div>
          </div>
        </div>

        {/* Upload + Settings */}
        <div className="grid grid-cols-1 lg:grid-cols-12 gap-4">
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
              if (e.dataTransfer.files.length) handleFiles(e.dataTransfer.files);
            }}
            className={`lg:col-span-7 bg-white rounded-2xl border-2 border-dashed p-5 sm:p-6 flex flex-col sm:flex-row items-center justify-between gap-4 transition cursor-pointer shadow-xs ${
              isDragging
                ? 'border-indigo-500 bg-indigo-50/50'
                : 'border-slate-300 hover:border-indigo-400'
            }`}
          >
            <div className="flex items-center gap-4">
              <div className="w-12 h-12 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center shrink-0">
                <Upload className="w-6 h-6" />
              </div>
              <div>
                <h2 className="text-sm font-semibold text-slate-800">
                  Drop buyer work order files here, or click to browse
                </h2>
                <p className="text-xs text-slate-500 mt-0.5">
                  Supports <span className="font-mono font-medium">.xlsx, .xls, .csv, .pdf, .png, .jpg, .webp</span>
                </p>
              </div>
            </div>
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept=".xlsx,.xls,.csv,.pdf,.png,.jpg,.jpeg,.webp"
              className="hidden"
              onChange={(e) => {
                handleFiles(e.target.files);
                e.target.value = '';
              }}
            />
            <span className="px-3.5 py-2 rounded-xl bg-slate-900 hover:bg-indigo-600 text-white text-xs font-medium shrink-0 transition">
              Browse Files
            </span>
          </div>

          <div className="lg:col-span-5 bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs flex flex-col justify-between gap-3">
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase tracking-wide mb-1">
                  File Name Prefix
                </label>
                <input
                  type="text"
                  value={filePrefix}
                  onChange={(e) => setFilePrefix(e.target.value)}
                  className="w-full px-3 py-2 text-sm rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 font-mono"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 uppercase tracking-wide mb-1">
                  Rounding Mode
                </label>
                <select
                  value={roundingMode}
                  onChange={(e) => handleRoundingChange(e.target.value)}
                  className="w-full px-3 py-2 text-sm rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                >
                  <option value="exact">Exact (Actual)</option>
                  <option value="round">Round Up (Ceil)</option>
                  <option value="nearest">Nearest Integer</option>
                </select>
              </div>
            </div>
            <div className="flex flex-wrap items-center justify-between gap-2 text-xs pt-1">
              <div className="text-slate-500">
                Output:{' '}
                <span className="font-mono font-semibold text-slate-800 bg-slate-100 px-2 py-0.5 rounded-lg">
                  {filenamePreview}
                </span>
              </div>
              <label className="inline-flex items-center gap-1.5 cursor-pointer text-slate-600 select-none">
                <input
                  type="checkbox"
                  checked={hideEmptyCols}
                  onChange={(e) => setHideEmptyCols(e.target.checked)}
                  className="rounded text-indigo-600 focus:ring-indigo-500"
                />
                <span>Hide empty cols</span>
              </label>
            </div>
          </div>
        </div>

        {/* Buyer Sample No Rules */}
        <div className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
          <button
            type="button"
            onClick={() => setShowSampleRules((v) => !v)}
            className="w-full px-5 py-3 bg-slate-50/90 hover:bg-slate-100/80 flex items-center justify-between text-left transition cursor-pointer"
          >
            <span className="inline-flex items-center gap-2 text-xs font-semibold text-slate-800">
              <SlidersHorizontal className="w-3.5 h-3.5 text-indigo-600" />
              Buyer Sample No. Rules ({ruleBuyer}: Round = {ruleRoundSample}, Other = {ruleOtherSample})
            </span>
            {showSampleRules ? (
              <ChevronUp className="w-4 h-4 text-slate-500" />
            ) : (
              <ChevronDown className="w-4 h-4 text-slate-500" />
            )}
          </button>
          {showSampleRules && (
            <div className="p-4 border-t border-slate-200/90 grid grid-cols-1 sm:grid-cols-3 gap-3 text-xs">
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                  Buyer Code
                </label>
                <input
                  type="text"
                  value={ruleBuyer}
                  onChange={(e) => {
                    setRuleBuyer(e.target.value);
                    reapplySampleRules(e.target.value, ruleRoundSample, ruleOtherSample);
                  }}
                  className="w-full px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 font-mono"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                  Round Drawstring Sample No.
                </label>
                <input
                  type="text"
                  value={ruleRoundSample}
                  onChange={(e) => {
                    setRuleRoundSample(e.target.value);
                    reapplySampleRules(ruleBuyer, e.target.value, ruleOtherSample);
                  }}
                  className="w-full px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 font-mono"
                />
              </div>
              <div>
                <label className="block text-[11px] font-semibold text-slate-500 mb-1">
                  Other Drawstring Sample No.
                </label>
                <input
                  type="text"
                  value={ruleOtherSample}
                  onChange={(e) => {
                    setRuleOtherSample(e.target.value);
                    reapplySampleRules(ruleBuyer, ruleRoundSample, e.target.value);
                  }}
                  className="w-full px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 font-mono"
                />
              </div>
            </div>
          )}
        </div>

        {/* Status Bar */}
        {status.visible && (
          <div
            className={`rounded-2xl px-4 py-3 text-xs font-medium flex items-center justify-between border ${
              status.isError
                ? 'bg-red-50 border-red-200 text-red-800'
                : 'bg-indigo-50 border-indigo-200 text-indigo-900'
            }`}
          >
            <div className="flex items-center gap-2">
              {status.isError ? (
                <AlertCircle className="w-4 h-4 shrink-0" />
              ) : (
                <CheckCircle2 className="w-4 h-4 shrink-0" />
              )}
              <span>{status.msg}</span>
            </div>
            <button
              type="button"
              onClick={() => setStatus((s) => ({ ...s, visible: false }))}
              className="p-0.5 hover:opacity-70 cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        )}

        {/* KPI Cards */}
        <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3">
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
            <div className="text-[11px] font-semibold text-slate-500 uppercase tracking-wide">
              Sheets / Tabs
            </div>
            <div className="text-xl font-bold font-mono text-slate-900 mt-1">
              {kpis.orders}
            </div>
          </div>
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
            <div className="text-[11px] font-semibold text-slate-500 uppercase tracking-wide">
              Tab Rows
            </div>
            <div className="text-xl font-bold font-mono text-slate-900 mt-1">
              {kpis.rows}
            </div>
          </div>
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
            <div className="text-[11px] font-semibold text-slate-500 uppercase tracking-wide">
              Tab QTY
            </div>
            <div className="text-xl font-bold font-mono text-indigo-600 mt-1">
              {kpis.qty.toLocaleString()}
            </div>
          </div>
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
            <div className="text-[11px] font-semibold text-slate-500 uppercase tracking-wide">
              Est. Value ($)
            </div>
            <div className="text-xl font-bold font-mono text-emerald-600 mt-1">
              {kpis.value.toFixed(2)}
            </div>
          </div>
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
            <div className="text-[11px] font-semibold text-slate-500 uppercase tracking-wide">
              Unique Articles
            </div>
            <div className="text-xl font-bold font-mono text-slate-900 mt-1">
              {kpis.articles}
            </div>
          </div>
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
            <div className="text-[11px] font-semibold text-slate-500 uppercase tracking-wide">
              Unique 2-Ending
            </div>
            <div className="text-xl font-bold font-mono text-indigo-600 mt-1">
              {kpis.endingColors}
            </div>
          </div>
        </div>

        {/* 2 Ending Silicon Color Summary */}
        <div className="bg-white rounded-2xl border border-indigo-200/90 shadow-xs overflow-hidden">
          <button
            type="button"
            onClick={() => setShowEndingPanel((v) => !v)}
            className="w-full px-5 py-3 bg-indigo-50/70 hover:bg-indigo-100/70 flex items-center justify-between text-left transition cursor-pointer"
          >
            <span className="text-sm font-semibold text-indigo-950">
              2 Ending Silicon Color Summary (Dynamic Unique Pool → Middle Silicon Input)
            </span>
            {showEndingPanel ? (
              <ChevronUp className="w-4 h-4 text-indigo-700" />
            ) : (
              <ChevronDown className="w-4 h-4 text-indigo-700" />
            )}
          </button>
          {showEndingPanel && (
            <div className="p-4 border-t border-indigo-100 space-y-3 overflow-x-auto">
              <div className="flex flex-wrap items-center gap-4 text-[11px] text-slate-600">
                <label className="inline-flex items-center gap-1.5 text-indigo-950 font-semibold cursor-pointer">
                  <input
                    type="checkbox"
                    checked={scopeAllSheets}
                    onChange={(e) => setScopeAllSheets(e.target.checked)}
                    className="rounded text-indigo-600"
                  />
                  <span>Pool all loaded sheets (shows every unique 2-ending color regardless of active tab)</span>
                </label>
                <label className="inline-flex items-center gap-1.5 text-indigo-900 font-medium cursor-pointer">
                  <input
                    type="checkbox"
                    checked={middleFormatMode}
                    onChange={(e) => setMiddleFormatMode(e.target.checked)}
                    className="rounded text-indigo-600"
                  />
                  <span>
                    Format as <code className="font-mono bg-indigo-50 px-1 rounded">Middle silicon (value)</code>
                  </span>
                </label>
              </div>
              <table className="w-full text-xs text-left border-collapse">
                <thead>
                  <tr className="bg-slate-50/90 text-slate-700">
                    <th className="p-2.5 border-b border-slate-200 w-56">2 Ending Silicon Color (Unique)</th>
                    <th className="p-2.5 border-b border-slate-200 w-40">Sheets</th>
                    <th className="p-2.5 border-b border-slate-200">Middle Silicon Color Input (Updates KeyEntry8)</th>
                    <th className="p-2.5 border-b border-slate-200 w-52">Current KeyEntry8 Preview</th>
                    <th className="p-2.5 border-b border-slate-200 text-right w-16">Rows</th>
                    <th className="p-2.5 border-b border-slate-200 text-right w-24">Total Qty</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {endingColorSummary.length === 0 ? (
                    <tr>
                      <td colSpan={6} className="p-6 text-center text-slate-400">
                        Upload a buyer file to summarize 2 ending silicon colors.
                      </td>
                    </tr>
                  ) : (
                    endingColorSummary.map((item) => (
                      <tr key={item.key} className="hover:bg-indigo-50/40">
                        <td className="p-2.5 font-medium text-slate-800">{item.key}</td>
                        <td className="p-2.5 text-slate-600">{[...item.sheets].join(', ')}</td>
                        <td className="p-1.5">
                          <input
                            type="text"
                            value={item.middleInput}
                            placeholder="Type middle silicon color..."
                            onChange={(e) =>
                              applyMiddleSiliconForEndingColor(item.key, e.target.value)
                            }
                            className="w-full px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 text-xs"
                          />
                        </td>
                        <td className="p-2.5 text-slate-600 font-mono">
                          {[...item.previewSet].join(', ') || '-'}
                        </td>
                        <td className="p-2.5 text-right font-mono">{item.rows}</td>
                        <td className="p-2.5 text-right font-mono font-semibold text-indigo-700">
                          {item.qty.toLocaleString()}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          )}
        </div>

        {/* Unique Description Summary */}
        <div className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
          <button
            type="button"
            onClick={() => setShowSummaryPanel((v) => !v)}
            className="w-full px-5 py-3 bg-slate-50/90 hover:bg-slate-100/80 flex items-center justify-between text-left transition cursor-pointer"
          >
            <span className="text-sm font-semibold text-slate-800">
              Unique Description Summary (Editable Description, Sample No & Price)
            </span>
            {showSummaryPanel ? (
              <ChevronUp className="w-4 h-4 text-slate-500" />
            ) : (
              <ChevronDown className="w-4 h-4 text-slate-500" />
            )}
          </button>
          {showSummaryPanel && (
            <div className="p-4 border-t border-slate-200/90 overflow-x-auto">
              <table className="w-full text-xs text-left border-collapse">
                <thead>
                  <tr className="bg-slate-50/90 text-slate-700">
                    <th className="p-2.5 border-b border-slate-200 w-40">Order / Sheet</th>
                    <th className="p-2.5 border-b border-slate-200">Description (KeyEntry9) — Editable</th>
                    <th className="p-2.5 border-b border-slate-200 w-32">Sample No (Col J)</th>
                    <th className="p-2.5 border-b border-slate-200 w-24">Price (Col V)</th>
                    <th className="p-2.5 border-b border-slate-200 w-20">Unit (Col W)</th>
                    <th className="p-2.5 border-b border-slate-200 text-right w-16">Rows</th>
                    <th className="p-2.5 border-b border-slate-200 text-right w-24">Total Qty</th>
                    <th className="p-2.5 border-b border-slate-200 text-right w-24">Total Value</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {descriptionSummary.length === 0 ? (
                    <tr>
                      <td colSpan={8} className="p-6 text-center text-slate-400">
                        Upload a buyer file to see summary.
                      </td>
                    </tr>
                  ) : (
                    descriptionSummary.map((s) => (
                      <tr key={s.key} className="hover:bg-slate-50">
                        <td className="p-2.5 font-medium text-slate-800">{s.order}</td>
                        <td className="p-1.5">
                          <input
                            type="text"
                            value={s.desc}
                            onChange={(e) =>
                              bulkUpdateGroup(s.order, s.desc, 18, e.target.value)
                            }
                            className="w-full px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 text-xs"
                          />
                        </td>
                        <td className="p-1.5">
                          <input
                            type="text"
                            value={s.sampleNo}
                            onChange={(e) =>
                              bulkUpdateGroup(s.order, s.desc, 9, e.target.value)
                            }
                            className="w-full px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 text-xs font-mono"
                          />
                        </td>
                        <td className="p-1.5">
                          <input
                            type="text"
                            value={s.price}
                            onChange={(e) =>
                              bulkUpdateGroup(s.order, s.desc, 21, e.target.value)
                            }
                            className="w-full px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 text-xs font-mono"
                          />
                        </td>
                        <td className="p-1.5">
                          <input
                            type="text"
                            value={s.unit}
                            onChange={(e) =>
                              bulkUpdateGroup(s.order, s.desc, 22, e.target.value)
                            }
                            className="w-full px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 text-xs font-mono"
                          />
                        </td>
                        <td className="p-2.5 text-right font-mono">{s.rows}</td>
                        <td className="p-2.5 text-right font-mono font-semibold text-indigo-700">
                          {s.qty.toLocaleString()}
                        </td>
                        <td className="p-2.5 text-right font-mono font-semibold text-emerald-700">
                          {s.val.toFixed(2)}
                        </td>
                      </tr>
                    ))
                  )}
                </tbody>
              </table>
            </div>
          )}
        </div>

        {/* Dynamic Sheet Tabs & Actions Toolbar */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs flex flex-wrap items-center justify-between gap-3">
          <div className="flex flex-wrap items-center gap-1.5">
            {orderGroups.length === 0 ? (
              <span className="text-xs text-slate-400">No sheet tabs loaded.</span>
            ) : (
              orderGroups.map((g) => {
                const cnt = rowsData.filter((r) => r._orderGroup === g).length;
                const active = effectiveActiveOrder === g;
                return (
                  <button
                    key={g}
                    type="button"
                    onClick={() => setActiveOrderFilter(g)}
                    className={`px-3 py-1.5 rounded-xl text-xs font-semibold transition cursor-pointer ${
                      active
                        ? 'bg-indigo-600 text-white shadow-xs'
                        : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                    }`}
                  >
                    {g} ({cnt})
                  </button>
                );
              })
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <select
              value={clearColVal}
              onChange={(e) => setClearColVal(e.target.value)}
              className="px-2.5 py-1.5 text-xs rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
            >
              <option value="">1-Click Clear Column...</option>
              {SHEET1_HEADERS.map((h, i) => (
                <option key={i} value={i}>
                  Col {i + 1}: {h}
                </option>
              ))}
            </select>
            <button
              type="button"
              onClick={() => {
                if (clearColVal !== '') clearColumnByIndex(parseInt(clearColVal, 10));
              }}
              className="px-3 py-1.5 rounded-xl bg-amber-50 hover:bg-amber-100 text-amber-800 border border-amber-200 text-xs font-medium transition cursor-pointer"
            >
              Clear Col
            </button>
            <div className="relative">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                placeholder="Search any column..."
                value={searchBox}
                onChange={(e) => setSearchBox(e.target.value)}
                className="pl-8 pr-3 py-1.5 text-xs rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 w-44 sm:w-56"
              />
            </div>
            <button
              type="button"
              onClick={addEmptyRow}
              className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-slate-900 hover:bg-indigo-600 text-white text-xs font-medium transition cursor-pointer"
            >
              <Plus className="w-3.5 h-3.5" />
              Row
            </button>
            <button
              type="button"
              onClick={undoAction}
              disabled={!undoStack.length}
              className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 disabled:opacity-40 text-slate-700 text-xs font-medium transition cursor-pointer"
            >
              <Undo2 className="w-3.5 h-3.5" />
              Undo
            </button>
            <button
              type="button"
              onClick={clearAllData}
              className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-red-50 hover:bg-red-100 text-red-700 text-xs font-medium transition cursor-pointer"
            >
              <Trash2 className="w-3.5 h-3.5" />
              Clear All
            </button>
          </div>
        </div>

        {/* 23-Column Editable & Resizable Grid */}
        <div className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-auto max-h-[60vh]">
          <table className="border-separate border-spacing-0 w-max min-w-full text-[12.5px]">
            <thead>
              <tr>
                <th className="sticky top-0 z-20 bg-slate-900 text-slate-50 font-semibold text-center px-2 py-2 border-r border-slate-700 border-b-2 border-indigo-500 w-10">
                  #
                </th>
                {SHEET1_HEADERS.map((h, i) => {
                  const hidden = hideEmptyCols && EMPTY_LEADING_INDICES.includes(i);
                  if (hidden) return null;
                  return (
                    <th
                      key={i}
                      style={{ width: colWidths[i] }}
                      className="sticky top-0 z-20 bg-slate-900 text-slate-50 font-semibold text-left px-2.5 py-2 border-r border-slate-700 border-b-2 border-indigo-500 whitespace-nowrap select-none relative"
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span>{h}</span>
                        <button
                          type="button"
                          title={`Clear ${h}`}
                          onClick={() => clearColumnByIndex(i)}
                          className="text-[10px] px-1.5 py-0.5 rounded bg-slate-800 hover:bg-red-700 text-red-300 hover:text-white border border-slate-600 hover:border-red-500 transition cursor-pointer"
                        >
                          Clear
                        </button>
                      </div>
                      <div
                        onMouseDown={(e) => startResize(e, i)}
                        className="absolute right-0 top-0 w-1.5 h-full cursor-col-resize hover:bg-indigo-400"
                      />
                    </th>
                  );
                })}
                <th className="sticky top-0 z-20 bg-slate-900 text-slate-50 font-semibold text-center px-2 py-2 border-b-2 border-indigo-500 w-11">
                  Del
                </th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {filteredRows.length === 0 ? (
                <tr>
                  <td colSpan={25} className="p-10 text-center text-slate-400">
                    No rows to display. Upload a buyer Excel/PDF/Image file.
                  </td>
                </tr>
              ) : (
                filteredRows.map((row, idx) => (
                  <tr
                    key={row.id}
                    className="even:bg-slate-50/70 hover:bg-indigo-50/40 transition-colors"
                  >
                    <td className="text-center text-slate-400 font-mono text-[11px] bg-slate-50/90 border-r border-slate-200 px-1.5">
                      {idx + 1}
                    </td>
                    {row.cols.map((val, ci) => {
                      const hidden = hideEmptyCols && EMPTY_LEADING_INDICES.includes(ci);
                      if (hidden) return null;
                      const isMono = ci === 9 || ci === 13 || ci === 15 || ci === 16 || ci >= 19;
                      return (
                        <td
                          key={ci}
                          style={{ width: colWidths[ci] }}
                          className="p-0 border-r border-slate-200"
                        >
                          <input
                            type="text"
                            value={val ?? ''}
                            onChange={(e) => updateCell(row.id, ci, e.target.value)}
                            className={`w-full h-full px-2 py-1.5 border-none bg-transparent focus:bg-indigo-50 focus:outline-none focus:ring-1 focus:ring-inset focus:ring-indigo-500 text-[12.5px] text-slate-900 ${
                              isMono ? 'font-mono' : ''
                            }`}
                          />
                        </td>
                      );
                    })}
                    <td className="text-center border-slate-200">
                      <button
                        type="button"
                        onClick={() => deleteRow(row.id)}
                        className="text-red-500 hover:text-red-700 font-bold px-2 py-1 cursor-pointer"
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
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/sag-fashion-g-format'],
};
