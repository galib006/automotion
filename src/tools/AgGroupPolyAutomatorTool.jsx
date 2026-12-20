import React, { useState, useRef, useMemo, useCallback } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import {
  ArrowLeft,
  Layers,
  Settings,
  Download,
  Sliders,
  X,
  UploadCloud,
  FileText,
  Copy,
  Check,
  BadgeCheck,
  MapPin,
  ListFilter,
  Plus,
  Trash2,
  Trash,
  FileSpreadsheet,
} from 'lucide-react';

// Configure PDF.js worker using the installed pdfjs-dist package
pdfjsLib.GlobalWorkerOptions.workerSrc = `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/${pdfjsLib.version || '3.11.174'}/pdf.worker.min.js`;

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

const MAIN_COLS = [
  { key: 'SampleNo', label: 'SampleNo (Col J)', width: 120 },
  { key: 'KeyEntry1', label: 'Style / KeyEntry1 (K)', width: 125 },
  { key: 'KeyEntry2', label: 'Color / KeyEntry2 (L)', width: 110 },
  { key: 'KeyEntry6', label: 'Sizes / KeyEntry6 (P)', width: 115 },
  { key: 'KeyEntry9', label: 'Description / KeyEntry9 (S)', width: 280 },
  { key: 'orderQty', label: 'Order Qty (Ref)', width: 95, refOnly: true },
  { key: 'BreakDownQTY', label: 'Booking Qty (Col T)', width: 115 },
  { key: 'Base', label: 'Base (U)', width: 70 },
  { key: 'Price', label: 'Price (V)', width: 80 },
  { key: 'PriceUnit', label: 'Unit (W)', width: 70 },
];

const DEFAULT_PRICE_MAP = `[
  {"match": "62", "w": "40", "price": 0.82, "unit": "/DZ"},
  {"match": "66", "w": "42", "price": 0.89, "unit": "/DZ"},
  {"match": "72", "w": "45", "price": 1.04, "unit": "/DZ"}
]`;

function formatDescription(itemType, measText) {
  const baseItem = (itemType || 'PE Polybag').split('-')[0].trim() || 'PE Polybag';
  const lMatch = measText.match(/L[\s\-]*(\d+(?:\.\d+)?)/i);
  const fMatch =
    measText.match(/(\d+(?:\.\d+)?)\s*(?:cm)?\s*flap/i) ||
    measText.match(/F[\s\-]*(\d+(?:\.\d+)?)/i);
  const wMatch =
    measText.match(/Width[\s\-]*(\d+(?:\.\d+)?)/i) ||
    measText.match(/W[\s\-]*(\d+(?:\.\d+)?)/i);

  if (lMatch && wMatch) {
    const fPart = fMatch ? ` + F-${fMatch[1]}` : '';
    return `${baseItem} (L${lMatch[1]}${fPart} × W-${wMatch[1]}) cm`;
  }
  return measText ? `${baseItem} ${measText}`.trim() : baseItem;
}

function getPriceForMeasurement(desc, priceMapJson) {
  try {
    const rules = JSON.parse(priceMapJson);
    for (const r of rules) {
      if (desc.includes(`L${r.match}`) && desc.includes(`W-${r.w}`)) {
        return { price: r.price, unit: r.unit || '/DZ' };
      }
    }
  } catch {
    // Ignore invalid JSON while editing
  }
  return { price: '', unit: '/DZ' };
}

function roundQtyValue(val, mode) {
  const num = parseFloat(val);
  if (isNaN(num)) return 0;
  if (mode === 'ceil') return Math.ceil(num);
  if (mode === 'exact') return Math.round(num * 100) / 100;
  return Math.round(num);
}

export default function AgGroupPolyAutomatorTool() {
  const [orders, setOrders] = useState([]);
  const [activeOrderIdx, setActiveOrderIdx] = useState(0);
  const [showConfig, setShowConfig] = useState(false);

  // Auto-Rules Config State
  const [ruleBuyer, setRuleBuyer] = useState('Swedemount');
  const [ruleSampleStart, setRuleSampleStart] = useState('POLY004812');
  const [exportPrefix, setExportPrefix] = useState('G - Poly');
  const [roundingMode, setRoundingMode] = useState('round');
  const [fallbackExtraPct, setFallbackExtraPct] = useState(5);
  const [showExtraCols, setShowExtraCols] = useState(false);
  const [priceMapJson, setPriceMapJson] = useState(DEFAULT_PRICE_MAP);

  // UI Feedback State
  const [isDragActive, setIsDragActive] = useState(false);
  const [statusMsg, setStatusMsg] = useState(null); // { text: string, isError: boolean }
  const [copiedPo, setCopiedPo] = useState(false);
  const [colWidths, setColWidths] = useState({});

  const fileInputRef = useRef(null);
  const statusTimerRef = useRef(null);

  const showStatus = useCallback((text, isError = false, autoHideMs = 0) => {
    if (statusTimerRef.current) clearTimeout(statusTimerRef.current);
    setStatusMsg({ text, isError });
    if (autoHideMs > 0) {
      statusTimerRef.current = setTimeout(() => setStatusMsg(null), autoHideMs);
    }
  }, []);

  const applyRulesToOrders = useCallback(
    (orderList, buyerVal, sampleStartVal, priceJson) => {
      const buyerKey = buyerVal.trim().toLowerCase();
      const startCode = sampleStartVal.trim();
      const m = startCode.match(/^([A-Za-z]+)(\d+)$/);
      const prefix = m ? m[1] : 'POLY';
      const baseNum = m ? parseInt(m[2], 10) : 4812;
      const padLen = m ? m[2].length : 6;

      return orderList.map((order) => {
        const isMatch = buyerKey && order.buyer.toLowerCase().includes(buyerKey);
        const descSampleMap = {};
        let idx = 0;

        const nextRows = order.rows.map((row) => {
          const updated = { ...row };
          const desc = (updated.KeyEntry9 || '').trim();
          if (isMatch && desc) {
            if (!descSampleMap[desc]) {
              descSampleMap[desc] = prefix + String(baseNum + idx).padStart(padLen, '0');
              idx++;
            }
            updated.SampleNo = descSampleMap[desc];
          }
          const p = getPriceForMeasurement(desc, priceJson);
          if (p.price !== '') {
            updated.Price = p.price;
            updated.PriceUnit = p.unit;
          }
          return updated;
        });

        return { ...order, rows: nextRows };
      });
    },
    []
  );

  const handleReapplyRules = () => {
    setOrders((prev) => applyRulesToOrders(prev, ruleBuyer, ruleSampleStart, priceMapJson));
    showStatus(`Applied Sample Nos. starting at ${ruleSampleStart.trim()} for every booking sheet.`, false, 3000);
  };

  const handleRoundingChange = (newMode) => {
    setRoundingMode(newMode);
    setOrders((prev) =>
      prev.map((order) => ({
        ...order,
        rows: order.rows.map((r) =>
          r.rawBookingQty !== undefined && r.rawBookingQty !== ''
            ? { ...r, BreakDownQTY: roundQtyValue(r.rawBookingQty, newMode) }
            : r
        ),
      }))
    );
  };

  const parseRawTextToOrder = (text, fileName) => {
    const poMatch =
      text.match(/(#[A-Za-z0-9\-]+\s*\([^)]+\))/i) ||
      text.match(/PO(?:\s*Number)?[:\s]+([A-Za-z0-9\-#()]+)/i);
    const buyerMatch = text.match(/buyer[:\s]+([A-Za-z0-9 &\-]+?)(?:\n|PO|Booking|Delivery|Date|$)/i);
    const delMatch = text.match(
      /(?:delivery\s*(?:&\s*pi\s*)?address\s*to|delivery\s*place|deliver\s*to|ship\s*to)[:\s]*\n?\s*([^\n]+)/i
    );
    const styleMatch = text.match(/\(([A-Za-z0-9\-]+)\)/);
    const dateMatch = text.match(/booking\s*date[:\s]+([^\n]+)/i);

    const pct = parseFloat(fallbackExtraPct) || 0;
    const lines = text.split(/\r?\n/);
    const items = [];

    const measRegex =
      /(L[\s\-]*\d+(?:\.\d+)?(?:\s*cm)?(?:\s*\+\s*\d+(?:\.\d+)?\s*(?:cm)?\s*flap)?[^,\n]*?(?:W(?:idth)?[\s\-]*\d+(?:\.\d+)?))/i;
    const sizeRegex =
      /\b((?:3XS|2XS|XS|S|M|L|XL|2XL|3XL|4XL|5XL)(?:\s*,\s*(?:3XS|2XS|XS|S|M|L|XL|2XL|3XL|4XL|5XL))*)\b/i;

    for (const rawLine of lines) {
      const line = rawLine.trim();
      const mMatch = line.match(measRegex);
      if (!mMatch) continue;

      const desc = formatDescription('PE Polybag', mMatch[1]);
      const sMatch = line.match(sizeRegex);
      const sizeStr = sMatch ? sMatch[1].replace(/\s+/g, '') : '';

      const nums = (
        line
          .slice(mMatch.index + mMatch[0].length)
          .match(/\d{1,3}(?:,\d{3})*(?:\.\d+)?|\d+(?:\.\d+)?/g) || []
      )
        .map((n) => parseFloat(n.replace(/,/g, '')))
        .filter((n) => !isNaN(n) && n > 10);

      const ordQty = nums[0] || 0;
      const bkQty = nums[1] || (ordQty ? ordQty * (1 + pct / 100) : 0);
      const priceInfo = getPriceForMeasurement(desc, priceMapJson);

      items.push({
        SampleNo: '',
        KeyEntry1: styleMatch ? styleMatch[1] : '',
        KeyEntry2: '',
        KeyEntry6: sizeStr,
        KeyEntry9: desc,
        orderQty: ordQty,
        rawBookingQty: bkQty,
        BreakDownQTY: roundQtyValue(bkQty, roundingMode),
        Base: 'PC',
        Price: priceInfo.price,
        PriceUnit: priceInfo.unit,
      });
    }

    return {
      id: `order-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      fileName,
      buyer: buyerMatch ? buyerMatch[1].trim() : '',
      po: poMatch ? poMatch[1].trim() : fileName.replace(/\.[^.]+$/, ''),
      style: styleMatch ? styleMatch[1] : '',
      deliveryPlace: delMatch ? delMatch[1].trim() : '',
      bookingDate: dateMatch ? dateMatch[1].trim() : '—',
      rows: items,
    };
  };

  const parseExcelFile = async (file) => {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array', cellDates: true });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });

    let buyer = '';
    let po = '';
    let style = '';
    let deliveryPlace = '';
    let bookingDate = '';
    let headerIdx = -1;
    const colMap = {};

    for (let i = 0; i < rows.length; i++) {
      const row = rows[i] || [];
      const joined = row.map((c) => String(c || '').trim()).join(' ');

      for (let c = 0; c < row.length; c++) {
        const cell = String(row[c] || '').trim();
        if (/^buyer$/i.test(cell) && row[c + 1]) buyer = String(row[c + 1]).trim();
        if (/booking\s*date/i.test(cell) && row[c + 1]) {
          const d = row[c + 1];
          bookingDate =
            d instanceof Date
              ? d.toLocaleDateString('en-GB', { day: '2-digit', month: 'short', year: 'numeric' })
              : String(d);
        }
        if (/subject\s*:/i.test(cell) && row[c + 1]) {
          const subj = String(row[c + 1]).trim();
          const poMatch =
            subj.match(/(#[A-Za-z0-9\-]+\s*\([^)]+\))/i) || subj.match(/booking\s+(.+)/i);
          if (poMatch) po = poMatch[1].trim();
        }
      }

      // Delivery Place detection: explicitly ignores "Delivery Date" and Date objects
      if (
        !deliveryPlace &&
        /(delivery\s*(&\s*pi\s*)?address|delivery\s*place|deliver\s*to|ship\s*to|pi\s*address|factory\s*address)/i.test(
          joined
        ) &&
        !/delivery\s*date/i.test(joined)
      ) {
        const labelCol = row.findIndex(
          (x) =>
            /(delivery\s*(&\s*pi\s*)?address|delivery\s*place|deliver\s*to|ship\s*to|pi\s*address|factory\s*address)/i.test(
              String(x || '')
            ) && !/delivery\s*date/i.test(String(x || ''))
        );
        if (labelCol !== -1) {
          for (let c = labelCol + 1; c < row.length; c++) {
            const rawVal = row[c];
            if (rawVal instanceof Date) continue;
            const sameRowVal = String(rawVal || '').replace(/\s+/g, ' ').trim();
            if (
              sameRowVal.length > 3 &&
              !/^[:\-]+$/.test(sameRowVal) &&
              !/GMT\+/i.test(sameRowVal)
            ) {
              deliveryPlace = sameRowVal;
              break;
            }
          }
        }
        if (!deliveryPlace) {
          for (let k = i + 1; k < Math.min(i + 11, rows.length); k++) {
            const nextRow = rows[k] || [];
            const candidate = nextRow
              .filter((x) => !(x instanceof Date))
              .map((x) => String(x || '').replace(/\s+/g, ' ').trim())
              .find(
                (x) =>
                  x.length > 3 &&
                  !/^(contract\s*person|contact\s*person|attn|mr\.|ms\.|phone|tel|email|date|subject)/i.test(
                    x
                  ) &&
                  !/GMT\+/i.test(x) &&
                  !/^[:\-]+$/.test(x)
              );
            if (candidate) {
              deliveryPlace = candidate;
              break;
            }
          }
        }
      }

      if (headerIdx === -1 && /measurement|dimension/i.test(joined) && /qty|order/i.test(joined)) {
        headerIdx = i;
        row.forEach((cell, cIdx) => {
          const h = String(cell || '').toLowerCase().trim();
          if (h.includes('item')) colMap.item = cIdx;
          if (h.includes('style')) colMap.style = cIdx;
          if (h.includes('measurement') || h.includes('dimension')) colMap.meas = cIdx;
          if (h.includes('size')) colMap.size = cIdx;
          if (h.includes('order') && h.includes('qty')) colMap.orderQty = cIdx;
          if (h.includes('booking') && h.includes('qty')) colMap.bookingQty = cIdx;
          if (h.includes('color') || h.includes('colour')) colMap.color = cIdx;
        });
      }
    }

    // Fallback: catch Garments / Ltd factory names near the bottom even without a header
    if (!deliveryPlace) {
      for (let i = rows.length - 1; i >= Math.max(0, rows.length - 15); i--) {
        const found = (rows[i] || [])
          .filter((x) => !(x instanceof Date))
          .map((x) => String(x || '').replace(/\s+/g, ' ').trim())
          .find(
            (x) =>
              /(garments|apparels|knit|fashion|textile|ltd|limited)/i.test(x) &&
              !/GMT\+/i.test(x)
          );
        if (found) {
          deliveryPlace = found;
          break;
        }
      }
    }

    const items = [];
    let lastItemType = 'PE Polybag';
    let lastStyle = '';
    const pct = parseFloat(fallbackExtraPct) || 0;

    if (headerIdx !== -1) {
      for (let i = headerIdx + 1; i < rows.length; i++) {
        const r = rows[i];
        const firstCell = String(r[0] || '').trim();
        if (/^total/i.test(firstCell) || r.every((x) => x === '' || x == null)) break;

        const itemRaw = colMap.item !== undefined ? String(r[colMap.item] || '').trim() : '';
        if (itemRaw) lastItemType = itemRaw;

        const styleRaw = colMap.style !== undefined ? String(r[colMap.style] || '').trim() : '';
        if (styleRaw) {
          lastStyle = styleRaw;
          if (!style) style = styleRaw;
        }

        const measRaw = colMap.meas !== undefined ? String(r[colMap.meas] || '').trim() : '';
        if (!measRaw) continue;

        const sizeRaw = colMap.size !== undefined ? String(r[colMap.size] || '').trim() : '';
        const colorRaw = colMap.color !== undefined ? String(r[colMap.color] || '').trim() : '';
        const ordQty =
          colMap.orderQty !== undefined
            ? parseFloat(String(r[colMap.orderQty]).replace(/,/g, '')) || 0
            : 0;
        let bkQty =
          colMap.bookingQty !== undefined
            ? parseFloat(String(r[colMap.bookingQty]).replace(/,/g, '')) || 0
            : 0;
        if (!bkQty && ordQty) bkQty = ordQty * (1 + pct / 100);

        const desc = formatDescription(lastItemType, measRaw);
        const priceInfo = getPriceForMeasurement(desc, priceMapJson);

        items.push({
          SampleNo: '',
          KeyEntry1: lastStyle || style,
          KeyEntry2: colorRaw,
          KeyEntry6: sizeRaw,
          KeyEntry9: desc,
          orderQty: ordQty,
          rawBookingQty: bkQty,
          BreakDownQTY: roundQtyValue(bkQty, roundingMode),
          Base: 'PC',
          Price: priceInfo.price,
          PriceUnit: priceInfo.unit,
        });
      }
    }

    return {
      id: `order-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
      fileName: file.name,
      buyer: buyer || '',
      po: po || file.name.replace(/\.[^.]+$/, ''),
      style: style || '',
      deliveryPlace: deliveryPlace || '',
      bookingDate: bookingDate || '—',
      rows: items,
    };
  };

  const parsePdfFile = async (file) => {
    const buf = await file.arrayBuffer();
    const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
    let fullText = '';
    for (let p = 1; p <= pdf.numPages; p++) {
      const page = await pdf.getPage(p);
      const content = await page.getTextContent();
      fullText += content.items.map((i) => i.str).join(' ') + '\n';
    }
    return parseRawTextToOrder(fullText, file.name);
  };

  const parseImageFile = async (file) => {
    showStatus(`Running OCR on ${file.name}... please wait.`);
    try {
      const Tesseract = await import('tesseract.js');
      const res = await Tesseract.recognize(file, 'eng');
      return parseRawTextToOrder(res.data.text, file.name);
    } catch (err) {
      throw new Error(
        `OCR requires tesseract.js to be installed (npm install tesseract.js). ${err.message}`
      );
    }
  };

  const handleFiles = async (fileList) => {
    const files = Array.from(fileList);
    if (!files.length) return;
    showStatus(`Processing ${files.length} file(s)...`);

    const newlyParsed = [];
    for (const file of files) {
      const ext = file.name.split('.').pop().toLowerCase();
      try {
        let parsedOrder = null;
        if (['xlsx', 'xls', 'csv'].includes(ext)) {
          parsedOrder = await parseExcelFile(file);
        } else if (ext === 'pdf') {
          parsedOrder = await parsePdfFile(file);
        } else if (['png', 'jpg', 'jpeg', 'webp'].includes(ext)) {
          parsedOrder = await parseImageFile(file);
        }
        if (parsedOrder) newlyParsed.push(parsedOrder);
      } catch (err) {
        console.error('Error parsing', file.name, err);
      }
    }

    if (newlyParsed.length > 0) {
      const combined = [...orders, ...newlyParsed];
      const withRules = applyRulesToOrders(combined, ruleBuyer, ruleSampleStart, priceMapJson);
      setOrders(withRules);
      setActiveOrderIdx(withRules.length - 1);
      showStatus(`Successfully parsed ${newlyParsed.length} file(s).`, false, 4000);
    } else {
      showStatus('Could not parse file(s). Check format and try again.', true);
    }
  };

  const copyPO = () => {
    const poVal = orders[activeOrderIdx]?.po;
    if (!poVal) return;
    navigator.clipboard.writeText(poVal).then(() => {
      setCopiedPo(true);
      setTimeout(() => setCopiedPo(false), 1800);
    });
  };

  const updateOrderMeta = (field, val) => {
    setOrders((prev) =>
      prev.map((o, i) => (i === activeOrderIdx ? { ...o, [field]: val } : o))
    );
  };

  const updateCell = (oIdx, rIdx, key, val) => {
    setOrders((prev) =>
      prev.map((o, i) => {
        if (i !== oIdx) return o;
        const nextRows = o.rows.map((r, j) => {
          if (j !== rIdx) return r;
          const updated = { ...r };
          if (key === 'BreakDownQTY' || key === 'orderQty') {
            updated[key] = parseFloat(val) || 0;
            if (key === 'BreakDownQTY') updated.rawBookingQty = updated[key];
          } else if (key === 'Price') {
            updated[key] = val === '' ? '' : parseFloat(val);
          } else {
            updated[key] = val;
          }
          return updated;
        });
        return { ...o, rows: nextRows };
      })
    );
  };

  const applyByDescription = (desc, field, val) => {
    setOrders((prev) =>
      prev.map((o, oIdx) => {
        if (activeOrderIdx !== -1 && oIdx !== activeOrderIdx) return o;
        return {
          ...o,
          rows: o.rows.map((r) => {
            const rDesc = (r.KeyEntry9 || '').trim() || '(Blank Description)';
            if (rDesc !== desc) return r;
            return {
              ...r,
              [field]: field === 'Price' ? (val === '' ? '' : parseFloat(val)) : val,
            };
          }),
        };
      })
    );
  };

  const clearColumn = (key) => {
    if (!orders.length) return;
    setOrders((prev) =>
      prev.map((o, oIdx) => {
        if (activeOrderIdx !== -1 && oIdx !== activeOrderIdx) return o;
        return { ...o, rows: o.rows.map((r) => ({ ...r, [key]: '' })) };
      })
    );
  };

  const addNewRow = () => {
    if (!orders.length) {
      setOrders([
        {
          id: `order-${Date.now()}`,
          fileName: 'Manual Entry',
          buyer: '',
          po: '',
          style: '',
          deliveryPlace: '',
          bookingDate: '—',
          rows: [
            {
              SampleNo: '',
              KeyEntry1: '',
              KeyEntry2: '',
              KeyEntry6: '',
              KeyEntry9: '',
              orderQty: 0,
              rawBookingQty: 0,
              BreakDownQTY: 0,
              Base: 'PC',
              Price: '',
              PriceUnit: '/DZ',
            },
          ],
        },
      ]);
      setActiveOrderIdx(0);
      return;
    }

    const targetIdx = activeOrderIdx === -1 ? 0 : activeOrderIdx;
    setOrders((prev) =>
      prev.map((o, idx) => {
        if (idx !== targetIdx) return o;
        return {
          ...o,
          rows: [
            ...o.rows,
            {
              SampleNo: '',
              KeyEntry1: o.style || '',
              KeyEntry2: '',
              KeyEntry6: '',
              KeyEntry9: '',
              orderQty: 0,
              rawBookingQty: 0,
              BreakDownQTY: 0,
              Base: 'PC',
              Price: '',
              PriceUnit: '/DZ',
            },
          ],
        };
      })
    );
  };

  const deleteRow = (oIdx, rIdx) => {
    setOrders((prev) =>
      prev.map((o, i) =>
        i === oIdx ? { ...o, rows: o.rows.filter((_, j) => j !== rIdx) } : o
      )
    );
  };

  const clearAllOrders = () => {
    if (!window.confirm('Clear all loaded orders?')) return;
    setOrders([]);
    setActiveOrderIdx(0);
  };

  const startResize = (e, colKey, initialWidth) => {
    e.preventDefault();
    const startX = e.pageX;
    const startW = colWidths[colKey] || initialWidth;

    const onMove = (ev) => {
      const nextW = Math.max(60, startW + (ev.pageX - startX));
      setColWidths((prev) => ({ ...prev, [colKey]: nextW }));
    };
    const onUp = () => {
      document.removeEventListener('mousemove', onMove);
      document.removeEventListener('mouseup', onUp);
    };
    document.addEventListener('mousemove', onMove);
    document.addEventListener('mouseup', onUp);
  };

  const exportExcel = () => {
    if (!orders.length) {
      window.alert('Please upload at least one order file first.');
      return;
    }

    const targetOrders = activeOrderIdx === -1 ? orders : [orders[activeOrderIdx]];
    const sheet1Data = [SHEET1_HEADERS, new Array(23).fill(null)];

    targetOrders.forEach((order) => {
      order.rows.forEach((r) => {
        sheet1Data.push([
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
          r.KeyEntry6 || null,
          r.KeyEntry7 || null,
          r.KeyEntry8 || null,
          r.KeyEntry9 || null,
          r.BreakDownQTY !== '' ? Number(r.BreakDownQTY) : null,
          r.Base || 'PC',
          r.Price !== '' && r.Price !== undefined ? Number(r.Price) : null,
          r.PriceUnit || '/DZ',
        ]);
      });
    });

    const wb = XLSX.utils.book_new();
    const ws1 = XLSX.utils.aoa_to_sheet(sheet1Data);
    XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');

    const ws2 = XLSX.utils.aoa_to_sheet([SHEET2_HEADERS]);
    XLSX.utils.book_append_sheet(wb, ws2, 'Sheet2');

    const prefix = exportPrefix.trim() || 'G - Poly';
    XLSX.writeFile(wb, `${prefix}.xlsx`);
  };

  // KPIs
  const kpis = useMemo(() => {
    let totalRows = 0;
    let totalOrd = 0;
    let totalBk = 0;
    let totalAmt = 0;

    orders.forEach((o) => {
      totalRows += o.rows.length;
      o.rows.forEach((r) => {
        totalOrd += Number(r.orderQty) || 0;
        const q = Number(r.BreakDownQTY) || 0;
        totalBk += q;
        const p = parseFloat(r.Price) || 0;
        totalAmt += r.PriceUnit === '/DZ' ? (q / 12) * p : q * p;
      });
    });

    return { totalRows, totalOrd, totalBk, totalAmt };
  }, [orders]);

  // Unique Description Groups
  const uniqueGroups = useMemo(() => {
    if (!orders.length) return [];
    const targetOrders = activeOrderIdx === -1 ? orders : [orders[activeOrderIdx]].filter(Boolean);
    const map = new Map();

    targetOrders.forEach((o) => {
      o.rows.forEach((r) => {
        const desc = (r.KeyEntry9 || '').trim() || '(Blank Description)';
        if (!map.has(desc)) {
          map.set(desc, {
            desc,
            count: 0,
            totalQty: 0,
            sampleNo: r.SampleNo || '',
            price: r.Price !== undefined ? r.Price : '',
            unit: r.PriceUnit || '/DZ',
          });
        }
        const g = map.get(desc);
        g.count++;
        g.totalQty += Number(r.BreakDownQTY) || 0;
      });
    });

    return Array.from(map.values());
  }, [orders, activeOrderIdx]);

  const activeCols = useMemo(() => {
    if (showExtraCols) {
      return SHEET1_HEADERS.map((h, i) => ({
        key: h + (i === 22 ? 'Unit' : ''),
        label: `${h} (${String.fromCharCode(65 + i)})`,
        width: h === 'KeyEntry9' ? 270 : 120,
      }));
    }
    return MAIN_COLS;
  }, [showExtraCols]);

  const targetRows = useMemo(() => {
    if (!orders.length) return [];
    if (activeOrderIdx === -1) {
      return orders.flatMap((o, oIdx) => o.rows.map((r, rIdx) => ({ r, oIdx, rIdx })));
    }
    const activeOrder = orders[activeOrderIdx];
    return activeOrder ? activeOrder.rows.map((r, rIdx) => ({ r, oIdx: activeOrderIdx, rIdx })) : [];
  }, [orders, activeOrderIdx]);

  const activeOrder = activeOrderIdx >= 0 ? orders[activeOrderIdx] : null;

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased p-4 sm:p-6">
      <div className="max-w-[1600px] mx-auto space-y-5">
        {/* Hero Header Card */}
        <header className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/AGgroup"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-200 hover:text-white transition"
              >
                <ArrowLeft className="w-3.5 h-3.5" /> Back to AG Group
              </Link>
              <div className="flex items-center gap-3">
                <div className="p-2.5 rounded-2xl bg-indigo-600/90 shadow-lg">
                  <Layers className="w-6 h-6" />
                </div>
                <div>
                  <h1 className="text-xl sm:text-2xl font-bold tracking-tight">
                    AG Group Poly Automation
                  </h1>
                  <p className="text-xs sm:text-sm text-indigo-200/90">
                    100% Dynamic Excel / PDF / Image → G - Poly.xlsx Automation
                  </p>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              <button
                onClick={() => setShowConfig((v) => !v)}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-slate-800/80 hover:bg-indigo-600 border border-white/10 text-xs font-semibold text-white transition"
              >
                <Settings className="w-4 h-4" /> Auto-Rules Config
              </button>
              <button
                onClick={exportExcel}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold shadow-lg transition"
              >
                <Download className="w-4 h-4" /> Export {exportPrefix.trim() || 'G - Poly'}.xlsx
              </button>
            </div>
          </div>
        </header>

        {/* Collapsible Auto-Rules Configuration */}
        {showConfig && (
          <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
            <div className="flex items-center justify-between mb-4">
              <h2 className="text-sm font-bold text-slate-900 flex items-center gap-2">
                <Sliders className="w-4 h-4 text-indigo-600" /> Dynamic Auto-Rules Configuration
              </h2>
              <button
                onClick={() => setShowConfig(false)}
                className="text-slate-400 hover:text-slate-700 transition"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-3 gap-4 text-xs">
              {/* Buyer Sample Rule */}
              <div className="rounded-xl border border-slate-200 p-4 bg-slate-50/70 space-y-3">
                <div className="font-semibold text-slate-800">Buyer Sample No. Rule</div>
                <div className="grid grid-cols-2 gap-2.5">
                  <label className="block">
                    <span className="text-slate-500">Buyer Keyword</span>
                    <input
                      type="text"
                      value={ruleBuyer}
                      onChange={(e) => setRuleBuyer(e.target.value)}
                      className="mt-1 w-full px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                    />
                  </label>
                  <label className="block">
                    <span className="text-slate-500">Start Sample No.</span>
                    <input
                      type="text"
                      value={ruleSampleStart}
                      onChange={(e) => setRuleSampleStart(e.target.value)}
                      className="mt-1 w-full px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none font-mono"
                    />
                  </label>
                  <label className="block col-span-2">
                    <span className="text-slate-500">Export File Prefix</span>
                    <input
                      type="text"
                      value={exportPrefix}
                      onChange={(e) => setExportPrefix(e.target.value)}
                      className="mt-1 w-full px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                    />
                  </label>
                </div>
                <button
                  onClick={handleReapplyRules}
                  className="w-full py-2 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white font-semibold transition"
                >
                  Re-apply Sample Nos. & Prices
                </button>
              </div>

              {/* Quantity & Rounding Mode */}
              <div className="rounded-xl border border-slate-200 p-4 bg-slate-50/70 space-y-3">
                <div className="font-semibold text-slate-800">Quantity & Rounding Mode</div>
                <label className="block">
                  <span className="text-slate-500">Booking Qty Rounding (Col T: BreakDownQTY)</span>
                  <select
                    value={roundingMode}
                    onChange={(e) => handleRoundingChange(e.target.value)}
                    className="mt-1 w-full px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                  >
                    <option value="round">Nearest Whole Number (Math.round)</option>
                    <option value="ceil">Round Up (Math.ceil)</option>
                    <option value="exact">Exact Decimal</option>
                  </select>
                </label>
                <label className="block">
                  <span className="text-slate-500">Fallback Extra % (if Booking Qty missing)</span>
                  <input
                    type="number"
                    min="0"
                    step="0.5"
                    value={fallbackExtraPct}
                    onChange={(e) => setFallbackExtraPct(e.target.value)}
                    className="mt-1 w-full px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none font-mono"
                  />
                </label>
                <label className="flex items-center gap-2 pt-1 cursor-pointer">
                  <input
                    type="checkbox"
                    checked={showExtraCols}
                    onChange={(e) => setShowExtraCols(e.target.checked)}
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                  />
                  <span className="text-slate-700">Show all 23 G - Poly blank columns</span>
                </label>
              </div>

              {/* Measurement Price Mapping */}
              <div className="rounded-xl border border-slate-200 p-4 bg-slate-50/70 space-y-2">
                <div className="font-semibold text-slate-800">Measurement → Price Map (/DZ)</div>
                <textarea
                  rows={5}
                  value={priceMapJson}
                  onChange={(e) => setPriceMapJson(e.target.value)}
                  className="w-full px-2.5 py-2 rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none font-mono text-[11px]"
                />
                <p className="text-[11px] text-slate-500">
                  Auto-matches Length & Width to set Unit Price & Unit.
                </p>
              </div>
            </div>
          </section>
        )}

        {/* Upload Zone */}
        <section
          onClick={() => fileInputRef.current?.click()}
          onDragEnter={(e) => {
            e.preventDefault();
            setIsDragActive(true);
          }}
          onDragOver={(e) => {
            e.preventDefault();
            setIsDragActive(true);
          }}
          onDragLeave={(e) => {
            e.preventDefault();
            setIsDragActive(false);
          }}
          onDrop={(e) => {
            e.preventDefault();
            setIsDragActive(false);
            if (e.dataTransfer.files?.length) handleFiles(e.dataTransfer.files);
          }}
          className={`rounded-2xl border-2 border-dashed p-6 text-center transition cursor-pointer ${
            isDragActive
              ? 'border-indigo-500 bg-indigo-50/70'
              : 'border-slate-300 bg-white hover:border-indigo-400 hover:bg-indigo-50/30'
          }`}
        >
          <input
            ref={fileInputRef}
            type="file"
            multiple
            accept=".xlsx,.xls,.csv,.pdf,.png,.jpg,.jpeg,.webp"
            className="hidden"
            onChange={(e) => {
              if (e.target.files?.length) handleFiles(e.target.files);
              e.target.value = '';
            }}
          />
          <div className="flex flex-col sm:flex-row items-center justify-center gap-3">
            <div className="w-11 h-11 rounded-2xl bg-indigo-100 text-indigo-600 flex items-center justify-center">
              <UploadCloud className="w-5 h-5" />
            </div>
            <div className="text-center sm:text-left">
              <p className="text-sm font-semibold text-slate-800">
                Drop multiple buyer booking files here, or click to browse
              </p>
              <p className="text-xs text-slate-500">
                100% Dynamic Parsing: Excel (.xlsx, .xls, .csv), PDF, and Images (.png, .jpg, .webp OCR)
              </p>
            </div>
          </div>
          {statusMsg && (
            <div
              className={`mt-3 text-xs font-medium rounded-xl py-1.5 px-3 inline-flex items-center gap-2 border ${
                statusMsg.isError
                  ? 'text-red-700 bg-red-50 border-red-200'
                  : 'text-indigo-700 bg-indigo-50 border-indigo-200'
              }`}
            >
              {statusMsg.text}
            </div>
          )}
        </section>

        {/* KPI Summary Cards */}
        <section className="grid grid-cols-2 lg:grid-cols-5 gap-3">
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
            <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wide">
              Orders Loaded
            </div>
            <div className="text-2xl font-bold font-mono text-slate-900 mt-1">{orders.length}</div>
          </div>
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
            <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wide">
              Line Items
            </div>
            <div className="text-2xl font-bold font-mono text-slate-900 mt-1">{kpis.totalRows}</div>
          </div>
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
            <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wide">
              Total Order Qty
            </div>
            <div className="text-2xl font-bold font-mono text-indigo-700 mt-1">
              {kpis.totalOrd.toLocaleString()}
            </div>
          </div>
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
            <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wide">
              Total Booking Qty
            </div>
            <div className="text-2xl font-bold font-mono text-emerald-700 mt-1">
              {kpis.totalBk.toLocaleString()}
            </div>
          </div>
          <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs col-span-2 lg:col-span-1">
            <div className="text-[11px] font-medium text-slate-500 uppercase tracking-wide">
              Total Amount (Est.)
            </div>
            <div className="text-2xl font-bold font-mono text-amber-600 mt-1">
              ${kpis.totalAmt.toFixed(2)}
            </div>
          </div>
        </section>

        {/* Multi-Order Tabs */}
        {orders.length > 0 && (
          <section className="flex flex-wrap items-center gap-2 border-b border-slate-200 pb-2.5">
            {orders.map((o, idx) => (
              <button
                key={o.id}
                onClick={() => setActiveOrderIdx(idx)}
                className={`px-3.5 py-1.5 rounded-xl text-xs font-semibold transition inline-flex items-center gap-1.5 ${
                  activeOrderIdx === idx
                    ? 'bg-slate-900 text-white shadow-xs'
                    : 'bg-white text-slate-700 border border-slate-200 hover:bg-slate-100'
                }`}
              >
                <span>{o.po || `Order ${idx + 1}`}</span>
                <span className="opacity-70 text-[10px] font-mono">({o.rows.length})</span>
              </button>
            ))}
            {orders.length > 1 && (
              <button
                onClick={() => setActiveOrderIdx(-1)}
                className={`px-3.5 py-1.5 rounded-xl text-xs font-semibold transition ${
                  activeOrderIdx === -1
                    ? 'bg-indigo-600 text-white shadow-xs'
                    : 'bg-white text-indigo-700 border border-indigo-200 hover:bg-indigo-50'
                }`}
              >
                All Orders Combined ({kpis.totalRows})
              </button>
            )}
          </section>
        )}

        {/* Highlighted Order Summary Card */}
        {activeOrder && (
          <section className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs">
            <div className="grid grid-cols-1 md:grid-cols-4 gap-3 items-stretch">
              {/* Purchase Order */}
              <div className="bg-indigo-50/70 border border-indigo-200 rounded-xl p-3.5 flex flex-col justify-between">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-[11px] font-bold uppercase tracking-wider text-indigo-800 flex items-center gap-1">
                    <FileText className="w-3.5 h-3.5" /> Purchase Order (PO)
                  </span>
                  <button
                    onClick={copyPO}
                    className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg text-[11px] font-semibold text-white transition ${
                      copiedPo
                        ? 'bg-emerald-600 hover:bg-emerald-700'
                        : 'bg-indigo-600 hover:bg-indigo-700'
                    }`}
                  >
                    {copiedPo ? <Check className="w-3 h-3" /> : <Copy className="w-3 h-3" />}
                    {copiedPo ? 'Copied!' : 'Copy PO'}
                  </button>
                </div>
                <input
                  type="text"
                  value={activeOrder.po || ''}
                  onChange={(e) => updateOrderMeta('po', e.target.value)}
                  placeholder="Enter PO..."
                  className="mt-2 w-full rounded-xl bg-white border border-indigo-200 px-2.5 py-1.5 text-sm font-bold font-mono text-indigo-950 focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                />
              </div>

              {/* Buyer */}
              <div className="bg-amber-50/70 border border-amber-200 rounded-xl p-3.5 flex flex-col justify-between">
                <span className="text-[11px] font-bold uppercase tracking-wider text-amber-800 flex items-center gap-1">
                  <BadgeCheck className="w-3.5 h-3.5" /> Buyer
                </span>
                <input
                  type="text"
                  value={activeOrder.buyer || ''}
                  onChange={(e) => updateOrderMeta('buyer', e.target.value)}
                  placeholder="Enter Buyer..."
                  className="mt-2 w-full rounded-xl bg-white border border-amber-200 px-2.5 py-1.5 text-sm font-bold text-amber-950 focus:ring-2 focus:ring-amber-500/30 focus:outline-none"
                />
              </div>

              {/* Delivery Place */}
              <div className="bg-emerald-50/70 border border-emerald-200 rounded-xl p-3.5 flex flex-col justify-between">
                <span className="text-[11px] font-bold uppercase tracking-wider text-emerald-800 flex items-center gap-1">
                  <MapPin className="w-3.5 h-3.5" /> Delivery Place
                </span>
                <input
                  type="text"
                  value={activeOrder.deliveryPlace || ''}
                  onChange={(e) => updateOrderMeta('deliveryPlace', e.target.value)}
                  placeholder="Enter Delivery Place..."
                  className="mt-2 w-full rounded-xl bg-white border border-emerald-200 px-2.5 py-1.5 text-sm font-bold text-emerald-950 focus:ring-2 focus:ring-emerald-500/30 focus:outline-none"
                />
              </div>

              {/* Style / Date / Source */}
              <div className="bg-slate-50 border border-slate-200 rounded-xl p-3.5 flex flex-col justify-between text-xs gap-1.5">
                <div className="flex justify-between items-center gap-2">
                  <span className="text-slate-500 font-medium">Style Ref:</span>
                  <input
                    type="text"
                    value={activeOrder.style || ''}
                    onChange={(e) => updateOrderMeta('style', e.target.value)}
                    placeholder="—"
                    className="w-32 text-right font-semibold font-mono text-slate-800 bg-white border border-slate-200 rounded-lg px-2 py-0.5 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </div>
                <div className="flex justify-between items-center">
                  <span className="text-slate-500 font-medium">Booking Date:</span>
                  <span className="font-semibold text-slate-700">{activeOrder.bookingDate || '—'}</span>
                </div>
                <div className="flex justify-between items-center">
                  <span className="text-slate-500 font-medium">Source File:</span>
                  <span className="font-medium text-slate-600 truncate max-w-[140px]">
                    {activeOrder.fileName || '—'}
                  </span>
                </div>
              </div>
            </div>
          </section>
        )}

        {/* Unique Description-Wise Summary */}
        {uniqueGroups.length > 0 && (
          <section className="bg-white rounded-2xl border border-indigo-200/80 shadow-xs overflow-hidden">
            <div className="px-5 py-3 bg-indigo-50/70 border-b border-indigo-100 flex flex-wrap items-center justify-between gap-2">
              <h3 className="text-xs font-bold uppercase tracking-wider text-indigo-900 flex items-center gap-1.5">
                <ListFilter className="w-4 h-4 text-indigo-600" />
                Unique Description Summary — Edit Sample No. & Price Once
              </h3>
              <span className="text-[11px] font-semibold font-mono bg-indigo-100 text-indigo-900 px-2.5 py-0.5 rounded-full">
                {uniqueGroups.length} unique
              </span>
            </div>
            <div className="overflow-x-auto">
              <table className="w-full border-collapse text-left text-xs min-w-[700px]">
                <thead className="bg-slate-50/90 text-slate-600 text-[11px] font-semibold border-b border-slate-200">
                  <tr>
                    <th className="px-3 py-2.5 w-10 text-center">#</th>
                    <th className="px-3 py-2.5">Unique Description (KeyEntry9)</th>
                    <th className="px-3 py-2.5 w-20 text-center">Rows</th>
                    <th className="px-3 py-2.5 w-28 text-right">Total Qty</th>
                    <th className="px-3 py-2.5 w-40">Sample No. (Col J)</th>
                    <th className="px-3 py-2.5 w-28">Price (Col V)</th>
                    <th className="px-3 py-2.5 w-24">Unit (Col W)</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100">
                  {uniqueGroups.map((g, idx) => (
                    <tr key={g.desc} className="hover:bg-indigo-50/30 transition">
                      <td className="px-3 py-2 text-center text-slate-400 font-mono">{idx + 1}</td>
                      <td className="px-3 py-2 font-medium text-slate-800">{g.desc}</td>
                      <td className="px-3 py-2 text-center text-slate-600 font-mono">{g.count}</td>
                      <td className="px-3 py-2 text-right font-semibold font-mono text-emerald-700">
                        {g.totalQty.toLocaleString()}
                      </td>
                      <td className="px-2 py-1.5">
                        <input
                          type="text"
                          value={g.sampleNo}
                          placeholder="e.g. POLY004812"
                          onChange={(e) => applyByDescription(g.desc, 'SampleNo', e.target.value)}
                          className="w-full px-2 py-1 rounded-lg bg-slate-50 border border-slate-200 font-mono text-xs focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                        />
                      </td>
                      <td className="px-2 py-1.5">
                        <input
                          type="text"
                          value={g.price}
                          placeholder="0.00"
                          onChange={(e) => applyByDescription(g.desc, 'Price', e.target.value)}
                          className="w-full px-2 py-1 rounded-lg bg-slate-50 border border-slate-200 font-mono text-xs focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                        />
                      </td>
                      <td className="px-2 py-1.5">
                        <select
                          value={g.unit}
                          onChange={(e) => applyByDescription(g.desc, 'PriceUnit', e.target.value)}
                          className="w-full px-1.5 py-1 rounded-lg bg-slate-50 border border-slate-200 text-xs focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                        >
                          <option value="/DZ">/DZ</option>
                          <option value="/PC">/PC</option>
                        </select>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </section>
        )}

        {/* Main Output Preview & Editor Table */}
        <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden flex flex-col">
          <div className="px-5 py-3 border-b border-slate-200 flex flex-wrap items-center justify-between gap-2 bg-slate-50/90">
            <div className="flex items-center gap-2">
              <h3 className="text-xs font-bold uppercase tracking-wider text-slate-700">
                G - Poly Output Preview & Editor
              </h3>
              <span className="text-[11px] bg-slate-200/80 text-slate-700 px-2.5 py-0.5 rounded-full font-medium font-mono">
                {orders.length === 0
                  ? 'No Data'
                  : activeOrderIdx === -1
                    ? 'All Orders Combined'
                    : `${activeOrder?.po || 'Order'} — ${activeOrder?.rows.length || 0} rows`}
              </span>
            </div>
            <div className="flex flex-wrap items-center gap-2">
              <button
                onClick={addNewRow}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-white border border-slate-200 hover:bg-slate-100 text-xs font-semibold text-slate-700 transition"
              >
                <Plus className="w-3.5 h-3.5" /> Add Row
              </button>
              <button
                onClick={clearAllOrders}
                className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-white border border-red-200 hover:bg-red-50 text-xs font-semibold text-red-600 transition"
              >
                <Trash2 className="w-3.5 h-3.5" /> Clear All
              </button>
            </div>
          </div>

          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left min-w-[950px]">
              {orders.length > 0 && (
                <thead className="bg-slate-50/90 text-slate-700 text-[11px] font-semibold border-b border-slate-200">
                  <tr>
                    <th className="px-2 py-2.5 w-10 text-center border-r border-slate-200">#</th>
                    {activeCols.map((c) => {
                      const w = colWidths[c.key] || c.width;
                      return (
                        <th
                          key={c.key}
                          style={{ width: w, minWidth: w }}
                          className={`relative select-none px-2.5 py-2.5 border-r border-slate-200 ${
                            c.refOnly ? 'bg-indigo-50/70 text-indigo-800' : ''
                          }`}
                        >
                          <div className="flex items-center justify-between gap-1">
                            <span className="truncate">{c.label}</span>
                            {!c.refOnly && (
                              <button
                                title="Clear column"
                                onClick={() => clearColumn(c.key)}
                                className="text-slate-400 hover:text-red-500 text-[10px]"
                              >
                                ✕
                              </button>
                            )}
                          </div>
                          <div
                            onMouseDown={(e) => startResize(e, c.key, c.width)}
                            className="absolute top-0 right-0 w-1.5 h-full cursor-col-resize hover:bg-indigo-500/70 z-10"
                          />
                        </th>
                      );
                    })}
                    <th className="px-2 py-2.5 w-12 text-center">Del</th>
                  </tr>
                </thead>
              )}
              <tbody className="divide-y divide-slate-100 text-xs">
                {orders.length === 0 ? (
                  <tr>
                    <td colSpan={12} className="py-16 text-center text-slate-400">
                      <FileSpreadsheet className="w-10 h-10 mx-auto mb-2 opacity-40" />
                      <p className="font-medium">
                        Drop any buyer booking file (Excel, PDF, or Image) to extract automatically.
                      </p>
                    </td>
                  </tr>
                ) : (
                  targetRows.map((entry, idx) => (
                    <tr key={`${entry.oIdx}-${entry.rIdx}`} className="hover:bg-indigo-50/30 transition">
                      <td className="px-2 py-1.5 text-center text-slate-400 font-mono border-r border-slate-100">
                        {idx + 1}
                      </td>
                      {activeCols.map((c) => {
                        const isMono = ['SampleNo', 'orderQty', 'BreakDownQTY', 'Price'].includes(c.key);
                        return (
                          <td
                            key={c.key}
                            className={`px-1 py-1 border-r border-slate-100 ${
                              c.refOnly ? 'bg-indigo-50/30' : ''
                            }`}
                          >
                            <input
                              type="text"
                              value={entry.r[c.key] ?? ''}
                              onChange={(e) => updateCell(entry.oIdx, entry.rIdx, c.key, e.target.value)}
                              className={`w-full bg-transparent border border-transparent px-1.5 py-1 rounded-lg text-xs text-slate-900 focus:outline-none focus:bg-white focus:border-indigo-400 focus:ring-2 focus:ring-indigo-500/20 ${
                                isMono ? 'font-mono' : ''
                              }`}
                            />
                          </td>
                        );
                      })}
                      <td className="px-2 py-1 text-center">
                        <button
                          onClick={() => deleteRow(entry.oIdx, entry.rIdx)}
                          className="text-slate-400 hover:text-red-600 transition"
                        >
                          <Trash className="w-3.5 h-3.5 mx-auto" />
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
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/ag-group-poly-automator'],
};
