import React, { useState, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ArrowLeft,
  Upload,
  Printer,
  Download,
  FileSpreadsheet,
  Loader2,
  Grid,
  Table2,
  Search,
} from 'lucide-react';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

/* ---------- PARSING & GRID LAYOUT HELPERS ---------- */
function extractTableRowsFromPage(tokens, inheritedCols, pageWidth) {
  tokens.sort((a, b) => (Math.abs(a.y - b.y) < 3 ? a.x - b.x : a.y - b.y));

  const headerSL = tokens.find((t) => t.str === 'SL');
  const headerStyle = tokens.find((t) => t.str === 'Style');
  const headerTPO = tokens.find((t) => t.str === 'TPO');
  const headerIAL = tokens.find((t) => t.str.startsWith('IAL'));
  const headerSize = tokens.find((t) => t.str === 'Size');
  const headerDept = tokens.find((t) => t.str === 'Dept');
  const headerDesc = tokens.find((t) => t.str.startsWith('Item'));
  const headerQty = tokens.find(
    (t) => t.str.includes('BreakDown') || t.str.includes('QTY')
  );

  let detectedCols = null;
  if (headerSL && headerStyle && headerIAL) {
    detectedCols = {
      slMaxX: headerStyle.x - 4,
      styleMinX: headerStyle.x - 4,
      styleMaxX: headerTPO ? headerTPO.x - 25 : headerIAL.x - 65,
      tpoMinX: headerTPO ? headerTPO.x - 14 : headerIAL.x - 55,
      tpoMaxX: headerIAL.x - 4,
      ialMinX: headerIAL.x - 4,
      ialMaxX: headerSize ? headerSize.x - 4 : headerIAL.x + 80,
      sizeMinX: headerSize ? headerSize.x - 4 : headerIAL.x + 80,
      sizeMaxX: headerDept ? headerDept.x - 4 : headerIAL.x + 125,
      deptMinX: headerDept ? headerDept.x - 4 : headerIAL.x + 125,
      deptMaxX: headerDesc ? headerDesc.x - 4 : headerIAL.x + 190,
      descMinX: headerDesc ? headerDesc.x - 4 : headerIAL.x + 190,
      descMaxX: headerQty ? headerQty.x - 8 : pageWidth * 0.85,
      qtyMinX: headerQty ? headerQty.x - 8 : pageWidth * 0.85,
    };
  }

  const cols = detectedCols ||
    inheritedCols || {
      slMaxX: pageWidth * 0.085,
      styleMinX: pageWidth * 0.085,
      styleMaxX: pageWidth * 0.25,
      tpoMinX: pageWidth * 0.28,
      tpoMaxX: pageWidth * 0.36,
      ialMinX: pageWidth * 0.36,
      ialMaxX: pageWidth * 0.45,
      sizeMinX: pageWidth * 0.45,
      sizeMaxX: pageWidth * 0.5,
      deptMinX: pageWidth * 0.5,
      deptMaxX: pageWidth * 0.57,
      descMinX: pageWidth * 0.57,
      descMaxX: pageWidth * 0.85,
      qtyMinX: pageWidth * 0.85,
    };

  let startY = 20;
  if (headerSL) {
    startY = headerSL.y + 8;
  } else {
    const bannerTokens = tokens.filter(
      (t) =>
        t.y < 120 &&
        (t.str.startsWith('Sample:') ||
          t.str.startsWith('Price:') ||
          t.str.includes('/DZ'))
    );
    if (bannerTokens.length > 0) {
      startY = Math.max(...bannerTokens.map((t) => t.y)) + 8;
    }
  }

  const footerToken = tokens.find(
    (t) =>
      t.y > startY &&
      (t.str.startsWith('Total Qty') ||
        t.str.startsWith('Grand Total') ||
        t.str.startsWith('In Word') ||
        /^\d+(\.\d+)?\s*PC$/i.test(t.str))
  );
  const endY = footerToken ? footerToken.y - 6 : Infinity;

  const bodyTokens = tokens.filter((t) => t.y > startY && t.y < endY);

  const slAnchors = bodyTokens
    .filter((t) => t.x < cols.slMaxX && /^\d{1,4}$/.test(t.str))
    .sort((a, b) => a.y - b.y);

  const rows = [];

  for (let i = 0; i < slAnchors.length; i++) {
    const currSL = slAnchors[i];
    const prevSL = i > 0 ? slAnchors[i - 1] : null;
    const nextSL = i < slAnchors.length - 1 ? slAnchors[i + 1] : null;

    const bandTop = prevSL ? (prevSL.y + currSL.y) / 2 : startY;
    const bandBottom = nextSL ? (currSL.y + nextSL.y) / 2 : endY;

    const rowTokens = bodyTokens.filter(
      (t) => t.y >= bandTop && t.y < bandBottom
    );

    const getColText = (minX, maxX, joinWithSpace = false) => {
      const colToks = rowTokens
        .filter((t) => t.x >= minX && t.x < maxX)
        .sort((a, b) =>
          Math.abs(a.y - b.y) < 3 ? a.x - b.x : a.y - b.y
        );
      if (!colToks.length) return '';
      if (joinWithSpace) {
        return colToks
          .map((t) => t.str)
          .join(' ')
          .replace(/\s+/g, ' ')
          .trim();
      }
      let res = '';
      for (const tok of colToks) {
        if (!res) res = tok.str;
        else if (
          res.endsWith('-') ||
          tok.str.startsWith('-') ||
          tok.str.startsWith('/')
        )
          res += tok.str;
        else res += ' ' + tok.str;
      }
      return res.replace(/\s+/g, ' ').trim();
    };

    const style = getColText(cols.styleMinX, cols.styleMaxX, false);
    const tpo = getColText(cols.tpoMinX, cols.tpoMaxX, false);
    const ialNo = getColText(cols.ialMinX, cols.ialMaxX, false);
    const size = getColText(cols.sizeMinX, cols.sizeMaxX, true);
    const desc = getColText(cols.descMinX, cols.descMaxX, true);
    const qtyRaw = getColText(cols.qtyMinX, Infinity, true);

    const qtyMatch = qtyRaw.match(/([\d,.]+)/);
    const qtyVal = qtyMatch ? parseFloat(qtyMatch[1].replace(/,/g, '')) : 0;

    const mesMatch = desc.match(/\(([^)]+)\)/);
    let mes = mesMatch ? mesMatch[1].trim() : desc;
    mes = mes.replace(/\s*X\s*/gi, ' X ').replace(/\s+/g, ' ').trim();

    if (ialNo && qtyVal > 0) {
      rows.push({
        id: 'item_' + Math.random().toString(36).slice(2, 10),
        sl: parseInt(currSL.str, 10),
        style,
        tpo,
        ialNo,
        mes,
        size,
        qty: Number.isInteger(qtyVal) ? qtyVal : Number(qtyVal.toFixed(2)),
      });
    }
  }

  return { rows, detectedCols };
}

function formatStickerText(item) {
  return `${item.ialNo}\nMes: (${item.mes})\nSize: ${item.size}\nQty: ${item.qty}`;
}

/* ---------- COMPONENT ---------- */
export default function InterstoffStickerTool() {
  const [parsedItems, setParsedItems] = useState([]);
  const [pdfMetadata, setPdfMetadata] = useState({
    workOrderNo: 'SO-Sticker',
    buyer: '',
    sample: '',
    pdfTotalQty: null,
  });
  const [activeTab, setActiveTab] = useState('preview');
  const [minBlockRows, setMinBlockRows] = useState(6);
  const [searchQuery, setSearchQuery] = useState('');
  const [isDragging, setIsDragging] = useState(false);
  const [loadingText, setLoadingText] = useState('');
  const [errorMsg, setErrorMsg] = useState('');

  const fileInputRef = useRef(null);

  /* ---------- PDF INGESTION ---------- */
  const handleFile = async (file) => {
    if (!file) return;
    if (
      file.type !== 'application/pdf' &&
      !file.name.toLowerCase().endsWith('.pdf')
    ) {
      setErrorMsg('Please upload a valid PDF file.');
      return;
    }

    setErrorMsg('');
    setLoadingText(`Reading ${file.name}...`);

    try {
      const arrayBuffer = await file.arrayBuffer();
      const pdf = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;

      let allRows = [];
      let fullTextAllPages = '';
      let sharedCols = null;

      for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
        setLoadingText(`Parsing page ${pageNum} of ${pdf.numPages}...`);
        const page = await pdf.getPage(pageNum);
        const content = await page.getTextContent();

        const viewport = page.getViewport({ scale: 1.0 });
        const tokens = content.items
          .map((item) => ({
            str: (item.str || '').trim(),
            x: item.transform[4],
            y: viewport.height - item.transform[5],
            w: item.width,
            h: item.height,
          }))
          .filter((t) => t.str.length > 0);

        fullTextAllPages += tokens.map((t) => t.str).join(' ') + '\n';

        const { rows, detectedCols } = extractTableRowsFromPage(
          tokens,
          sharedCols,
          viewport.width
        );
        if (detectedCols) {
          sharedCols = detectedCols;
        }
        allRows = allRows.concat(rows);
      }

      allRows.sort((a, b) => a.sl - b.sl);

      const woMatch =
        fullTextAllPages.match(/Work Order No\s*:\s*([A-Z0-9-]+)/i) ||
        file.name.match(/(SO-\d+-\d+)/i);
      const buyerMatch = fullTextAllPages.match(
        /Buyer\s*:\s*([^,]+?)(?:,|Brand)/i
      );
      const sampleMatch = fullTextAllPages.match(/Sample\s*:\s*([A-Z0-9-]+)/i);
      const totalQtyMatch = fullTextAllPages.match(/Total Qty\s*:\s*([\d,.]+)/i);

      setPdfMetadata({
        workOrderNo: woMatch
          ? woMatch[1].trim()
          : file.name.replace(/\.pdf$/i, ''),
        buyer: buyerMatch ? buyerMatch[1].trim() : '',
        sample: sampleMatch ? sampleMatch[1].trim() : '',
        pdfTotalQty: totalQtyMatch
          ? parseFloat(totalQtyMatch[1].replace(/,/g, ''))
          : null,
      });

      setParsedItems(allRows);
    } catch (err) {
      console.error(err);
      setErrorMsg('Error parsing PDF: ' + (err.message || 'Unknown error'));
    } finally {
      setLoadingText('');
    }
  };

  /* ---------- STICKER GRID COMPUTATION ---------- */
  const { groups, filtered, excelRows } = useMemo(() => {
    const query = searchQuery.trim().toLowerCase();
    const blockMin = Number(minBlockRows) || 6;

    const filteredList = query
      ? parsedItems.filter(
          (it) =>
            it.ialNo.toLowerCase().includes(query) ||
            it.size.toLowerCase().includes(query) ||
            it.style.toLowerCase().includes(query)
        )
      : parsedItems;

    const groupList = [];
    for (const item of filteredList) {
      const key = `${item.ialNo}|||${item.mes}`;
      const lastGroup = groupList[groupList.length - 1];
      if (lastGroup && lastGroup.key === key) {
        lastGroup.items.push(item);
      } else {
        groupList.push({
          key,
          ialNo: item.ialNo,
          mes: item.mes,
          items: [item],
        });
      }
    }

    const rowsOut = [];
    let currentExcelRow = 3;

    for (const grp of groupList) {
      const blockHeight = Math.max(blockMin, Math.ceil(grp.items.length / 2));
      for (let r = 0; r < blockHeight; r++) {
        const leftItem = grp.items[r] || null;
        const rightItem = grp.items[r + blockHeight] || null;
        rowsOut.push({
          excelRow: currentExcelRow++,
          colI: leftItem ? formatStickerText(leftItem) : '',
          colJ: rightItem ? formatStickerText(rightItem) : '',
        });
      }
    }

    return {
      groups: groupList,
      filtered: filteredList,
      excelRows: rowsOut,
    };
  }, [parsedItems, searchQuery, minBlockRows]);

  const totalQty = useMemo(
    () => parsedItems.reduce((sum, it) => sum + (Number(it.qty) || 0), 0),
    [parsedItems]
  );

  const lastExcelRow = excelRows.length
    ? excelRows[excelRows.length - 1].excelRow
    : 3;

  /* ---------- INLINE ITEM UPDATE ---------- */
  const updateItem = (id, field, value) => {
    setParsedItems((prev) =>
      prev.map((it) => (it.id === id ? { ...it, [field]: value } : it))
    );
  };

  /* ---------- XLSX EXPORT (COL I & J, ROW HEIGHT 138, APTOS NARROW 18PT) ---------- */
  const exportStickerExcel = () => {
    if (!excelRows.length) return;

    const wb = XLSX.utils.book_new();
    const ws = {};

    const fontStyle = { name: 'Aptos Narrow', sz: 18, bold: false };
    const alignmentStyle = {
      horizontal: 'left',
      vertical: 'center',
      wrapText: true,
    };
    const thinBorder = {
      top: { style: 'thin', color: { rgb: '000000' } },
      left: { style: 'thin', color: { rgb: '000000' } },
      bottom: { style: 'thin', color: { rgb: '000000' } },
      right: { style: 'thin', color: { rgb: '000000' } },
    };

    const rowProps = [];
    let maxRowIdx = 2;

    for (const r of excelRows) {
      const rIdx = r.excelRow - 1;
      if (rIdx > maxRowIdx) maxRowIdx = rIdx;
      rowProps[rIdx] = { hpt: 138 };

      if (r.colI) {
        const addrI = XLSX.utils.encode_cell({ r: rIdx, c: 8 });
        ws[addrI] = {
          t: 's',
          v: r.colI,
          s: {
            font: fontStyle,
            alignment: alignmentStyle,
            border: thinBorder,
          },
        };
      }

      if (r.colJ) {
        const addrJ = XLSX.utils.encode_cell({ r: rIdx, c: 9 });
        ws[addrJ] = {
          t: 's',
          v: r.colJ,
          s: {
            font: fontStyle,
            alignment: alignmentStyle,
            border: thinBorder,
          },
        };
      }
    }

    ws['!ref'] = XLSX.utils.encode_range({
      s: { r: 0, c: 0 },
      e: { r: maxRowIdx, c: 9 },
    });

    const cols = [];
    cols[8] = { wch: 50.86 };
    cols[9] = { wch: 50.86 };
    ws['!cols'] = cols;
    ws['!rows'] = rowProps;

    ws['!margins'] = {
      left: 0.7,
      right: 0.7,
      top: 0.75,
      bottom: 0.75,
      header: 0.3,
      footer: 0.3,
    };
    ws['!pageSetup'] = {
      orientation: 'portrait',
      paperSize: 9,
    };

    wb.Workbook = {
      Names: [
        {
          Name: '_xlnm.Print_Area',
          Sheet: 0,
          Ref: `Sheet1!$I$3:$J$${lastExcelRow}`,
        },
      ],
    };

    XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
    XLSX.writeFile(wb, `${pdfMetadata.workOrderNo || 'Sticker'}_Sticker.xlsx`, {
      cellStyles: true,
    });
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased pb-16">
      {/* PRINT-ONLY STYLE OVERRIDES */}
      <style>{`
        .sticker-card-font {
          font-family: 'Arial Narrow', 'Aptos Narrow', sans-serif;
          line-height: 1.35;
        }
        @media print {
          body * { visibility: hidden; }
          #sticker-print-area, #sticker-print-area * { visibility: visible; }
          #sticker-print-area {
            position: absolute;
            left: 0;
            top: 0;
            width: 100%;
            padding: 0 !important;
          }
          #sticker-print-area thead,
          #sticker-print-area .no-print-col {
            display: none !important;
          }
          #sticker-print-area table {
            max-width: 100% !important;
            width: 100% !important;
          }
          #sticker-print-area tr {
            break-inside: avoid;
            page-break-inside: avoid;
          }
        }
      `}</style>

      <div className="max-w-7xl mx-auto px-4 sm:px-6 pt-6 space-y-6">
        {/* HERO HEADER */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/interstorff"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-200 hover:text-white transition"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Interstoff Workspace
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center text-indigo-200">
                  <FileSpreadsheet className="w-5 h-5" />
                </div>
                <div>
                  <h1 className="text-xl sm:text-2xl font-bold tracking-tight">
                    Sticker Excel Automation
                  </h1>
                  <p className="text-xs sm:text-sm text-slate-300">
                    Dynamic Work Order PDF &rarr; Formatted Sticker (.xlsx)
                  </p>
                </div>
              </div>
            </div>

            {parsedItems.length > 0 && (
              <div className="flex flex-wrap items-center gap-2.5">
                <button
                  type="button"
                  onClick={() => window.print()}
                  className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-white/10 hover:bg-white/20 text-white border border-white/15 transition cursor-pointer"
                >
                  <Printer className="w-4 h-4" />
                  Print Preview
                </button>
                <button
                  type="button"
                  onClick={exportStickerExcel}
                  className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-sm transition cursor-pointer"
                >
                  <Download className="w-4 h-4" />
                  Export Sticker (.xlsx)
                </button>
              </div>
            )}
          </div>
        </div>

        {/* UPLOAD ZONE */}
        <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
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
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={() => setIsDragging(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDragging(false);
              if (e.dataTransfer?.files?.[0]) {
                handleFile(e.dataTransfer.files[0]);
              }
            }}
            className={`rounded-2xl border-2 border-dashed p-8 text-center transition cursor-pointer ${
              isDragging
                ? 'border-indigo-500 bg-indigo-50/50'
                : 'border-slate-300 hover:border-indigo-500 hover:bg-slate-50/60'
            }`}
          >
            <input
              ref={fileInputRef}
              type="file"
              accept="application/pdf,.pdf"
              className="hidden"
              onChange={(e) => {
                if (e.target.files?.[0]) handleFile(e.target.files[0]);
                e.target.value = '';
              }}
            />
            <div className="mx-auto w-12 h-12 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center mb-3">
              <Upload className="w-6 h-6" />
            </div>
            <p className="text-sm font-semibold text-slate-900">
              Drop your Work Order PDF here, or{' '}
              <span className="text-indigo-600 underline">browse file</span>
            </p>
            <p className="text-xs text-slate-500 mt-1">
              Supports multi-page EBS365 Sales / Work Order PDFs (all pages &amp; sizes extracted automatically)
            </p>

            {loadingText && (
              <div className="mt-4 inline-flex items-center gap-2 text-xs font-medium text-indigo-600 bg-indigo-50 px-3.5 py-1.5 rounded-full">
                <Loader2 className="w-4 h-4 animate-spin" />
                <span>{loadingText}</span>
              </div>
            )}

            {errorMsg && (
              <div className="mt-4 inline-flex items-center gap-2 text-xs font-medium text-rose-700 bg-rose-50 border border-rose-200 px-3.5 py-1.5 rounded-full">
                <span>{errorMsg}</span>
              </div>
            )}
          </div>
        </section>

        {/* WORKSPACE */}
        {parsedItems.length > 0 && (
          <div className="space-y-6">
            {/* ORDER METADATA & RECONCILIATION SUMMARY */}
            <div className="grid grid-cols-2 md:grid-cols-5 gap-4">
              <div className="bg-white p-4 rounded-2xl border border-slate-200/90 shadow-xs">
                <p className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                  Work Order No
                </p>
                <p className="text-sm font-mono font-bold text-slate-900 mt-1 truncate">
                  {pdfMetadata.workOrderNo || '-'}
                </p>
              </div>

              <div className="bg-white p-4 rounded-2xl border border-slate-200/90 shadow-xs">
                <p className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                  Buyer / Sample
                </p>
                <p className="text-sm font-bold text-slate-900 mt-1 truncate">
                  {[pdfMetadata.buyer, pdfMetadata.sample]
                    .filter(Boolean)
                    .join(' • ') || '-'}
                </p>
              </div>

              <div className="bg-white p-4 rounded-2xl border border-slate-200/90 shadow-xs">
                <p className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                  IAL Groups
                </p>
                <p className="text-sm font-mono font-bold text-indigo-600 mt-1">
                  {groups.length}
                </p>
              </div>

              <div className="bg-white p-4 rounded-2xl border border-slate-200/90 shadow-xs">
                <p className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                  Total Stickers
                </p>
                <p className="text-sm font-mono font-bold text-slate-900 mt-1">
                  {filtered.length}
                </p>
              </div>

              <div className="bg-white p-4 rounded-2xl border border-slate-200/90 shadow-xs col-span-2 md:col-span-1">
                <p className="text-[11px] font-semibold text-slate-400 uppercase tracking-wider">
                  Total Quantity
                </p>
                <div className="flex items-center gap-2 mt-1">
                  <p className="text-sm font-mono font-bold text-slate-900">
                    {totalQty.toLocaleString()}
                  </p>
                  {pdfMetadata.pdfTotalQty !== null ? (
                    Math.abs(totalQty - pdfMetadata.pdfTotalQty) < 0.01 ? (
                      <span className="text-[10px] font-semibold px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700">
                        Matches PDF
                      </span>
                    ) : (
                      <span className="text-[10px] font-semibold px-2 py-0.5 rounded-full bg-amber-100 text-amber-700">
                        PDF: {pdfMetadata.pdfTotalQty}
                      </span>
                    )
                  ) : (
                    <span className="text-[10px] font-semibold px-2 py-0.5 rounded-full bg-emerald-100 text-emerald-700">
                      Parsed
                    </span>
                  )}
                </div>
              </div>
            </div>

            {/* VIEW SWITCHER & CONTROLS */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs flex flex-wrap items-center justify-between gap-4">
              <div className="flex items-center gap-1.5 bg-slate-100 p-1 rounded-xl">
                <button
                  type="button"
                  onClick={() => setActiveTab('preview')}
                  className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg transition cursor-pointer ${
                    activeTab === 'preview'
                      ? 'bg-white text-slate-900 shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <Grid className="w-3.5 h-3.5" />
                  Excel Sticker Grid Preview (Col I &amp; J)
                </button>
                <button
                  type="button"
                  onClick={() => setActiveTab('table')}
                  className={`inline-flex items-center gap-1.5 px-3.5 py-1.5 text-xs font-semibold rounded-lg transition cursor-pointer ${
                    activeTab === 'table'
                      ? 'bg-white text-slate-900 shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  <Table2 className="w-3.5 h-3.5" />
                  Parsed Line Items ({filtered.length})
                </button>
              </div>

              <div className="flex flex-wrap items-center gap-3 text-xs">
                <label className="flex items-center gap-2 text-slate-600 font-medium">
                  <span>Rows per IAL Block:</span>
                  <select
                    value={minBlockRows}
                    onChange={(e) => setMinBlockRows(Number(e.target.value))}
                    className="rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 font-medium text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  >
                    <option value={6}>6 rows (Default Sticker.xlsx)</option>
                    <option value={5}>5 rows</option>
                    <option value={7}>7 rows</option>
                    <option value={8}>8 rows</option>
                  </select>
                </label>

                <div className="relative">
                  <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                  <input
                    type="text"
                    value={searchQuery}
                    onChange={(e) => setSearchQuery(e.target.value)}
                    placeholder="Filter IAL No. or Size..."
                    className="rounded-xl bg-slate-50 border border-slate-200 pl-8 pr-3 py-1.5 text-xs w-52 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </div>
              </div>
            </div>

            {/* TAB 1: EXACT EXCEL 2-COLUMN GRID PREVIEW */}
            {activeTab === 'preview' && (
              <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
                <div className="px-5 py-3 bg-slate-50/90 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-2">
                  <span className="text-xs font-semibold text-slate-600">
                    Sheet1 &bull; Print Area:{' '}
                    <code className="text-indigo-600 font-mono">
                      $I$3:$J${lastExcelRow}
                    </code>
                  </span>
                  <span className="text-xs text-slate-400">
                    Font: Aptos Narrow 18pt &bull; Row Height: 138
                  </span>
                </div>

                <div id="sticker-print-area" className="p-6 overflow-x-auto">
                  <table className="w-full max-w-4xl mx-auto border-collapse table-fixed">
                    <thead>
                      <tr className="bg-slate-50/90 text-[11px] font-semibold text-slate-500 uppercase">
                        <th className="no-print-col w-14 border border-slate-300 py-2 text-center">
                          Row
                        </th>
                        <th className="w-1/2 border border-slate-300 py-2 text-center">
                          Column I (Width: 50.86)
                        </th>
                        <th className="w-1/2 border border-slate-300 py-2 text-center">
                          Column J (Width: 50.86)
                        </th>
                      </tr>
                    </thead>
                    <tbody>
                      {excelRows.map((r) => (
                        <tr key={r.excelRow}>
                          <td className="no-print-col border border-slate-300 bg-slate-50 text-center text-xs font-mono text-slate-400 py-2">
                            {r.excelRow}
                          </td>
                          <td className="border border-slate-800 p-3.5 align-middle sticker-card-font text-[17px] text-slate-900 whitespace-pre-line min-h-[110px]">
                            {r.colI}
                          </td>
                          <td
                            className={`${
                              r.colJ
                                ? 'border border-slate-800'
                                : 'border border-slate-200 bg-slate-50/40'
                            } p-3.5 align-middle sticker-card-font text-[17px] text-slate-900 whitespace-pre-line min-h-[110px]`}
                          >
                            {r.colJ}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </section>
            )}

            {/* TAB 2: EDITABLE LINE ITEMS TABLE */}
            {activeTab === 'table' && (
              <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-x-auto">
                <table className="w-full text-left border-collapse text-xs">
                  <thead>
                    <tr className="bg-slate-50/90 border-b border-slate-200/80 text-slate-500 uppercase text-[11px] font-semibold">
                      <th className="py-3 px-4">SL</th>
                      <th className="py-3 px-4">Style</th>
                      <th className="py-3 px-4">TPO</th>
                      <th className="py-3 px-4">IAL No.</th>
                      <th className="py-3 px-4">Measurement (Mes)</th>
                      <th className="py-3 px-4">Size</th>
                      <th className="py-3 px-4 text-right">Qty</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {parsedItems.map((it) => (
                      <tr key={it.id} className="hover:bg-slate-50/70">
                        <td className="py-2 px-4 font-mono text-slate-500">
                          {it.sl}
                        </td>
                        <td className="py-2 px-4 font-mono font-medium text-slate-800">
                          {it.style}
                        </td>
                        <td className="py-2 px-4 font-mono text-slate-600">
                          {it.tpo}
                        </td>
                        <td className="py-2 px-4">
                          <input
                            type="text"
                            value={it.ialNo}
                            onChange={(e) =>
                              updateItem(it.id, 'ialNo', e.target.value)
                            }
                            className="rounded-lg bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/30 px-2 py-1 font-mono font-medium text-slate-900 w-full outline-none"
                          />
                        </td>
                        <td className="py-2 px-4">
                          <input
                            type="text"
                            value={it.mes}
                            onChange={(e) =>
                              updateItem(it.id, 'mes', e.target.value)
                            }
                            className="rounded-lg bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/30 px-2 py-1 font-mono text-slate-700 w-full outline-none"
                          />
                        </td>
                        <td className="py-2 px-4">
                          <input
                            type="text"
                            value={it.size}
                            onChange={(e) =>
                              updateItem(it.id, 'size', e.target.value)
                            }
                            className="rounded-lg bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/30 px-2 py-1 font-mono font-semibold text-slate-800 w-20 outline-none"
                          />
                        </td>
                        <td className="py-2 px-4 text-right">
                          <input
                            type="number"
                            value={it.qty}
                            onChange={(e) =>
                              updateItem(
                                it.id,
                                'qty',
                                parseFloat(e.target.value) || 0
                              )
                            }
                            className="rounded-lg bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/30 px-2 py-1 font-mono font-bold text-right text-slate-900 w-24 outline-none"
                          />
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </section>
            )}
          </div>
        )}
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/interstoff-sticker'],
};