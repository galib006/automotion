import React, { useState, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Download,
  Archive,
  RefreshCw,
  Plus,
  Trash2,
  ChevronDown,
  ChevronUp,
  CheckCircle2,
  AlertCircle,
  SlidersHorizontal,
} from 'lucide-react';

const H1 = [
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

const H2 = [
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
  ...[1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => `KeyEntryName${n}`),
];

const META_FIELDS = [
  'CompanyName',
  'CustomerName',
  'Production',
  'BuyerName',
  'BrandName',
  'ProductCategoryName',
  'ProductSubCategoryName',
  'CustomerReferenceNo',
  'SampleName',
];

const FILES = ['Label', 'Offset', 'Poly', 'Blister', 'Gumtape', 'Elastic', 'Twill', 'Drawstring'];

const DEF_NUMS = {
  Label: ['PFL', '1404'],
  Offset: ['OFF', '3012'],
  Poly: ['POLY', '4699'],
  Blister: ['POLY', '4700'],
  Gumtape: ['GT', '405'],
  Elastic: ['', ''],
  Twill: ['TT', '467'],
  Drawstring: ['DS', '773'],
};

// [regex, file, fixed item name (null = use buyer name), options]
const RULES = [
  [/foldover/i, 'Twill', null],
  [/tunnel|elastic/i, 'Elastic', null],
  [/drawstring/i, 'Drawstring', (t) => t || 'Drawstring'],
  [
    /blister/i,
    'Blister',
    (t, d) => (/confirm|^$/i.test(d) ? 'PE Blister Poly (' : `PE Blister Poly (${d})`),
    { nc: 1, ns: 1, base: 'DZN', unit: '/PC' },
  ],
  [/gum\s*tape/i, 'Gumtape', 'GUMTAPE', { nc: 1, ns: 1, base: 'ROLL', unit: '/ROLL' }],
  [
    /indicator/i,
    'Offset',
    (t, d) => {
      const m = d.match(/^(.+?)\s*cm$/i);
      return t + (m ? ` (${m[1]}) CM` : d ? ` (${d})` : '');
    },
    { unit: '/PC' },
  ],
  [/carton\s*sticker|inner\s*sticker/i, 'Offset', (t) => t, { unit: '/PC' }],
  [/eyelet/i, 'Drawstring', 'Eyelet', { nc: 1 }],
  [/cord/i, 'Drawstring', 'Polyester Cord'],
  [/main\s*label/i, 'Label', 'MAIN LABEL'],
  [/care\s*label\s*1/i, 'Label', 'Care LABEL 1'],
  [/care\s*label\s*2/i, 'Label', 'CARE LABEL 2'],
  [/care\s*label\s*3/i, 'Label', 'CARE LABEL3'],
  [/\bpin\b/i, 'Offset', 'WAIST TAG PIN (MOI TAG)'],
  [/waist/i, 'Offset', 'WAIST TAG'],
  [/price\s*tag/i, 'Offset', 'Price Tag'],
  [/price\s*sticker/i, 'Offset', 'PRICE STICKER'],
  [/outlet/i, 'Offset', 'OUTLET TAG'],
  [/hang\s*tag/i, 'Offset', 'HANGTAG STRING'],
  [/poly\s*sticker/i, 'Offset', 'PCS POLY STICKER'],
  [/tissue/i, 'Offset', 'TISSUE'],
  [/poly/i, 'Poly', 'PE PCS POLY'],
];

const clean = (s) => String(s ?? '').replace(/\s+/g, ' ').trim();

function parseNum(v) {
  const n = typeof v === 'number' ? v : parseFloat(String(v).trim());
  return Number.isNaN(n) ? null : n;
}

const isBlankRow = (r) => r.every((x) => clean(x) === '');

function parseBookingSheet(aoa) {
  const out = [];
  let title = '';

  for (let i = 0; i < aoa.length; i++) {
    const r = aoa[i];
    const c = r.map((x) => clean(x).toLowerCase());
    const si = c.indexOf('style');
    const bi = c.findIndex((x) => x === 'body color' || x === 'color');

    if (si < 0 || bi < 0) {
      if (c[0] && c[0] !== 'sl' && c.slice(1).every((x) => !x)) {
        title = clean(r[0]);
      }
      continue;
    }

    const ii = c.indexOf('item');
    const dci = c.indexOf('drawstring color');
    const sizeRow = aoa[i + 1] || [];
    const tt = title.replace(/\s*booking\s+for.*$/i, '').trim();

    const pushGroup = (rows, item, base, dtxt) => {
      if (!rows.length) return;
      const m = RULES.find((x) => x[0].test(item)) || RULES.find((x) => x[0].test(title));
      const o = (m && m[3]) || {};
      const file = m ? m[1] : 'Skip';
      const nm =
        m && m[2] ? (typeof m[2] === 'function' ? m[2](tt, dtxt || '') : m[2]) : null;

      if (nm) rows.forEach((row) => (row.item = nm));
      if (o.nc) rows.forEach((row) => (row.color = ''));
      if (o.ns) rows.forEach((row) => (row.size = ''));

      const b = o.base || base;
      const yard = ['Elastic', 'Twill', 'Drawstring'].includes(file);
      out.push({
        id: `grp-${out.length}-${Math.random().toString(36).slice(2, 7)}`,
        title: `${title} / ${item}`.replace(/ \/ $/, '').replace(/^ \/ /, ''),
        file,
        gname: rows[0].item,
        sample: '',
        price: '',
        base: b,
        unit: o.unit || (yard ? `/${b}` : '/DZ'),
        rows,
      });
    };

    let style = '';
    let color = '';
    let item = '';
    let j;

    if (!isBlankRow(sizeRow)) {
      const rows = [];
      const ci = dci >= 0 ? dci : bi;
      const ti = c.findIndex((x) => x.startsWith('total'));
      const sizes = [];
      sizeRow.forEach((v, k) => {
        if (clean(v)) sizes.push([k, clean(v)]);
      });

      for (j = i + 2; j < aoa.length; j++) {
        const rr = aoa[j];
        if (
          rr.slice(0, 4).some((x) => clean(x).toLowerCase() === 'total') ||
          isBlankRow(rr)
        ) {
          break;
        }
        style = clean(rr[si]) || style;
        color = clean(rr[ci]) || color;
        item = ii >= 0 ? clean(rr[ii]) || item : '';
        const cl = dci >= 0 ? color.replace(/\s*colou?r$/i, '') : color;
        const vals = sizes.map(([k, s]) => [s, parseNum(rr[k])]).filter((v) => v[1] !== null);

        if (vals.length === 1 && vals[0][0] === sizes[0][1]) {
          rows.push({ style, color: cl, size: '', item, qty: Math.round(vals[0][1]), price: '' });
        } else if (!vals.length) {
          const t = parseNum(rr[ti]);
          if (t !== null) {
            rows.push({ style, color: cl, size: '', item, qty: Math.round(t), price: '' });
          }
        } else {
          vals.forEach(([s, q]) =>
            rows.push({ style, color: cl, size: s, item, qty: Math.round(q), price: '' })
          );
        }
      }
      pushGroup(rows, item, 'PC', '');
    } else {
      const ec = c.findIndex((x, k) => k !== bi && k !== dci && /color/.test(x));
      const sc = c.indexOf('size');
      const dc = c.findIndex((x) => /size \(cm\)/.test(x));
      const qc = (() => {
        const a = c.findIndex((x) => /^total.*req/.test(x));
        return a >= 0 ? a : c.findIndex((x) => /^total/.test(x));
      })();
      const base = /yds/.test(c[qc] || '') ? 'YDS' : 'PC';
      let k = i + 1;

      for (;;) {
        const rows = [];
        let started = false;
        let dtxt = '';
        let it0 = '';

        for (j = k; j < aoa.length; j++) {
          const rr = aoa[j];
          if (rr.slice(0, 4).some((x) => clean(x).toLowerCase() === 'total')) break;
          if (isBlankRow(rr)) {
            if (started) break;
            continue;
          }
          started = true;
          style = clean(rr[si]) || style;
          color = clean(rr[ec >= 0 ? ec : bi]) || color;
          const q = parseNum(rr[qc]);
          if (q === null) continue;

          const it = ii >= 0 ? clean(rr[ii]) : '';
          const sz = sc >= 0 ? clean(rr[sc]) : '';
          if (!dtxt && dc >= 0) dtxt = clean(rr[dc]);
          if (!it0) it0 = it;

          const wi = ii >= 0 && sc > ii && sc !== ec;
          rows.push({
            style,
            color,
            size: wi ? '' : sz,
            item: it + (wi && sz ? ` - ${sz}` : ''),
            qty: Math.round(q),
            price: '',
          });
        }

        pushGroup(rows, it0, base, dtxt);
        const nx = aoa[j + 1];
        if (nx && !isBlankRow(nx) && clean(nx[si])) {
          k = j + 1;
          continue;
        }
        break;
      }
    }
    i = j;
  }

  return out;
}

function applySampleNumbers(groups, nums) {
  const counters = {};
  FILES.forEach((f) => {
    counters[f] = nums[f][1] === '' ? null : Number(nums[f][1]);
  });

  return groups.map((g) => {
    if (g.file === 'Skip' || counters[g.file] === null || Number.isNaN(counters[g.file])) {
      return { ...g, sample: '' };
    }
    const sample = `${nums[g.file][0]}${String(counters[g.file]++).padStart(6, '0')}`;
    return { ...g, sample };
  });
}

// Dynamically loads ExcelJS so blank Row 2 gets solid red fill (FFFF0000),
// with automatic fallback to standard SheetJS (xlsx) if offline.
let excelJsPromise = null;
function loadExcelJS() {
  if (typeof window !== 'undefined' && window.ExcelJS) {
    return Promise.resolve(window.ExcelJS);
  }
  if (!excelJsPromise) {
    excelJsPromise = new Promise((resolve) => {
      const script = document.createElement('script');
      script.src = 'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js';
      script.async = true;
      script.onload = () => resolve(window.ExcelJS || null);
      script.onerror = () => resolve(null);
      document.head.appendChild(script);
    });
  }
  return excelJsPromise;
}

// Zero-dependency Store-mode ZIP builder for multi-file downloads
function buildZipBlob(files) {
  const crcTable = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[i] = c;
  }
  const crc32 = (buf) => {
    let c = 0xffffffff;
    for (let i = 0; i < buf.length; i++) c = crcTable[(c ^ buf[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  };

  const encoder = new TextEncoder();
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const { name, data } of files) {
    const nameBytes = encoder.encode(name);
    const crc = crc32(data);
    const size = data.length;

    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, size, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, nameBytes.length, true);
    localHeader.set(nameBytes, 30);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, size, true);
    cv.setUint32(24, size, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint32(42, offset, true);
    centralHeader.set(nameBytes, 46);

    localParts.push(localHeader, data);
    centralParts.push(centralHeader);
    offset += localHeader.length + size;
  }

  const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, files.length, true);
  ev.setUint16(10, files.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);

  return new Blob([...localParts, ...centralParts, eocd], { type: 'application/zip' });
}

export default function MaGFileGeneratorTool() {
  const [groups, setGroups] = useState([]);
  const [nums, setNums] = useState(() => {
    const init = {};
    FILES.forEach((f) => {
      init[f] = [...DEF_NUMS[f]];
    });
    return init;
  });
  const [meta, setMeta] = useState(() => {
    const init = {};
    META_FIELDS.forEach((m) => {
      init[m] = '';
    });
    return init;
  });
  const [showMeta, setShowMeta] = useState(false);
  const [dragActive, setDragActive] = useState(false);
  const [fileName, setFileName] = useState('');
  const [statusMsg, setStatusMsg] = useState('');
  const [errorMsg, setErrorMsg] = useState('');
  const fileInputRef = useRef(null);

  const usedFiles = useMemo(
    () => FILES.filter((f) => groups.some((g) => g.file === f)),
    [groups]
  );

  const statsSummary = useMemo(() => {
    const counts = FILES.map(
      (f) =>
        `${f}: ${groups
          .filter((g) => g.file === f)
          .reduce((acc, g) => acc + g.rows.length, 0)} rows`
    ).join(' · ');
    const skipped = groups.filter((g) => g.file === 'Skip').length;
    return `${counts} · Skipped groups: ${skipped}`;
  }, [groups]);

  const flashStatus = (text) => {
    setStatusMsg(text);
    setTimeout(() => {
      setStatusMsg((prev) => (prev === text ? '' : prev));
    }, 4000);
  };

  const handleFileLoad = async (file) => {
    if (!file) return;
    setErrorMsg('');
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array' });
      const aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {
        header: 1,
        defval: '',
        raw: true,
      });
      const parsed = parseBookingSheet(aoa);
      if (!parsed.length) {
        setErrorMsg(
          'No booking tables found. Expected columns: Style, Body Color, Item, sizes.'
        );
        return;
      }
      setFileName(file.name);
      setGroups(applySampleNumbers(parsed, nums));
      flashStatus(`Parsed ${parsed.length} booking group(s)`);
    } catch (err) {
      setErrorMsg(`Could not read this file: ${err.message}`);
    }
  };

  const handleNumChange = (fileKey, idx, val) => {
    setNums((prev) => ({
      ...prev,
      [fileKey]: idx === 0 ? [val, prev[fileKey][1]] : [prev[fileKey][0], val],
    }));
  };

  const handleApplySampleNumbers = () => {
    setGroups((prev) => applySampleNumbers(prev, nums));
    flashStatus('Applied sample numbers');
  };

  const handleGroupFieldChange = (groupIndex, field, value) => {
    setGroups((prev) => {
      const updated = prev.map((g, idx) => {
        if (idx !== groupIndex) return g;
        const nextGroup = { ...g, [field]: value };
        if (field === 'price') {
          nextGroup.rows = g.rows.map((r) => ({ ...r, price: value }));
        } else if (field === 'gname') {
          nextGroup.rows = g.rows.map((r) => ({ ...r, item: value }));
        }
        return nextGroup;
      });
      return field === 'file' ? applySampleNumbers(updated, nums) : updated;
    });
  };

  const handleRowFieldChange = (groupIndex, rowIndex, field, rawVal) => {
    setGroups((prev) =>
      prev.map((g, gi) => {
        if (gi !== groupIndex) return g;
        const nextRows = g.rows.map((r, ri) => {
          if (ri !== rowIndex) return r;
          const val = field === 'qty' && rawVal !== '' ? Number(rawVal) : rawVal;
          return { ...r, [field]: val };
        });
        return { ...g, rows: nextRows };
      })
    );
  };

  const handleDeleteRow = (groupIndex, rowIndex) => {
    setGroups((prev) =>
      prev.map((g, gi) => {
        if (gi !== groupIndex) return g;
        return { ...g, rows: g.rows.filter((_, ri) => ri !== rowIndex) };
      })
    );
  };

  const handleAddRow = (groupIndex) => {
    setGroups((prev) =>
      prev.map((g, gi) => {
        if (gi !== groupIndex) return g;
        const template = g.rows[g.rows.length - 1] || {
          style: '',
          color: '',
          size: '',
          item: g.gname,
          qty: '',
          price: g.price,
        };
        return { ...g, rows: [...g.rows, { ...template }] };
      })
    );
  };

  const buildRowsForFile = (fileKey) => {
    const metaVals = META_FIELDS.map((m) => meta[m]);
    const rows = [];
    groups
      .filter((g) => g.file === fileKey)
      .forEach((g) => {
        g.rows.forEach((r) => {
          rows.push([
            ...metaVals,
            g.sample,
            r.style,
            r.color,
            '',
            '',
            '',
            r.size,
            '',
            '',
            r.item,
            r.qty === '' ? '' : Number(r.qty),
            g.base,
            r.price === '' ? '' : Number(r.price),
            g.unit,
          ]);
        });
      });
    return rows;
  };

  const buildWorkbookBytes = async (fileKey) => {
    const rows = buildRowsForFile(fileKey);
    if (!rows.length) return null;

    const ExcelJS = await loadExcelJS();
    if (ExcelJS) {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      ws.addRow(H1);
      const blankRow = ws.addRow(new Array(H1.length).fill(null));
      for (let c = 1; c <= H1.length; c++) {
        blankRow.getCell(c).fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFF0000' },
        };
      }
      rows.forEach((r) => ws.addRow(r));
      wb.addWorksheet('Sheet2').addRow(H2);
      const buffer = await wb.xlsx.writeBuffer();
      return new Uint8Array(buffer);
    }

    const wb = XLSX.utils.book_new();
    const ws1 = XLSX.utils.aoa_to_sheet([H1, new Array(H1.length).fill(null), ...rows]);
    const ws2 = XLSX.utils.aoa_to_sheet([H2]);
    XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, ws2, 'Sheet2');
    const out = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    return new Uint8Array(out);
  };

  const triggerDownload = (filename, blob) => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    flashStatus(`Downloaded ${filename}`);
  };

  const handleDownloadSingle = async (fileKey) => {
    const bytes = await buildWorkbookBytes(fileKey);
    if (!bytes) return;
    const blob = new Blob([bytes], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    triggerDownload(`G-${fileKey}.xlsx`, blob);
  };

  const handleDownloadAllZip = async () => {
    const entries = [];
    for (const f of usedFiles) {
      const bytes = await buildWorkbookBytes(f);
      if (bytes) entries.push({ name: `G-${f}.xlsx`, data: bytes });
    }
    if (!entries.length) {
      flashStatus('No data yet.');
      return;
    }
    triggerDownload('G-Files.zip', buildZipBlob(entries));
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased">
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-6 sm:py-8 space-y-6">
        {/* Hero Header */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/m-and-a"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-300 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to M&amp;A
              </Link>
              <div className="flex items-center gap-3">
                <div className="p-2.5 rounded-2xl bg-indigo-500/20 border border-indigo-400/30">
                  <FileSpreadsheet className="w-6 h-6 text-indigo-300" />
                </div>
                <div>
                  <h1 className="text-2xl sm:text-3xl font-bold tracking-tight">
                    M&amp;A G-File Generator
                  </h1>
                  <p className="text-sm text-slate-300 mt-0.5">
                    Upload the buyer’s booking file. The G-files are built automatically (row 2 is
                    left blank with a red background). Everything on this page stays editable.
                  </p>
                </div>
              </div>
            </div>

            {fileName && (
              <div className="inline-flex items-center gap-2 px-3.5 py-2 rounded-2xl bg-white/10 border border-white/15 text-xs font-mono text-indigo-100">
                <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
                <span className="truncate max-w-[240px]">{fileName}</span>
              </div>
            )}
          </div>
        </div>

        {/* Upload Dropzone */}
        <div
          onClick={() => fileInputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragActive(true);
          }}
          onDragEnter={(e) => {
            e.preventDefault();
            setDragActive(true);
          }}
          onDragLeave={(e) => {
            e.preventDefault();
            setDragActive(false);
          }}
          onDrop={(e) => {
            e.preventDefault();
            setDragActive(false);
            handleFileLoad(e.dataTransfer.files?.[0]);
          }}
          className={`bg-white rounded-2xl border-2 border-dashed p-8 text-center cursor-pointer transition-all shadow-xs ${
            dragActive
              ? 'border-indigo-500 bg-indigo-50/70'
              : 'border-slate-300 hover:border-indigo-400 hover:bg-slate-50/80'
          }`}
        >
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls"
            className="hidden"
            onChange={(e) => handleFileLoad(e.target.files?.[0])}
          />
          <div className="mx-auto w-12 h-12 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center mb-3">
            <Upload className="w-6 h-6" />
          </div>
          <p className="text-sm font-semibold text-slate-900">
            Click or drop the buyer’s Excel file here
          </p>
          <p className="text-xs text-slate-500 mt-1">
            .xlsx / .xls booking file (Labels, Tags, Poly, Elastic, Drawstring …)
          </p>
        </div>

        {errorMsg && (
          <div className="flex items-center gap-2.5 p-4 rounded-2xl bg-rose-50 border border-rose-200 text-rose-700 text-sm">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span>{errorMsg}</span>
          </div>
        )}

        {groups.length > 0 && (
          <>
            {/* Sample No. Prefixes & Optional Header Fields */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
              {usedFiles.length > 0 && (
                <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-6 gap-3">
                  {usedFiles.map((f) => (
                    <React.Fragment key={f}>
                      <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                        <span>{f} prefix</span>
                        <input
                          type="text"
                          value={nums[f][0]}
                          onChange={(e) => handleNumChange(f, 0, e.target.value)}
                          className="px-3 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>
                      <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                        <span>{f} Sample No. start</span>
                        <input
                          type="number"
                          value={nums[f][1]}
                          onChange={(e) => handleNumChange(f, 1, e.target.value)}
                          className="px-3 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>
                    </React.Fragment>
                  ))}
                </div>
              )}

              <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
                <button
                  type="button"
                  onClick={handleApplySampleNumbers}
                  className="inline-flex items-center gap-2 px-4 py-2 rounded-xl text-sm font-medium bg-slate-900 hover:bg-indigo-600 text-white transition-colors cursor-pointer"
                >
                  <RefreshCw className="w-4 h-4" />
                  Apply Sample No.
                </button>

                <button
                  type="button"
                  onClick={() => setShowMeta((v) => !v)}
                  className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700 hover:text-indigo-600 cursor-pointer"
                >
                  <SlidersHorizontal className="w-3.5 h-3.5" />
                  Header fields (optional, same on every row)
                  {showMeta ? (
                    <ChevronUp className="w-4 h-4" />
                  ) : (
                    <ChevronDown className="w-4 h-4" />
                  )}
                </button>
              </div>

              {showMeta && (
                <div className="grid grid-cols-1 sm:grid-cols-3 lg:grid-cols-5 gap-3 pt-3 border-t border-slate-100">
                  {META_FIELDS.map((field) => (
                    <label
                      key={field}
                      className="flex flex-col gap-1 text-xs font-medium text-slate-600"
                    >
                      <span>{field}</span>
                      <input
                        type="text"
                        value={meta[field]}
                        onChange={(e) =>
                          setMeta((prev) => ({ ...prev, [field]: e.target.value }))
                        }
                        className="px-3 py-1.5 text-sm rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </label>
                  ))}
                </div>
              )}
            </div>

            {/* Extracted Item Groups */}
            <div className="space-y-4">
              {groups.map((g, gi) => {
                const isSkipped = g.file === 'Skip';
                return (
                  <section
                    key={g.id}
                    className={`bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs transition-opacity ${
                      isSkipped ? 'opacity-60' : ''
                    }`}
                  >
                    <div className="flex flex-wrap items-center justify-between gap-2 pb-3 mb-4 border-b border-slate-100">
                      <h2 className="text-sm font-bold text-slate-900">{g.title}</h2>
                      <span
                        className={`text-xs font-mono px-2.5 py-0.5 rounded-full ${
                          isSkipped
                            ? 'bg-slate-100 text-slate-600'
                            : 'bg-indigo-50 text-indigo-700 font-semibold'
                        }`}
                      >
                        {isSkipped ? 'Skipped' : `G-${g.file}.xlsx · ${g.rows.length} row(s)`}
                      </span>
                    </div>

                    {/* Group Controls */}
                    <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3 mb-4">
                      <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                        <span>Goes to</span>
                        <select
                          value={g.file}
                          onChange={(e) => handleGroupFieldChange(gi, 'file', e.target.value)}
                          className="px-3 py-1.5 text-sm rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        >
                          {[...FILES, 'Skip'].map((opt) => (
                            <option key={opt} value={opt}>
                              {opt}
                            </option>
                          ))}
                        </select>
                      </label>

                      <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                        <span>Item name (all rows)</span>
                        <input
                          type="text"
                          value={g.gname}
                          onChange={(e) => handleGroupFieldChange(gi, 'gname', e.target.value)}
                          className="px-3 py-1.5 text-sm rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>

                      <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                        <span>Sample No.</span>
                        <input
                          type="text"
                          value={g.sample}
                          onChange={(e) => handleGroupFieldChange(gi, 'sample', e.target.value)}
                          className="px-3 py-1.5 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>

                      <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                        <span>Price</span>
                        <input
                          type="number"
                          step="any"
                          value={g.price}
                          onChange={(e) => handleGroupFieldChange(gi, 'price', e.target.value)}
                          className="px-3 py-1.5 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>

                      <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                        <span>Base</span>
                        <input
                          type="text"
                          value={g.base}
                          onChange={(e) => handleGroupFieldChange(gi, 'base', e.target.value)}
                          className="px-3 py-1.5 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>

                      <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                        <span>Unit</span>
                        <input
                          type="text"
                          value={g.unit}
                          onChange={(e) => handleGroupFieldChange(gi, 'unit', e.target.value)}
                          className="px-3 py-1.5 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>
                    </div>

                    {/* Editable Data Table */}
                    <div className="overflow-x-auto rounded-xl border border-slate-200/80">
                      <table className="w-full min-w-[680px] border-collapse text-left">
                        <thead>
                          <tr className="bg-slate-50/90 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                            <th className="py-2.5 px-3">Style</th>
                            <th className="py-2.5 px-3">Color</th>
                            <th className="py-2.5 px-3 w-28">Size</th>
                            <th className="py-2.5 px-3">Item</th>
                            <th className="py-2.5 px-3 w-28">Qty</th>
                            <th className="py-2.5 px-3 w-28">Price</th>
                            <th className="py-2.5 px-2 w-10 text-center"></th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100 text-sm">
                          {g.rows.map((r, ri) => (
                            <tr key={ri} className="hover:bg-slate-50/60">
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.style}
                                  onChange={(e) =>
                                    handleRowFieldChange(gi, ri, 'style', e.target.value)
                                  }
                                  className="w-full px-2.5 py-1 text-xs font-mono rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.color}
                                  onChange={(e) =>
                                    handleRowFieldChange(gi, ri, 'color', e.target.value)
                                  }
                                  className="w-full px-2.5 py-1 text-xs rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.size}
                                  onChange={(e) =>
                                    handleRowFieldChange(gi, ri, 'size', e.target.value)
                                  }
                                  className="w-full px-2.5 py-1 text-xs font-mono rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.item}
                                  onChange={(e) =>
                                    handleRowFieldChange(gi, ri, 'item', e.target.value)
                                  }
                                  className="w-full px-2.5 py-1 text-xs rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="number"
                                  step="any"
                                  value={r.qty}
                                  onChange={(e) =>
                                    handleRowFieldChange(gi, ri, 'qty', e.target.value)
                                  }
                                  className="w-full px-2.5 py-1 text-xs font-mono rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="number"
                                  step="any"
                                  value={r.price}
                                  onChange={(e) =>
                                    handleRowFieldChange(gi, ri, 'price', e.target.value)
                                  }
                                  className="w-full px-2.5 py-1 text-xs font-mono rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                                />
                              </td>
                              <td className="p-1.5 text-center">
                                <button
                                  type="button"
                                  onClick={() => handleDeleteRow(gi, ri)}
                                  title="Delete row"
                                  className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors cursor-pointer"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>

                    <button
                      type="button"
                      onClick={() => handleAddRow(gi)}
                      className="mt-3 inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium text-slate-700 bg-slate-100 hover:bg-slate-200 transition-colors cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      Add row
                    </button>
                  </section>
                );
              })}
            </div>

            {/* Download Action Bar */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs flex flex-wrap items-center gap-3">
              {usedFiles.map((f) => (
                <button
                  key={f}
                  type="button"
                  onClick={() => handleDownloadSingle(f)}
                  className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs transition-colors cursor-pointer"
                >
                  <Download className="w-4 h-4" />
                  Download G-{f}.xlsx
                </button>
              ))}

              {usedFiles.length > 1 && (
                <button
                  type="button"
                  onClick={handleDownloadAllZip}
                  className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-semibold bg-indigo-600 hover:bg-indigo-700 text-white shadow-xs transition-colors cursor-pointer"
                >
                  <Archive className="w-4 h-4" />
                  Download all (ZIP)
                </button>
              )}

              {statusMsg && (
                <span className="text-sm font-semibold text-emerald-600 ml-auto">
                  {statusMsg}
                </span>
              )}
            </div>

            {/* Stats & Notes */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-4 sm:p-5 shadow-xs space-y-2">
              <div className="text-xs font-mono text-slate-700">{statsSummary}</div>
              <p className="text-xs text-slate-500">
                Quantities are rounded to whole numbers (for example 259.56 becomes 260). Items
                with no matching rule (for example Magnet, Rubber Patch) are set to Skip. Pick a
                file for them if you need them.
              </p>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/ma-g-file-generator'],
};