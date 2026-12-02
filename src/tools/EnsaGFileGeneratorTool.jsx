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
  Trash2,
  Plus,
  X,
  ChevronDown,
  ChevronRight,
  CheckCircle2,
  AlertCircle,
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

const DEF = {
  Label: ['PFL', 1404],
  Offset: ['OFF', 3012],
  Poly: ['POLY', 4699],
  Blister: ['POLY', 4700],
  Gumtape: ['GT', 405],
  Elastic: ['ELA', 1433],
  Twill: ['TT', 467],
  Drawstring: ['DS', 773],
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
    { unit: '/DZ', price: '0.07' },
  ],
  [/carton\s*sticker|inner\s*sticker/i, 'Offset', (t) => t, { unit: '/DZ', price: '0.17' }],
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

const PR = [
  [/^main label/i, '0.15'],
  [/^care label/i, '0.045'],
  [/^price tag/i, '0.15'],
  [/^price sticker/i, '0.15'],
  [/^outlet tag/i, '0.17'],
  [/^hangtag/i, '0.12'],
  [/poly sticker/i, '0.03'],
  [/^waist tag pin/i, '0.0144'],
  [/^waist tag/i, '0.08'],
  [/drawstring/i, '0.09', '/PC'],
  [/^eyelet/i, '0.084', '/DZ'],
  [/cord/i, '0.03', '/DZ'],
  [/^tunnel elastic/i, '0.0473'],
  [/^foldover/i, '0.06'],
  [/^gumtape/i, '0.7'],
];

const clean = (s) => String(s ?? '').replace(/\s+/g, ' ').trim();

const num = (v) => {
  const n = typeof v === 'number' ? v : parseFloat(String(v).trim());
  return Number.isNaN(n) ? null : n;
};

const blank = (r) => r.every((x) => clean(x) === '');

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
      const m = RULES.find((x) => x[0].test(title)) || RULES.find((x) => x[0].test(item));
      const o = (m && m[3]) || {};
      const file = m ? m[1] : 'Skip';
      const nm = m && m[2] ? (typeof m[2] === 'function' ? m[2](tt, dtxt || '') : m[2]) : null;

      if (nm) {
        rows.forEach((row) => {
          row.item = nm;
        });
      }
      rows.forEach((row) => {
        row.item = row.item.replace(/^(tunnel elastic)(?!\s*600d)/i, '$1 600D');
      });
      if (o.nc) {
        rows.forEach((row) => {
          row.color = '';
        });
      }
      if (o.ns) {
        rows.forEach((row) => {
          row.size = '';
        });
      }

      const pe = PR.find((x) => x[0].test(rows[0].item));
      const pr = o.price || (pe ? pe[1] : null) || ({ Elastic: '0.0473' }[file] || '0');
      rows.forEach((row) => {
        row.price = pr;
      });

      const b = o.base || base;
      const yard = ['Elastic', 'Twill', 'Drawstring'].includes(file);

      out.push({
        title: `${title} / ${item}`.replace(/ \/ $/, '').replace(/^ \/ /, ''),
        file,
        gname: rows[0].item,
        sample: '',
        price: pr,
        base: b,
        unit: o.unit || (pe && pe[2]) || (yard ? `/${b}` : '/DZ'),
        rows,
      });
    };

    let style = '';
    let color = '';
    let item = '';
    let j;

    if (!blank(sizeRow)) {
      const rows = [];
      const ci = dci >= 0 ? dci : bi;
      const ti = c.findIndex((x) => x.startsWith('total'));
      const sizes = [];
      sizeRow.forEach((v, k) => {
        if (clean(v)) sizes.push([k, clean(v)]);
      });

      for (j = i + 2; j < aoa.length; j++) {
        const rr = aoa[j];
        if (rr.slice(0, 4).some((x) => clean(x).toLowerCase() === 'total') || blank(rr)) break;
        style = clean(rr[si]) || style;
        color = clean(rr[ci]) || color;
        item = ii >= 0 ? clean(rr[ii]) || item : '';
        const cl = dci >= 0 ? color.replace(/\s*colou?r$/i, '') : color;
        const vals = sizes.map(([k, s]) => [s, num(rr[k])]).filter((v) => v[1] !== null);

        if (vals.length === 1 && vals[0][0] === sizes[0][1]) {
          rows.push({ style, color: cl, size: '', item, qty: Math.round(vals[0][1]), price: '' });
        } else if (!vals.length) {
          const t = num(rr[ti]);
          if (t !== null) {
            rows.push({ style, color: cl, size: '', item, qty: Math.round(t), price: '' });
          }
        } else {
          vals.forEach(([s, q]) => {
            rows.push({ style, color: cl, size: s, item, qty: Math.round(q), price: '' });
          });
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
          if (blank(rr)) {
            if (started) break;
            continue;
          }
          started = true;
          style = clean(rr[si]) || style;
          color = clean(rr[ec >= 0 ? ec : bi]) || color;
          const q = num(rr[qc]);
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
        if (nx && !blank(nx) && clean(nx[si])) {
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

function applySampleNumbers(groups, numConfig) {
  const counters = {};
  FILES.forEach((f) => {
    counters[f] = numConfig[f][1] === '' ? null : Number(numConfig[f][1]);
  });

  return groups.map((g) => {
    if (g.file === 'Skip' || counters[g.file] === null || Number.isNaN(counters[g.file])) {
      return { ...g, sample: '' };
    }
    const sample = `${numConfig[g.file][0]}${String(counters[g.file]++).padStart(6, '0')}`;
    return { ...g, sample };
  });
}

function loadExternalScript(globalName, src) {
  return new Promise((resolve) => {
    if (window[globalName]) {
      resolve(window[globalName]);
      return;
    }
    const existing = document.querySelector(`script[src="${src}"]`);
    if (existing) {
      existing.addEventListener('load', () => resolve(window[globalName] || null));
      existing.addEventListener('error', () => resolve(null));
      return;
    }
    const script = document.createElement('script');
    script.src = src;
    script.async = true;
    script.onload = () => resolve(window[globalName] || null);
    script.onerror = () => resolve(null);
    document.head.appendChild(script);
  });
}

function createInitialNumState() {
  const obj = {};
  FILES.forEach((f) => {
    obj[f] = [DEF[f][0], String(DEF[f][1])];
  });
  return obj;
}

function createInitialMetaState() {
  const obj = {};
  META_FIELDS.forEach((m) => {
    obj[m] = '';
  });
  return obj;
}

export default function EnsaGFileGeneratorTool() {
  const [groups, setGroups] = useState([]);
  const [numConfig, setNumConfig] = useState(createInitialNumState);
  const [meta, setMeta] = useState(createInitialMetaState);
  const [metaOpen, setMetaOpen] = useState(false);
  const [dragOver, setDragOver] = useState(false);
  const [statusMsg, setStatusMsg] = useState('');
  const [errorMsg, setErrorMsg] = useState('');
  const [fileName, setFileName] = useState('');
  const fileInputRef = useRef(null);

  const usedFiles = useMemo(
    () => FILES.filter((f) => groups.some((g) => g.file === f)),
    [groups]
  );

  const showToast = (text) => {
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
        setErrorMsg('No booking tables found. Expected columns: Style, Body Color, Item, sizes.');
        return;
      }
      setFileName(file.name);
      setGroups(applySampleNumbers(parsed, numConfig));
      showToast(`Loaded ${parsed.length} item group(s) from ${file.name}`);
    } catch (err) {
      setErrorMsg(`Could not read this file: ${err.message}`);
    }
  };

  const handleNumChange = (fileKey, idx, value) => {
    const updatedNum = {
      ...numConfig,
      [fileKey]: idx === 0 ? [value, numConfig[fileKey][1]] : [numConfig[fileKey][0], value],
    };
    setNumConfig(updatedNum);
    setGroups((prev) => applySampleNumbers(prev, updatedNum));
  };

  const handleApplySampleNo = () => {
    setGroups((prev) => applySampleNumbers(prev, numConfig));
    showToast('Sample numbers recalculated.');
  };

  const handleClearAll = () => {
    setGroups([]);
    setFileName('');
    setErrorMsg('');
    setStatusMsg('');
  };

  const handleGroupFieldChange = (gi, key, value) => {
    setGroups((prev) => {
      const next = prev.map((g, idx) => {
        if (idx !== gi) return g;
        const updatedGroup = { ...g, [key]: value };
        if (key === 'price' || key === 'gname') {
          const rowKey = key === 'price' ? 'price' : 'item';
          updatedGroup.rows = g.rows.map((r) => ({ ...r, [rowKey]: value }));
        }
        return updatedGroup;
      });
      return key === 'file' ? applySampleNumbers(next, numConfig) : next;
    });
  };

  const handleRowFieldChange = (gi, ri, key, value) => {
    setGroups((prev) =>
      prev.map((g, idx) => {
        if (idx !== gi) return g;
        const rows = g.rows.map((r, rIdx) => {
          if (rIdx !== ri) return r;
          return {
            ...r,
            [key]: key === 'qty' && value !== '' ? Number(value) : value,
          };
        });
        return { ...g, rows };
      })
    );
  };

  const handleDeleteRow = (gi, ri) => {
    setGroups((prev) =>
      prev.map((g, idx) => {
        if (idx !== gi) return g;
        return { ...g, rows: g.rows.filter((_, rIdx) => rIdx !== ri) };
      })
    );
  };

  const handleAddRow = (gi) => {
    setGroups((prev) =>
      prev.map((g, idx) => {
        if (idx !== gi) return g;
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
    const metaValues = META_FIELDS.map((m) => meta[m] || '');
    const out = [];
    groups
      .filter((g) => g.file === fileKey)
      .forEach((g) => {
        g.rows.forEach((r) => {
          out.push([
            ...metaValues,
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
    return out;
  };

  const createExcelBlob = async (fileKey) => {
    const rows = buildRowsForFile(fileKey);
    if (!rows.length) return null;

    const ExcelJS = await loadExternalScript(
      'ExcelJS',
      'https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js'
    );

    if (ExcelJS) {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet('Sheet1');
      ws.addRow(H1);
      const bl = ws.addRow(new Array(H1.length).fill(null));
      for (let c = 1; c <= H1.length; c++) {
        bl.getCell(c).fill = {
          type: 'pattern',
          pattern: 'solid',
          fgColor: { argb: 'FFFF0000' },
        };
      }
      rows.forEach((r) => ws.addRow(r));
      wb.addWorksheet('Sheet2').addRow(H2);
      const buffer = await wb.xlsx.writeBuffer();
      return new Blob([buffer], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
    }

    // Fallback using bundled SheetJS if CDN is offline
    const wb = XLSX.utils.book_new();
    const sheet1Data = [H1, new Array(H1.length).fill(''), ...rows];
    const ws1 = XLSX.utils.aoa_to_sheet(sheet1Data);
    const ws2 = XLSX.utils.aoa_to_sheet([H2]);
    XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, ws2, 'Sheet2');
    const wbout = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    return new Blob([wbout], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
  };

  const triggerDownload = (name, blob) => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast(`Downloaded ${name}`);
  };

  const handleDownloadSingle = async (fileKey) => {
    const blob = await createExcelBlob(fileKey);
    if (blob) {
      triggerDownload(`G-${fileKey}.xlsx`, blob);
    }
  };

  const handleDownloadAllZip = async () => {
    const JSZip = await loadExternalScript(
      'JSZip',
      'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js'
    );

    if (!JSZip) {
      // Fallback: sequentially download each G-file if JSZip CDN is unavailable
      for (const f of usedFiles) {
        await handleDownloadSingle(f);
      }
      return;
    }

    const zip = new JSZip();
    let count = 0;
    for (const f of usedFiles) {
      const blob = await createExcelBlob(f);
      if (blob) {
        zip.file(`G-${f}.xlsx`, blob);
        count++;
      }
    }
    if (!count) {
      showToast('No data yet.');
      return;
    }
    const zipBlob = await zip.generateAsync({ type: 'blob' });
    triggerDownload('G-Files.zip', zipBlob);
  };

  const skippedCount = useMemo(
    () => groups.filter((g) => g.file === 'Skip').length,
    [groups]
  );

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased">
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-6 sm:py-8 space-y-6">
        {/* Hero Header */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/ensa"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-200 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Ensa / Chaity Tools
              </Link>
              <div className="flex items-center gap-3">
                <div className="p-2.5 rounded-2xl bg-white/10 border border-white/15">
                  <FileSpreadsheet className="w-6 h-6 text-indigo-300" />
                </div>
                <div>
                  <h1 className="text-2xl sm:text-3xl font-bold tracking-tight">
                    G-File Generator
                  </h1>
                  <p className="text-sm text-slate-300 mt-0.5">
                    Upload the buyer’s booking file. G-files are built automatically (row 2 left blank with red fill) and every field remains editable.
                  </p>
                </div>
              </div>
            </div>

            {fileName && (
              <div className="px-3.5 py-2 rounded-xl bg-white/10 border border-white/15 text-xs font-mono text-indigo-200">
                Active File: <span className="text-white font-semibold">{fileName}</span>
              </div>
            )}
          </div>
        </div>

        {/* Dropzone */}
        <div
          onClick={() => fileInputRef.current?.click()}
          onDragOver={(e) => {
            e.preventDefault();
            setDragOver(true);
          }}
          onDragEnter={(e) => {
            e.preventDefault();
            setDragOver(true);
          }}
          onDragLeave={(e) => {
            e.preventDefault();
            setDragOver(false);
          }}
          onDrop={(e) => {
            e.preventDefault();
            setDragOver(false);
            handleFileLoad(e.dataTransfer.files?.[0]);
          }}
          className={`bg-white rounded-2xl border-2 border-dashed p-8 text-center cursor-pointer transition-all shadow-xs ${
            dragOver
              ? 'border-indigo-500 bg-indigo-50/70'
              : 'border-slate-300 hover:border-indigo-400 hover:bg-slate-50/80'
          }`}
        >
          <input
            ref={fileInputRef}
            type="file"
            accept=".xlsx,.xls"
            className="hidden"
            onChange={async (e) => {
              await handleFileLoad(e.target.files?.[0]);
              e.target.value = '';
            }}
          />
          <div className="mx-auto w-12 h-12 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center mb-3">
            <Upload className="w-6 h-6" />
          </div>
          <p className="text-sm font-semibold text-slate-900">
            Click or drop the buyer’s Excel file here
          </p>
          <p className="text-xs text-slate-500 mt-1">
            Supports .xlsx / .xls booking files (Labels, Tags, Poly, Elastic, Twill, Drawstring…)
          </p>
        </div>

        {errorMsg && (
          <div className="rounded-2xl bg-rose-50 border border-rose-200 px-4 py-3 text-sm text-rose-700 flex items-center gap-2">
            <AlertCircle className="w-4 h-4 shrink-0" />
            <span>{errorMsg}</span>
          </div>
        )}

        {groups.length > 0 && (
          <>
            {/* Prefix & Sample Number Controls + Optional Header Fields */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
              {usedFiles.length > 0 && (
                <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-6 gap-3">
                  {usedFiles.map((f) => (
                    <React.Fragment key={f}>
                      <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                        <span>{f} prefix</span>
                        <input
                          type="text"
                          value={numConfig[f][0]}
                          onChange={(e) => handleNumChange(f, 0, e.target.value)}
                          className="rounded-xl bg-slate-50 border border-slate-200 px-3 py-1.5 text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>
                      <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                        <span>{f} Sample No. start</span>
                        <input
                          type="number"
                          value={numConfig[f][1]}
                          onChange={(e) => handleNumChange(f, 1, e.target.value)}
                          className="rounded-xl bg-slate-50 border border-slate-200 px-3 py-1.5 text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>
                    </React.Fragment>
                  ))}
                </div>
              )}

              <div className="flex flex-wrap items-center gap-2.5">
                <button
                  type="button"
                  onClick={handleApplySampleNo}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold px-3.5 py-2 transition-colors cursor-pointer"
                >
                  <RefreshCw className="w-3.5 h-3.5" />
                  Apply Sample No.
                </button>
                <button
                  type="button"
                  onClick={handleClearAll}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-slate-900 hover:bg-indigo-600 text-white text-xs font-semibold px-3.5 py-2 transition-colors cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  Clear all data
                </button>
              </div>

              <div className="border-t border-slate-100 pt-3">
                <button
                  type="button"
                  onClick={() => setMetaOpen((o) => !o)}
                  className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-700 hover:text-indigo-600 transition-colors cursor-pointer"
                >
                  {metaOpen ? (
                    <ChevronDown className="w-4 h-4" />
                  ) : (
                    <ChevronRight className="w-4 h-4" />
                  )}
                  Header fields (optional, same on every row)
                </button>

                {metaOpen && (
                  <div className="grid grid-cols-1 sm:grid-cols-3 lg:grid-cols-5 gap-3 mt-3">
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
                          className="rounded-xl bg-slate-50 border border-slate-200 px-3 py-1.5 text-sm text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>
                    ))}
                  </div>
                )}
              </div>
            </div>

            {/* Parsed Item Groups */}
            <div className="space-y-4">
              {groups.map((g, gi) => (
                <section
                  key={gi}
                  className={`bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs transition-opacity ${
                    g.file === 'Skip' ? 'opacity-60' : ''
                  }`}
                >
                  <div className="flex flex-wrap items-center justify-between gap-2 pb-3 mb-3 border-b border-slate-100">
                    <h2 className="text-sm font-bold text-slate-900">{g.title}</h2>
                    <span
                      className={`px-2.5 py-0.5 rounded-full text-xs font-semibold ${
                        g.file === 'Skip'
                          ? 'bg-slate-100 text-slate-600'
                          : 'bg-indigo-50 text-indigo-700'
                      }`}
                    >
                      {g.file === 'Skip' ? 'Skipped' : `G-${g.file}.xlsx`}
                    </span>
                  </div>

                  {/* Group-level Controls */}
                  <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3 mb-4">
                    <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                      <span>Goes to</span>
                      <select
                        value={g.file}
                        onChange={(e) => handleGroupFieldChange(gi, 'file', e.target.value)}
                        className="rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-sm text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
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
                        className="rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-sm text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </label>

                    <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                      <span>Sample No.</span>
                      <input
                        type="text"
                        value={g.sample}
                        onChange={(e) => handleGroupFieldChange(gi, 'sample', e.target.value)}
                        className="rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </label>

                    <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                      <span>Price</span>
                      <input
                        type="number"
                        step="any"
                        value={g.price}
                        onChange={(e) => handleGroupFieldChange(gi, 'price', e.target.value)}
                        className="rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </label>

                    <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                      <span>Base</span>
                      <input
                        type="text"
                        value={g.base}
                        onChange={(e) => handleGroupFieldChange(gi, 'base', e.target.value)}
                        className="rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </label>

                    <label className="flex flex-col gap-1 text-xs font-medium text-slate-600">
                      <span>Unit</span>
                      <input
                        type="text"
                        value={g.unit}
                        onChange={(e) => handleGroupFieldChange(gi, 'unit', e.target.value)}
                        className="rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-sm font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </label>
                  </div>

                  {/* Editable Rows Table */}
                  <div className="overflow-x-auto rounded-xl border border-slate-200/80">
                    <table className="w-full min-w-[680px] text-left border-collapse">
                      <thead>
                        <tr className="bg-slate-50/90 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                          <th className="py-2 px-2.5">Style</th>
                          <th className="py-2 px-2.5">Color</th>
                          <th className="py-2 px-2.5">Size</th>
                          <th className="py-2 px-2.5">Item</th>
                          <th className="py-2 px-2.5 w-28">Qty</th>
                          <th className="py-2 px-2.5 w-28">Price</th>
                          <th className="py-2 px-2 w-10 text-center"></th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-sm">
                        {g.rows.map((r, ri) => (
                          <tr key={ri} className="hover:bg-slate-50/60">
                            {['style', 'color', 'size', 'item', 'qty', 'price'].map((k) => {
                              const isNumeric = k === 'qty' || k === 'price';
                              return (
                                <td key={k} className="p-1.5">
                                  <input
                                    type={isNumeric ? 'number' : 'text'}
                                    step={isNumeric ? 'any' : undefined}
                                    value={r[k]}
                                    onChange={(e) =>
                                      handleRowFieldChange(gi, ri, k, e.target.value)
                                    }
                                    className={`w-full rounded-lg bg-slate-50 border border-slate-200 px-2 py-1 text-xs text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                                      isNumeric ? 'font-mono' : ''
                                    }`}
                                  />
                                </td>
                              );
                            })}
                            <td className="p-1.5 text-center">
                              <button
                                type="button"
                                onClick={() => handleDeleteRow(gi, ri)}
                                title="Delete row"
                                className="inline-flex items-center justify-center p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors cursor-pointer"
                              >
                                <X className="w-3.5 h-3.5" />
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
                    className="mt-3 inline-flex items-center gap-1 rounded-xl border border-slate-200 bg-slate-50 hover:bg-slate-100 text-slate-700 text-xs font-semibold px-3 py-1.5 transition-colors cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Add row
                  </button>
                </section>
              ))}
            </div>

            {/* Download Bar */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs flex flex-wrap items-center gap-2.5">
              {usedFiles.map((f) => (
                <button
                  key={f}
                  type="button"
                  onClick={() => handleDownloadSingle(f)}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold px-3.5 py-2.5 shadow-xs transition-colors cursor-pointer"
                >
                  <Download className="w-3.5 h-3.5" />
                  Download G-{f}.xlsx
                </button>
              ))}

              {usedFiles.length > 1 && (
                <button
                  type="button"
                  onClick={handleDownloadAllZip}
                  className="inline-flex items-center gap-1.5 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold px-4 py-2.5 shadow-xs transition-colors cursor-pointer"
                >
                  <Archive className="w-3.5 h-3.5" />
                  Download all (ZIP)
                </button>
              )}

              {statusMsg && (
                <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-emerald-700 ml-2">
                  <CheckCircle2 className="w-4 h-4" />
                  {statusMsg}
                </span>
              )}
            </div>

            {/* Stats & Rounding Note */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-4 sm:p-5 shadow-xs space-y-2 text-xs text-slate-600">
              <div className="font-mono text-slate-800">
                {FILES.map(
                  (f) =>
                    `${f}: ${groups
                      .filter((g) => g.file === f)
                      .reduce((acc, g) => acc + g.rows.length, 0)} rows`
                ).join(' · ')}{' '}
                · Skipped groups: {skippedCount}
              </div>
              <p className="text-slate-500">
                Quantities are rounded to whole numbers (for example 259.56 becomes 260). Items with no matching rule (for example Magnet, Rubber Patch) are set to Skip—select a target file from the dropdown if needed.
              </p>
            </div>
          </>
        )}
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/ensa-g-file-generator'],
};