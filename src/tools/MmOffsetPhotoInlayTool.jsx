import React, { useState, useRef, useEffect } from 'react';
import { Link } from 'react-router-dom';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Download,
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Sparkles,
  Trash2,
} from 'lucide-react';
import * as XLSX from 'xlsx';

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

const norm = (v) => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().toUpperCase();
const clean = (v) => String(v == null ? '' : v).replace(/[ \t]+$/gm, '');

function parseBookingSheet(aoa, fname) {
  let hr = -1;
  let pc = -1;
  const cols = {};

  for (let r = 0; r < aoa.length && hr < 0; r++) {
    const row = aoa[r];
    if (row.some((c) => norm(c) === 'BLOCK')) {
      hr = r;
      row.forEach((c, i) => {
        const t = norm(c);
        if (t === 'BLOCK') cols.block = i;
        else if (t === 'STYLE NO & COLOR') cols.color = i;
        else if (t === 'BRAND') cols.brand = i;
        else if (t === 'IAN NO') cols.ian = i;
        else if (t.startsWith('PHOTO BOARD QTY')) pc = i;
      });
    }
  }

  if (hr < 0 || pc < 0 || cols.color == null) {
    throw new Error(
      'Could not find the booking table (needs BLOCK, STYLE NO & COLOR and PHOTO BOARD QTY headers).'
    );
  }

  const sizes = [];
  const sr = aoa[hr + 1] || [];
  for (let c = pc; c < pc + 8; c++) {
    const t = String(sr[c] == null ? '' : sr[c]).trim();
    if (!t) {
      if (sizes.length) break;
      else continue;
    }
    if (/TOTAL/i.test(t)) break;
    sizes.push({ c, label: clean(sr[c]) });
  }

  if (!sizes.length) {
    throw new Error('Could not find the size columns under PHOTO BOARD QTY.');
  }

  const PR = /\(?\s*(?<![A-Za-z])(big|small)(?:[\s_\-.]*parts?)?(?![A-Za-z])\s*\)?/i;
  let sub = '';
  for (const row of aoa) {
    for (const c of row) {
      const m = String(c).match(
        /SUB\s*:\s*(.+?)(?:\s*\(\s*(?:BANDEROLE|WATERFALL)|\s+ORDER FOR|$)/i
      );
      if (m) {
        sub = m[1].replace(/\s+/g, ' ').trim();
        break;
      }
    }
    if (sub) break;
  }

  const fn = fname.replace(/\.[^.]+$/, '');
  const fm = fn.match(PR);
  const pm = fm || sub.match(PR);
  const autoPart = pm ? pm[1][0].toUpperCase() + pm[1].slice(1).toLowerCase() : '';
  const base = (sub ? sub.replace(PR, ' ') : fm ? fn.slice(0, fn.search(PR)) : fn)
    .replace(/_+/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  const items = [];
  let lb = '';
  let li = '';
  let lbr = '';
  let srcTotal = null;

  for (let r = hr + 2; r < aoa.length; r++) {
    const row = aoa[r];
    const color = String(row[cols.color] == null ? '' : row[cols.color]).trim();
    if (!color) {
      const t = row[pc + sizes.length];
      if (typeof t === 'number') srcTotal = Math.round(t);
      break;
    }
    if (String(row[cols.block]).trim()) lb = clean(row[cols.block]);
    if (cols.ian != null && String(row[cols.ian]).trim()) li = clean(row[cols.ian]);
    if (cols.brand != null && String(row[cols.brand]).trim()) lbr = clean(row[cols.brand]);

    for (const s of sizes) {
      const q = Math.round(Number(row[s.c]) || 0);
      if (q > 0) {
        items.push({
          ian: li,
          block: lb,
          color: clean(color),
          brand: lbr,
          size: s.label,
          qty: q,
        });
      }
    }
  }

  if (!items.length) {
    throw new Error('No quantities found under PHOTO BOARD QTY.');
  }

  return {
    base,
    autoPart,
    items,
    srcTotal,
    total: items.reduce((a, b) => a + b.qty, 0),
  };
}

export default function MmOffsetPhotoInlayTool() {
  const fileInputRef = useRef(null);
  const [dragOver, setDragOver] = useState(false);
  const [showConstants, setShowConstants] = useState(false);

  const [sampleNo, setSampleNo] = useState(() => {
    try {
      return localStorage.getItem('gx_sn') ?? 'OFF002919';
    } catch {
      return 'OFF002919';
    }
  });

  const [partMode, setPartMode] = useState('auto');

  const [baseUnit, setBaseUnit] = useState(() => {
    try {
      return localStorage.getItem('gx_base') ?? 'PC';
    } catch {
      return 'PC';
    }
  });

  const [priceVal, setPriceVal] = useState(() => {
    try {
      return localStorage.getItem('gx_price') ?? '0';
    } catch {
      return '0';
    }
  });

  const [priceUnit, setPriceUnit] = useState(() => {
    try {
      return localStorage.getItem('gx_unit') ?? '/DZ';
    } catch {
      return '/DZ';
    }
  });

  const [jobs, setJobs] = useState([]);

  useEffect(() => {
    try {
      localStorage.setItem('gx_sn', sampleNo);
    } catch {
      // ignore storage errors
    }
  }, [sampleNo]);

  useEffect(() => {
    try {
      localStorage.setItem('gx_base', baseUnit);
    } catch {
      // ignore
    }
  }, [baseUnit]);

  useEffect(() => {
    try {
      localStorage.setItem('gx_price', priceVal);
    } catch {
      // ignore
    }
  }, [priceVal]);

  useEffect(() => {
    try {
      localStorage.setItem('gx_unit', priceUnit);
    } catch {
      // ignore
    }
  }, [priceUnit]);

  const getDescOf = (job, mode = partMode) => {
    const p = mode === 'auto' ? job.autoPart : mode === 'none' ? '' : mode;
    return p ? `${job.base} (${p} Part)` : job.base;
  };

  const hasPart = (job, mode = partMode) => /\((Big|Small) Part\)$/.test(getDescOf(job, mode));

  const buildSheetRows = (job) => {
    const pr = Number(priceVal) || 0;
    const desc = getDescOf(job);
    const out = [H1, []];
    for (const item of job.items) {
      out.push([
        '',
        '',
        '',
        '',
        '',
        '',
        '',
        '',
        '',
        sampleNo,
        item.color,
        item.color,
        '',
        '',
        item.ian,
        item.size,
        item.brand,
        item.block,
        desc,
        item.qty,
        baseUnit,
        pr,
        priceUnit,
      ]);
    }
    return out;
  };

  const saveWorkbook = (job) => {
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(buildSheetRows(job)), 'Sheet1');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([H2]), 'Sheet2');
    const fileName = `G-offset - ${getDescOf(job)}.xlsx`.replace(/[\\/:*?"<>|]/g, '-');
    XLSX.writeFile(wb, fileName);
  };

  const handleFiles = async (fileList) => {
    const files = Array.from(fileList || []);
    if (!files.length) return;

    const newlyParsed = [];
    for (const f of files) {
      const job = {
        id: `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`,
        fname: f.name,
      };
      try {
        const buf = await f.arrayBuffer();
        const wb = XLSX.read(buf, { type: 'array' });
        const aoa = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {
          header: 1,
          defval: '',
          raw: true,
        });
        Object.assign(job, parseBookingSheet(aoa, f.name));
      } catch (e) {
        job.error = e.message || String(e);
      }
      newlyParsed.push(job);
    }

    setJobs((prev) => [...prev, ...newlyParsed]);

    for (const job of newlyParsed) {
      if (!job.error && hasPart(job)) {
        saveWorkbook(job);
      }
    }
  };

  const handleDownloadAll = () => {
    for (const job of jobs) {
      if (!job.error) {
        saveWorkbook(job);
      }
    }
  };

  const validJobsCount = jobs.filter((j) => !j.error).length;

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased">
      <div className="max-w-5xl mx-auto px-4 sm:px-6 lg:px-8 py-6 sm:py-8 space-y-6">
        {/* Hero Header */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/mm-offset"
                className="inline-flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wider text-indigo-300 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to M.M Offset Tools
              </Link>
              <h1 className="text-2xl sm:text-3xl font-extrabold tracking-tight">
                M.M Offset G-Offset Converter (Photo Inlay)
              </h1>
              <p className="text-sm sm:text-base text-slate-300 max-w-2xl">
                Drop Photo Inlay booking sheets (.xls / .xlsx). Each valid sheet with a detected part is converted and downloaded automatically.
              </p>
            </div>
            <div className="flex items-center gap-2 self-start sm:self-center bg-white/10 border border-white/15 backdrop-blur-xs px-3.5 py-2 rounded-2xl text-xs font-semibold text-indigo-100">
              <Sparkles className="w-4 h-4 text-emerald-400" />
              <span>Auto-Export Enabled</span>
            </div>
          </div>
        </div>

        {/* Upload Dropzone */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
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
            onDragEnter={(e) => {
              e.preventDefault();
              setDragOver(true);
            }}
            onDragOver={(e) => {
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
              handleFiles(e.dataTransfer.files);
            }}
            className={`border-2 border-dashed rounded-2xl p-8 text-center cursor-pointer transition-all ${
              dragOver
                ? 'border-indigo-600 bg-indigo-50/70 scale-[0.995]'
                : 'border-indigo-300/80 bg-slate-50/70 hover:border-indigo-500 hover:bg-indigo-50/40'
            }`}
          >
            <div className="mx-auto w-12 h-12 rounded-2xl bg-indigo-100 text-indigo-600 flex items-center justify-center mb-3">
              <Upload className="w-6 h-6" />
            </div>
            <p className="text-base font-bold text-slate-900">
              Drop booking files here, or click to choose
            </p>
            <p className="text-sm text-slate-500 mt-1">
              You can add several at once (big part, small part …)
            </p>
            <input
              ref={fileInputRef}
              type="file"
              accept=".xls,.xlsx"
              multiple
              className="hidden"
              onChange={(e) => {
                handleFiles(e.target.files);
                e.target.value = '';
              }}
            />
          </div>
        </div>

        {/* Configuration Card */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <label className="block text-xs font-semibold text-slate-600">
              SampleNo (not in the booking sheet; remembered after you set it once)
              <input
                type="text"
                value={sampleNo}
                onChange={(e) => setSampleNo(e.target.value)}
                className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3.5 py-2 text-sm font-mono font-bold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>

            <label className="block text-xs font-semibold text-slate-600">
              Part (Auto reads BIG PART / SMALL PART from file name; pick before dropping to override)
              <select
                value={partMode}
                onChange={(e) => setPartMode(e.target.value)}
                className="mt-1.5 w-full rounded-xl bg-slate-50 border border-slate-200 px-3.5 py-2 text-sm font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              >
                <option value="auto">Auto (from file name)</option>
                <option value="Big">Big Part</option>
                <option value="Small">Small Part</option>
                <option value="none">No part</option>
              </select>
            </label>
          </div>

          <div className="pt-1">
            <button
              type="button"
              onClick={() => setShowConstants((v) => !v)}
              className="inline-flex items-center gap-1.5 text-xs font-semibold text-slate-500 hover:text-indigo-600 transition-colors"
            >
              {showConstants ? (
                <ChevronUp className="w-3.5 h-3.5" />
              ) : (
                <ChevronDown className="w-3.5 h-3.5" />
              )}
              Other constants (rarely changed)
            </button>

            {showConstants && (
              <div className="mt-3 grid grid-cols-1 sm:grid-cols-3 gap-4 pt-3 border-t border-slate-100">
                <label className="block text-xs font-semibold text-slate-600">
                  Base
                  <input
                    type="text"
                    value={baseUnit}
                    onChange={(e) => setBaseUnit(e.target.value)}
                    className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm font-mono font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </label>

                <label className="block text-xs font-semibold text-slate-600">
                  Price
                  <input
                    type="text"
                    value={priceVal}
                    onChange={(e) => setPriceVal(e.target.value)}
                    className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm font-mono font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </label>

                <label className="block text-xs font-semibold text-slate-600">
                  Price unit
                  <input
                    type="text"
                    value={priceUnit}
                    onChange={(e) => setPriceUnit(e.target.value)}
                    className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm font-mono font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </label>
              </div>
            )}
          </div>
        </div>

        {/* Batch Action Bar */}
        {jobs.length > 0 && (
          <div className="flex flex-wrap items-center justify-between gap-3">
            <span className="text-xs font-semibold text-slate-500">
              Processed <strong className="font-mono text-slate-900">{jobs.length}</strong> file
              {jobs.length === 1 ? '' : 's'}
            </span>
            <div className="flex items-center gap-2.5">
              <button
                type="button"
                onClick={() => setJobs([])}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-white border border-slate-200 text-slate-600 hover:text-rose-600 hover:border-rose-200 transition-colors"
              >
                <Trash2 className="w-3.5 h-3.5" />
                Clear list
              </button>
              {validJobsCount > 1 && (
                <button
                  type="button"
                  onClick={handleDownloadAll}
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-bold bg-slate-900 hover:bg-indigo-600 text-white transition-colors"
                >
                  <Download className="w-3.5 h-3.5" />
                  Download all ({validJobsCount})
                </button>
              )}
            </div>
          </div>
        )}

        {/* Parsed Job Cards */}
        <div className="space-y-4">
          {jobs.map((job) => {
            if (job.error) {
              return (
                <div
                  key={job.id}
                  className="bg-white rounded-2xl border border-rose-200 p-5 shadow-xs flex items-start gap-3"
                >
                  <AlertTriangle className="w-5 h-5 text-rose-600 shrink-0 mt-0.5" />
                  <div>
                    <h3 className="text-sm font-bold text-slate-900">{job.fname}</h3>
                    <p className="text-xs font-medium text-rose-600 mt-1">{job.error}</p>
                  </div>
                </div>
              );
            }

            const partDetected = hasPart(job);
            const description = getDescOf(job);

            return (
              <div
                key={job.id}
                className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4"
              >
                <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                  <div className="space-y-1">
                    <div className="flex items-center gap-2">
                      <h3 className="text-base font-bold text-slate-900">{description}</h3>
                      <span className="text-[11px] font-mono text-slate-400">({job.fname})</span>
                    </div>

                    <div className="flex flex-wrap items-center gap-1.5 text-xs">
                      <span className="inline-flex items-center gap-1 font-medium text-slate-600">
                        <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600" />
                        <strong className="font-mono text-slate-900">{job.items.length}</strong> rows
                        · <strong className="font-mono text-slate-900">{job.total.toLocaleString()}</strong>{' '}
                        pcs
                      </span>
                      {job.srcTotal != null && (
                        <span className="text-slate-500">
                          · sheet total{' '}
                          <strong className="font-mono text-slate-700">
                            {job.srcTotal.toLocaleString()}
                          </strong>{' '}
                          (rounded per size, so small differences are normal)
                        </span>
                      )}
                    </div>

                    {!partDetected && (
                      <p className="text-xs font-semibold text-amber-700 bg-amber-50 border border-amber-200 rounded-lg px-2.5 py-1 inline-flex items-center gap-1.5 mt-1">
                        <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                        Part not detected: choose Big or Small Part above, then click Download
                      </p>
                    )}
                  </div>

                  <button
                    type="button"
                    onClick={() => saveWorkbook(job)}
                    className="self-start sm:self-center shrink-0 inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-bold bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs transition-colors"
                  >
                    <FileSpreadsheet className="w-4 h-4" />
                    Download .xlsx
                  </button>
                </div>

                {/* Preview Table */}
                <div className="overflow-x-auto max-h-72 overflow-y-auto rounded-xl border border-slate-200">
                  <table className="w-full border-collapse text-xs whitespace-nowrap">
                    <thead>
                      <tr className="bg-slate-50/95 border-b border-slate-200 text-slate-600">
                        <th className="sticky top-0 bg-slate-100/95 px-3 py-2 text-left font-bold">
                          Block
                        </th>
                        <th className="sticky top-0 bg-slate-100/95 px-3 py-2 text-left font-bold">
                          Color
                        </th>
                        <th className="sticky top-0 bg-slate-100/95 px-3 py-2 text-left font-bold">
                          Size
                        </th>
                        <th className="sticky top-0 bg-slate-100/95 px-3 py-2 text-right font-bold">
                          Qty
                        </th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {job.items.map((item, idx) => (
                        <tr key={idx} className="hover:bg-slate-50/80">
                          <td className="px-3 py-2 font-mono text-slate-700">
                            {item.block.replace(/\s+/g, ' ').trim()}
                          </td>
                          <td className="px-3 py-2 font-medium text-slate-900">{item.color}</td>
                          <td className="px-3 py-2 font-mono text-slate-700">
                            {item.size.replace(/\s+/g, ' ')}
                          </td>
                          <td className="px-3 py-2 text-right font-mono font-bold text-slate-900">
                            {item.qty.toLocaleString()}
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            );
          })}
        </div>
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/mm-offset-photo-inlay'],
};