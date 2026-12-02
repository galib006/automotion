import React, { useState, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  FileSpreadsheet,
  Upload,
  Plus,
  Trash2,
  Download,
  Percent,
  Files,
  AlertTriangle,
  CheckCircle2,
  ArrowLeft,
} from 'lucide-react';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

const H1 =
  'CompanyName,CustomerName,Production,BuyerName,BrandName,ProductCategoryName,ProductSubCategoryName,CustomerReferenceNo,SampleName,SampleNo,KeyEntry1,KeyEntry2,KeyEntry3,KeyEntry4,KeyEntry5,KeyEntry6,KeyEntry7,KeyEntry8,KeyEntry9,BreakDownQTY,Base,Price,Price'.split(
    ','
  );
const H2 =
  'CompanyName,CustomerName,BuyerName,BrandName,ProductCategoryName,ProductSubCategoryName,CustomerReferenceNo,SampleName,Length,Height,Width,MesurmentUnit,KeyEntryName1,KeyEntryName2,KeyEntryName3,KeyEntryName4,KeyEntryName5,KeyEntryName6,KeyEntryName7,KeyEntryName8,KeyEntryName9'.split(
    ','
  );

const groupKey = (g) => [g.ian, g.prod, g.price].join('|');
const nextSampleNo = (s) =>
  s.replace(/(\d+)$/, (m) => String(+m + 1).padStart(m.length, '0'));

function parseHandaPdf(txt, flat, name) {
  const orderNo = (flat.match(/Order\s*number\s*([A-Z0-9-]+)/i) || [])[1] || '';
  const priceM = flat.match(/PCS\s+(\d+(?:\.\d+)?)/i);
  const price = priceM ? priceM[1] : '';
  const itemM = flat.match(/\b1\s+([A-Z0-9 \-\[\]\/]+?)\s+PCS\b/i);
  const prod = itemM ? itemM[1].replace(/\s+/g, ' ').trim() : '';
  const szMatches = [...flat.matchAll(/\[([A-Z0-9]+)\]/g)]
    .map((m) => m[1])
    .filter((s) => !/^\d{3}$/.test(s));
  const sizes = szMatches.length ? szMatches : ['M', 'L', 'LL', '3L'];
  const rows = [];
  const colorBlockRe =
    /([A-Za-z][A-Za-z ]+?)\s*\([^0-9]*?(?:\)|(?=\d))\s*((?:\d+\s+){3,}\d+)/g;
  let m;
  while ((m = colorBlockRe.exec(flat)) !== null) {
    const color = m[1].replace(/^total\s+/i, '').trim();
    if (/^body\s*color$/i.test(color)) continue;
    const nums = m[2].trim().split(/\s+/).map(Number);
    if (nums.length >= sizes.length) {
      sizes.forEach((sz, idx) =>
        rows.push({ color, size: sz, barcode: '', qty: nums[idx] })
      );
    }
  }
  if (!rows.length) {
    throw new Error(`${name}: could not extract Handa color/size matrix`);
  }
  return { ian: orderNo, prod, price, punit: '/PC', rows };
}

function parseSumecPdf(txt, flat, name) {
  const normTxt = txt
    .replace(/\u0399/g, 'I')
    .replace(/\u0391/g, 'A')
    .replace(/\u039d/g, 'N');
  const normFlat = flat
    .replace(/\u0399/g, 'I')
    .replace(/\u0391/g, 'A')
    .replace(/\u039d/g, 'N');
  const ianM = normFlat.match(/IAN\s*(\d+)[_\s](\d+)/);
  const ian = ianM ? `${ianM[1]}_${ianM[2]}` : '';
  const itemLine = (normTxt.match(/Item:\s*([^\n\r]+)/) || [])[1] || '';
  const item = itemLine.split(/\s+(?:RE\s+)?Date:/i)[0].trim();
  const mm = [...normFlat.matchAll(/(\d+)\s*mm/g)]
    .map((m) => +m[1])
    .sort((a, b) => b - a);
  const prod = mm.length >= 2 ? `${item} (${mm[0]} × ${mm[1]}) mm` : item;
  const colors = [...normTxt.matchAll(/Color:\s*([^\n\r]+)/g)].map((m) =>
    m[1].trim()
  );
  const sizes = [
    ...normFlat.matchAll(
      /(\d{2,3}\/\d{2,3})\s+(\d+-\d+\s+years\/\s*Jahre\/\s*ans(?:\/\s*años)?)/gi
    ),
  ].map(
    (m) =>
      m[1] + ' ' + m[2].replace(/\s*\/\s*/g, '/').replace(/\s+/g, ' ')
  );
  const qtys = [...normFlat.matchAll(/(\d+)\s*pcs/gi)].map((m) => +m[1]);
  const bcs = [...normFlat.matchAll(/\b4(?: ?\d){12}\b/g)].map((m) =>
    m[0].replace(/\s/g, '')
  );

  if (!colors.length || sizes.length !== bcs.length || bcs.length !== qtys.length) {
    throw new Error(
      `${name}: found ${colors.length} colors, ${sizes.length} sizes, ${bcs.length} barcodes, ${qtys.length} qty`
    );
  }
  const per = Math.round(sizes.length / colors.length);
  return {
    ian,
    prod,
    punit: '/DZ',
    rows: sizes.map((s, i) => ({
      color: colors[Math.floor(i / per)],
      size: s,
      barcode: bcs[i],
      qty: qtys[i],
    })),
  };
}

export default function SumecGOffsetTool() {
  const [groups, setGroups] = useState([]);
  const [startNo, setStartNo] = useState('');
  const [defaultPrice, setDefaultPrice] = useState('');
  const [globalPct, setGlobalPct] = useState('');
  const [autoSample, setAutoSample] = useState(true);
  const [statusText, setStatusText] = useState('');
  const [exportMsg, setExportMsg] = useState('');

  // Compute effective groups with auto-renumbering applied when enabled
  const computedGroups = useMemo(() => {
    if (!autoSample || !startNo.trim()) return groups;
    const map = {};
    let cur = startNo.trim();
    let first = true;
    return groups.map((g) => {
      const k = groupKey(g);
      if (!(k in map)) {
        map[k] = first ? cur : (cur = nextSampleNo(cur));
        first = false;
      }
      return { ...g, sno: map[k] };
    });
  }, [groups, autoSample, startNo]);

  // Check duplicate Sample Nos assigned to different IAN + description + price
  const duplicateWarnings = useMemo(() => {
    const m = {};
    const bad = [];
    computedGroups.forEach((g) => {
      if (!g.sno) return;
      if (m[g.sno] && m[g.sno] !== groupKey(g)) bad.push(g.sno);
      m[g.sno] = m[g.sno] || groupKey(g);
    });
    return [...new Set(bad)];
  }, [computedGroups]);

  const getGroupPct = (g) =>
    g.pct !== '' && g.pct != null
      ? parseFloat(g.pct) || 0
      : parseFloat(globalPct) || 0;

  const handleAddEmptyGroup = () => {
    setGroups((prev) => [
      ...prev,
      {
        sno: '',
        ian: '',
        prod: '',
        price: defaultPrice,
        unit: 'PC',
        punit: '/DZ',
        pct: '',
        rows: [],
      },
    ]);
  };

  const handlePdfUpload = async (e) => {
    const files = Array.from(e.target.files || []);
    if (!files.length) return;

    const out = [];
    let nextGroups = [...groups];

    for (const f of files) {
      try {
        setStatusText(`Reading ${f.name}…`);
        const pdf = await pdfjsLib.getDocument({ data: await f.arrayBuffer() })
          .promise;
        let txt = '';
        for (let n = 1; n <= pdf.numPages; n++) {
          const page = await pdf.getPage(n);
          const c = await page.getTextContent();
          txt +=
            c.items.map((i) => i.str + (i.hasEOL ? '\n' : ' ')).join('') + '\n';
        }
        const flat = txt.replace(/\s+/g, ' ');
        const info = /Purchase\s*Contract|HANDA|Body\s*color/i.test(flat)
          ? parseHandaPdf(txt, flat, f.name)
          : parseSumecPdf(txt, flat, f.name);

        const usePrice =
          defaultPrice !== '' ? defaultPrice : info.price ?? '';
        const usePunit = info.punit || '/DZ';
        const existingIdx = nextGroups.findIndex(
          (x) =>
            x.ian === info.ian &&
            x.prod === info.prod &&
            String(x.price) === String(usePrice)
        );

        if (existingIdx >= 0) {
          nextGroups[existingIdx] = {
            ...nextGroups[existingIdx],
            rows: [...nextGroups[existingIdx].rows, ...info.rows],
          };
        } else {
          nextGroups.push({
            sno: '',
            ian: info.ian,
            prod: info.prod,
            price: usePrice,
            unit: 'PC',
            punit: usePunit,
            pct: '',
            rows: info.rows,
          });
        }
        out.push(`✓ ${f.name}`);
      } catch (err) {
        out.push(`⚠ ${err.message}`);
      }
    }

    setGroups(nextGroups);
    setStatusText(`${out.join(' | ')} — please verify.`);
    e.target.value = '';
  };

  const updateGroupField = (gi, key, val) => {
    setGroups((prev) =>
      prev.map((g, idx) => (idx === gi ? { ...g, [key]: val } : g))
    );
  };

  const removeGroup = (gi) => {
    setGroups((prev) => prev.filter((_, idx) => idx !== gi));
  };

  const addRow = (gi) => {
    setGroups((prev) =>
      prev.map((g, idx) =>
        idx === gi
          ? {
              ...g,
              rows: [...g.rows, { color: '', size: '', barcode: '', qty: 0 }],
            }
          : g
      )
    );
  };

  const updateRowField = (gi, ri, key, val) => {
    setGroups((prev) =>
      prev.map((g, idx) => {
        if (idx !== gi) return g;
        const rows = g.rows.map((r, rIdx) =>
          rIdx === ri ? { ...r, [key]: key === 'qty' ? +val : val } : r
        );
        return { ...g, rows };
      })
    );
  };

  const removeRow = (gi, ri) => {
    setGroups((prev) =>
      prev.map((g, idx) =>
        idx === gi
          ? { ...g, rows: g.rows.filter((_, rIdx) => rIdx !== ri) }
          : g
      )
    );
  };

  const buildWorkbook = (extra) => {
    const sheet1Rows = [H1, []];
    computedGroups.forEach((g) =>
      g.rows.forEach((r) => {
        const row = Array(23).fill('');
        row[9] = g.sno;
        row[11] = r.color;
        row[14] = g.ian;
        row[15] = r.size;
        row[17] = r.barcode;
        row[18] = g.prod;
        row[19] = extra ? Math.round((r.qty * getGroupPct(g)) / 100) : +r.qty;
        row[20] = g.unit;
        row[21] = isNaN(parseFloat(g.price)) ? '' : parseFloat(g.price);
        row[22] = g.punit;
        sheet1Rows.push(row);
      })
    );
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sheet1Rows), 'Sheet1');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([H2]), 'Sheet2');
    return wb;
  };

  const handleDownload = (extra) => {
    if (!computedGroups.some((g) => g.rows.length > 0)) {
      alert('No rows yet.');
      return;
    }
    const p = String(globalPct || '0').replace('.', '_');
    XLSX.writeFile(
      buildWorkbook(extra),
      extra ? `G-offset_${p}pct.xlsx` : 'G-offset.xlsx'
    );
    setExportMsg('Exported ✓');
    setTimeout(() => setExportMsg(''), 3000);
  };

  return (
    <div className="space-y-6">
      {/* Executive Header matching AutoWeb Pro */}
      <section className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
          <div className="space-y-2">
            <div className="flex items-center gap-2">
              <Link
                to="/buyer/sumec"
                className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-white/10 hover:bg-white/20 text-xs font-semibold text-indigo-200 transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                <span>Sumec Workspace</span>
              </Link>
              <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full bg-indigo-500/20 border border-indigo-400/30 text-xs font-semibold text-cyan-300">
                <FileSpreadsheet className="w-3.5 h-3.5" />
                <span>ERP Sheet1 + Sheet2</span>
              </span>
            </div>

            <h1 className="text-2xl sm:text-3xl font-bold tracking-tight">
              G-Offset Generator
            </h1>
            <p className="text-sm text-slate-300 max-w-2xl">
              Multiple PDFs / IANs / descriptions / prices → one group each, with its own Sample No. Extra-% file made from the same data.
            </p>
          </div>
        </div>
      </section>

      {/* Step 1: Source PDFs */}
      <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
        <h2 className="text-xs font-bold uppercase tracking-wider text-slate-500 flex items-center gap-2">
          <span className="w-5 h-5 rounded-full bg-indigo-50 text-indigo-600 inline-flex items-center justify-center text-[11px] font-bold">
            1
          </span>
          <span>Source PDFs (Select Several at Once)</span>
        </h2>

        <div className="flex flex-wrap items-center gap-3">
          <label className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-indigo-600 hover:bg-indigo-700 text-white text-xs font-semibold cursor-pointer shadow-sm transition-colors">
            <Upload className="w-4 h-4" />
            <span>Upload Sumec / Handa PDFs</span>
            <input
              type="file"
              accept=".pdf"
              multiple
              onChange={handlePdfUpload}
              className="hidden"
            />
          </label>

          <button
            type="button"
            onClick={handleAddEmptyGroup}
            className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl bg-white hover:bg-slate-50 text-slate-800 border border-slate-200 text-xs font-semibold transition-colors"
          >
            <Plus className="w-4 h-4 text-indigo-600" />
            <span>Empty Group</span>
          </button>

          {statusText && (
            <span className="text-xs font-medium text-slate-600">{statusText}</span>
          )}
        </div>
      </section>

      {/* Step 2: Global Settings */}
      <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
        <h2 className="text-xs font-bold uppercase tracking-wider text-slate-500 flex items-center gap-2">
          <span className="w-5 h-5 rounded-full bg-indigo-50 text-indigo-600 inline-flex items-center justify-center text-[11px] font-bold">
            2
          </span>
          <span>Global Settings</span>
        </h2>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1">
              First Sample No
            </label>
            <input
              value={startNo}
              onChange={(e) => setStartNo(e.target.value)}
              placeholder="e.g. OFF002994"
              className="w-full px-3.5 py-2 text-sm font-mono bg-slate-50 border border-slate-200 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 focus:border-indigo-500"
            />
          </div>

          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1">
              Default Price
            </label>
            <input
              value={defaultPrice}
              onChange={(e) => setDefaultPrice(e.target.value)}
              placeholder="e.g. 0.045"
              className="w-full px-3.5 py-2 text-sm font-mono bg-slate-50 border border-slate-200 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 focus:border-indigo-500"
            />
          </div>

          <div>
            <label className="block text-xs font-semibold text-slate-700 mb-1">
              Extra % (All Groups)
            </label>
            <input
              type="number"
              step="0.1"
              value={globalPct}
              onChange={(e) => setGlobalPct(e.target.value)}
              placeholder="e.g. 3"
              className="w-full px-3.5 py-2 text-sm font-mono bg-slate-50 border border-slate-200 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 focus:border-indigo-500"
            />
          </div>

          <div className="flex items-end">
            <label className="inline-flex items-center gap-2.5 px-3.5 py-2 rounded-xl bg-indigo-50/80 border border-indigo-100 cursor-pointer w-full">
              <input
                type="checkbox"
                checked={autoSample}
                onChange={(e) => setAutoSample(e.target.checked)}
                className="w-4 h-4 accent-indigo-600 rounded"
              />
              <span className="text-xs font-semibold text-indigo-950">
                Auto Sample No
              </span>
            </label>
          </div>
        </div>

        <p className="text-xs text-slate-500 bg-slate-50 border border-slate-200/70 rounded-xl px-3.5 py-2.5">
          <strong className="text-slate-700">Auto Rule:</strong> Each unique combination of{' '}
          <strong className="text-slate-800">IAN + description + price</strong> gets its own Sample No (
          <code className="font-mono text-indigo-600">OFF002994</code>,{' '}
          <code className="font-mono text-indigo-600">OFF002995</code> …). Same combination = same Sample No. Untick to type manually.
        </p>
      </section>

      {/* Groups List */}
      {computedGroups.length === 0 ? (
        <div className="bg-white rounded-2xl border border-dashed border-slate-300 p-12 text-center text-xs text-slate-500">
          No data yet. Upload one or more PDFs above, or click{' '}
          <strong className="text-slate-700">“Empty Group”</strong> to enter rows manually.
        </div>
      ) : (
        <div className="space-y-4">
          {computedGroups.map((g, gi) => {
            const totalPcs = g.rows.reduce((sum, r) => sum + (+r.qty || 0), 0);
            return (
              <div
                key={gi}
                className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4"
              >
                <div className="flex flex-wrap items-center justify-between gap-2 pb-3 border-b border-slate-100">
                  <div className="flex items-center gap-2.5">
                    <span className="px-2.5 py-1 rounded-lg bg-indigo-50 text-indigo-700 border border-indigo-200/80 font-mono text-xs font-bold">
                      {g.sno || '(no Sample No)'}
                    </span>
                    <span className="text-xs text-slate-500">
                      {g.rows.length} rows •{' '}
                      <strong className="text-slate-800">
                        {totalPcs.toLocaleString()} pcs
                      </strong>
                    </span>
                  </div>

                  <button
                    type="button"
                    onClick={() => removeGroup(gi)}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-rose-50 hover:bg-rose-100 text-rose-600 text-xs font-semibold transition-colors"
                  >
                    <Trash2 className="w-3.5 h-3.5" />
                    <span>Remove Group</span>
                  </button>
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Sample No
                    </label>
                    <input
                      value={g.sno}
                      readOnly={autoSample}
                      onChange={(e) => updateGroupField(gi, 'sno', e.target.value)}
                      className={`w-full px-3 py-1.5 text-xs font-mono border border-slate-200 rounded-xl ${
                        autoSample
                          ? 'bg-slate-100 text-slate-500'
                          : 'bg-slate-50 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30'
                      }`}
                    />
                  </div>

                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      IAN / Order No (KeyEntry3)
                    </label>
                    <input
                      value={g.ian}
                      onChange={(e) => updateGroupField(gi, 'ian', e.target.value)}
                      className="w-full px-3 py-1.5 text-xs font-mono bg-slate-50 border border-slate-200 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                    />
                  </div>

                  <div className="sm:col-span-2">
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Description (KeyEntry8)
                    </label>
                    <input
                      value={g.prod}
                      onChange={(e) => updateGroupField(gi, 'prod', e.target.value)}
                      className="w-full px-3 py-1.5 text-xs bg-slate-50 border border-slate-200 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                    />
                  </div>

                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Price
                    </label>
                    <input
                      value={g.price}
                      onChange={(e) => updateGroupField(gi, 'price', e.target.value)}
                      className="w-full px-3 py-1.5 text-xs font-mono bg-slate-50 border border-slate-200 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                    />
                  </div>

                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Price Unit
                    </label>
                    <input
                      value={g.punit}
                      onChange={(e) => updateGroupField(gi, 'punit', e.target.value)}
                      className="w-full px-3 py-1.5 text-xs font-mono bg-slate-50 border border-slate-200 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                    />
                  </div>

                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Base
                    </label>
                    <input
                      value={g.unit}
                      onChange={(e) => updateGroupField(gi, 'unit', e.target.value)}
                      className="w-full px-3 py-1.5 text-xs font-mono bg-slate-50 border border-slate-200 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                    />
                  </div>

                  <div>
                    <label className="block text-[11px] font-semibold text-slate-600 mb-1">
                      Own Extra % (Blank = Global)
                    </label>
                    <input
                      type="number"
                      step="0.1"
                      value={g.pct}
                      onChange={(e) => updateGroupField(gi, 'pct', e.target.value)}
                      className="w-full px-3 py-1.5 text-xs font-mono bg-slate-50 border border-slate-200 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                    />
                  </div>
                </div>

                {/* Data Table */}
                <div className="overflow-x-auto rounded-xl border border-slate-200">
                  <table className="w-full text-left border-collapse min-w-[680px]">
                    <thead>
                      <tr className="bg-slate-50/90 border-b border-slate-200 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                        <th className="py-2.5 px-3">Color</th>
                        <th className="py-2.5 px-3">Size</th>
                        <th className="py-2.5 px-3">Barcode</th>
                        <th className="py-2.5 px-3">Qty</th>
                        <th className="py-2.5 px-3">Extra Qty</th>
                        <th className="py-2.5 px-3 text-right">Action</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-xs">
                      {g.rows.map((r, ri) => (
                        <tr key={ri} className="hover:bg-slate-50/80">
                          <td className="p-1.5">
                            <input
                              value={r.color}
                              onChange={(e) =>
                                updateRowField(gi, ri, 'color', e.target.value)
                              }
                              className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-500"
                            />
                          </td>
                          <td className="p-1.5">
                            <input
                              value={r.size}
                              onChange={(e) =>
                                updateRowField(gi, ri, 'size', e.target.value)
                              }
                              className="w-full px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-500"
                            />
                          </td>
                          <td className="p-1.5">
                            <input
                              value={r.barcode}
                              onChange={(e) =>
                                updateRowField(gi, ri, 'barcode', e.target.value)
                              }
                              className="w-full px-2.5 py-1.5 font-mono bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-500"
                            />
                          </td>
                          <td className="p-1.5">
                            <input
                              type="number"
                              value={r.qty}
                              onChange={(e) =>
                                updateRowField(gi, ri, 'qty', e.target.value)
                              }
                              className="w-24 px-2.5 py-1.5 font-mono bg-white border border-slate-200 rounded-lg focus:outline-none focus:border-indigo-500"
                            />
                          </td>
                          <td className="px-3 py-1.5 font-mono font-semibold text-emerald-700">
                            {Math.round((r.qty * getGroupPct(g)) / 100)}
                          </td>
                          <td className="p-1.5 text-right">
                            <button
                              type="button"
                              onClick={() => removeRow(gi, ri)}
                              className="px-2 py-1 rounded-lg text-slate-400 hover:bg-rose-50 hover:text-rose-600 font-semibold"
                            >
                              ✕
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>

                <div>
                  <button
                    type="button"
                    onClick={() => addRow(gi)}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-xs font-semibold transition-colors"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>Add Row</span>
                  </button>
                </div>
              </div>
            );
          })}
        </div>
      )}

      {/* Duplicate Warning */}
      {duplicateWarnings.length > 0 && (
        <div className="flex items-center gap-2 px-4 py-3 rounded-2xl bg-rose-50 border border-rose-200 text-xs font-semibold text-rose-700">
          <AlertTriangle className="w-4 h-4 shrink-0" />
          <span>
            {duplicateWarnings.join(', ')}: same Sample No used for different IAN / description / price.
          </span>
        </div>
      )}

      {/* Export Bar */}
      <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs flex flex-wrap items-center justify-between gap-4">
        <div className="flex flex-wrap items-center gap-3">
          <button
            type="button"
            onClick={() => handleDownload(false)}
            className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-slate-900 hover:bg-indigo-600 text-white text-xs font-semibold shadow-sm transition-colors"
          >
            <Download className="w-4 h-4" />
            <span>Main File (.xlsx)</span>
          </button>

          <button
            type="button"
            onClick={() => handleDownload(true)}
            className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-xs font-semibold shadow-sm transition-colors"
          >
            <Percent className="w-4 h-4" />
            <span>Extra % File (.xlsx)</span>
          </button>

          <button
            type="button"
            onClick={() => {
              handleDownload(false);
              setTimeout(() => handleDownload(true), 400);
            }}
            className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200 text-xs font-semibold transition-colors"
          >
            <Files className="w-4 h-4" />
            <span>Download Both</span>
          </button>
        </div>

        {exportMsg && (
          <span className="inline-flex items-center gap-1.5 text-xs font-bold text-emerald-600">
            <CheckCircle2 className="w-4 h-4" />
            <span>{exportMsg}</span>
          </span>
        )}
      </section>
    </div>
  );
}
export const TOOL_META = {
  paths: ['/tools/sumec-g-offset', '/automations/g-offset'],
};