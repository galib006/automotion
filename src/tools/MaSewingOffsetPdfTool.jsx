import React, { useState, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ArrowLeft,
  Upload,
  FileText,
  Download,
  Plus,
  Trash2,
  CheckCircle2,
  AlertCircle,
} from 'lucide-react';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

const HEAD1 = [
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

const HEAD2 = [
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

function mkLines(items) {
  const it = items
    .filter((i) => i.str && i.str.trim())
    .map((i) => ({
      s: i.str.trim(),
      x: i.transform[4],
      y: i.transform[5],
      w: i.width,
    }));
  it.sort((a, b) => b.y - a.y || a.x - b.x);
  const L = [];
  for (const i of it) {
    let l = L.find((line) => Math.abs(line.y - i.y) <= 2);
    if (!l) {
      l = { y: i.y, it: [] };
      L.push(l);
    }
    l.it.push(i);
  }
  L.sort((a, b) => b.y - a.y);
  L.forEach((l) => {
    l.it.sort((a, b) => a.x - b.x);
    let t = '';
    let e = null;
    for (const i of l.it) {
      if (e !== null && i.x - e > 1.2) t += ' ';
      t += i.s;
      e = i.x + i.w;
    }
    l.t = t;
  });
  return L;
}

const fix = (s) => s.replace(/\u0000/g, '-').trim();
const na = (s) => (/^n\/a$/i.test(s) ? 'N/A' : s);
const num = (s) => +String(s).replace(/,/g, '');

function parseOffset(pages) {
  const rows = [];
  let cur = null;
  let win = null;
  let sizes = ['M', 'L', 'XL'];
  let job = '';
  const stated = {};

  for (const items of pages) {
    for (const l of mkLines(items)) {
      const t = l.t;
      let m;
      if ((m = t.match(/JOB NO[\u0000:]\s*([A-Za-z0-9\u0000-]+)/))) {
        job = job || fix(m[1]);
      }
      if ((m = t.match(/QTY[\u0000:]\s*([\d,]+)\s*PCS/))) {
        stated.qty = num(m[1]);
      }
      if (
        /^(.*\s)?TOTAL[\u0000:]\s*\$[\d,.]+$/.test(t) &&
        (m = t.match(/\$([\d,.]+)$/))
      ) {
        stated.amt = num(m[1]);
      }
      if ((m = t.match(/INHOUSE\s+(.+?)\s+BOOKING QTY/))) {
        sizes = m[1].split(/\s+/);
      }
      if (
        (m = t.match(
          /STYLE NO[\u0000:]\s*(\S+).*?ORDER[\u0000:]\s*(\S+)\s*\|\s*JO CODE[\u0000:]\s*(\S+)\s*\|\s*PO NO[\u0000:]\s*(\S+)\s*\|\s*COLOR[\u0000:]\s*(.+)$/
        ))
      ) {
        cur = {
          style: m[1],
          order: m[2],
          jo: m[3],
          po: m[4],
          color: fix(m[5]),
        };
        continue;
      }
      if (/Allowance/.test(t)) {
        const mm = t.match(
          /^(\S+)\s+(.+?)\s+(\d+)\s+(\S+)\s+\d{1,2}[\u0000-][A-Za-z]{3}[\u0000-]\d{2}/
        );
        const pp = t.match(/\$([\d,.]+)/);
        if (mm && pp) {
          win = { item: mm[2], model: mm[3], price: num(pp[1]) };
        }
        continue;
      }
      if ((m = t.match(/^BOOKING QTY\s+(.+)$/)) && cur && win) {
        m[1]
          .split(/\s+/)
          .slice(0, sizes.length)
          .forEach((v, i) => {
            if (/^[\d,]+$/.test(v) && num(v) > 0) {
              rows.push({
                sample: '',
                style: cur.style,
                color: cur.color,
                po: cur.po,
                order: cur.order,
                jo: cur.jo,
                size: sizes[i],
                model: win.model,
                item: win.item,
                qty: num(v),
                base: 'PC',
                price: win.price,
                unit: '/DZ',
              });
            }
          });
        win = null;
      }
    }
  }
  return { type: 'offset', job, rows, stated };
}

function colsFrom(items, hy) {
  const H = items
    .filter(
      (i) =>
        i.str.trim() && i.transform[5] <= hy + 8 && i.transform[5] >= hy - 12
    )
    .map((i) => ({ s: i.str.trim(), x: i.transform[4], w: i.width }))
    .sort((a, b) => a.x - b.x);

  const labs = [
    ['jo', 'JO'],
    ['style', 'STYLE'],
    ['color', 'BODY'],
    ['part', 'PARTICULERS'],
    ['brand', 'BRAND'],
    ['cone', 'CONE'],
    ['inhouse', 'INHOUSE'],
    ['gmts', 'GMTS'],
    ['allow', 'ALLOWANCE'],
    ['book', 'BOOKING'],
    ['price', 'PRICE'],
    ['total', 'TOTAL'],
    ['remarks', 'REMARKS'],
    ['status', 'STATUS'],
  ];
  const st = [];
  let prev = -1;
  for (const [n, w] of labs) {
    const f = H.find((h) => h.s === w && h.x > prev);
    if (!f) return null;
    st.push({ n, x: f.x });
    prev = f.x;
  }
  return st.map((c, k) => {
    const lo = c.x - 2;
    const hi = k + 1 < st.length ? st[k + 1].x - 2 : 1e9;
    const g = H.filter((h) => h.x >= lo && h.x < hi);
    return {
      n: c.n,
      c:
        (Math.min(...g.map((h) => h.x)) +
          Math.max(...g.map((h) => h.x + h.w))) /
        2,
    };
  });
}

function parseSewing(pages) {
  const rows = [];
  let grp = { style: '', jo: 'N/A', po: 'N/A', order: 'N/A' };
  let cols = null;
  let job = '';
  const stated = {};
  const all = [];
  const gre =
    /STYLE & GROUP[\u0000:]\s*(.+?)\s*\|\s*JO[\u0000:]\s*(\S+)\s*\|\s*PO[\u0000:]\s*(\S+).*?ORDER NO[\u0000:]\s*(\S+)/;

  for (const items of pages) {
    const L = mkLines(items);
    L.forEach((l) => all.push(l.t));
    const hl = L.find((l) => /JO CODE/.test(l.t) && /STATUS/.test(l.t));
    if (hl) {
      const c = colsFrom(items, hl.y);
      if (c) cols = c;
    }
    for (const l of L) {
      let m;
      if ((m = l.t.match(/JOB NO[\u0000:]\s*([A-Za-z0-9\u0000-]+)/))) {
        job = job || fix(m[1]);
      }
    }
    if (!cols || !hl) continue;

    const G = L.filter((l) => gre.test(l.t));
    const D = items
      .filter((i) => i.str.trim() && i.transform[5] < hl.y - 12)
      .map((i) => ({
        s: i.str.trim(),
        x: i.transform[4],
        y: i.transform[5],
        w: i.width,
      }));

    const colOf = (i) => {
      const cx = i.x + i.w / 2;
      let b = 0;
      cols.forEach((c, k) => {
        if (Math.abs(c.c - cx) < Math.abs(cols[b].c - cx)) b = k;
      });
      return cols[b].n;
    };

    const A = D.filter(
      (i) => colOf(i) === 'status' && /^[A-Z]{4,}$/.test(i.s)
    ).sort((a, b) => b.y - a.y);

    A.forEach((a, k) => {
      let hh = 16;
      if (A[k + 1]) hh = Math.min(hh, (a.y - A[k + 1].y) / 2);
      if (A[k - 1]) hh = Math.min(hh, (A[k - 1].y - a.y) / 2);
      const gl = G.filter((g) => g.y > a.y).pop();
      const gm = gl && gl.t.match(gre);
      const gg = gm
        ? { style: gm[1], jo: gm[2], po: gm[3], order: gm[4] }
        : grp;
      const B = D.filter(
        (i) =>
          Math.abs(i.y - a.y) <= hh &&
          !gre.test(L.find((l) => Math.abs(l.y - i.y) <= 2)?.t || '')
      );
      const f = {};
      cols.forEach((c) => {
        const g = B.filter((i) => colOf(i) === c.n).sort((p, q) =>
          Math.abs(p.y - q.y) > 2 ? q.y - p.y : p.x - q.x
        );
        let t = '';
        let pe = null;
        let py = null;
        for (const i of g) {
          if (pe !== null && (Math.abs(i.y - py) > 2 || i.x - pe > 1.2)) {
            t += ' ';
          }
          t += i.s;
          pe = i.x + i.w;
          py = i.y;
        }
        f[c.n] = t;
      });
      const cone = num((f.cone.match(/[\d,.]+/) || [0])[0]);
      const cnt = (f.part.match(/\d+\/\d+/) || [''])[0];
      const q = f.book.match(/[\d,]+/);
      const pr = f.price.match(/[\d.]+/);
      if (!q || !pr) return;

      rows.push({
        sample: '',
        style: f.style || gg.style,
        color: fix(f.color),
        po: na(gg.po),
        order: na(gg.order),
        jo: na(gg.jo),
        size: '',
        model: '',
        item: `Sewing Thread ${cnt} ${Math.round(cone)} MTR`,
        qty: q ? num(q[0]) : '',
        base: 'cone',
        price: pr ? +pr[0] : '',
        unit: '/cone',
      });
    });

    const last = G[G.length - 1];
    if (last) {
      const m = last.t.match(gre);
      grp = { style: m[1], jo: m[2], po: m[3], order: m[4] };
    }
  }

  const txt = all.join(' ');
  let m;
  const pc = [...txt.matchAll(/([\d,]+)\s*Pcs/gi)];
  if (pc.length > 1) stated.qty = num(pc[pc.length - 1][1]);
  if ((m = txt.match(/Grand\s*Total[\s\S]*?\$([\d,.]+)/i))) {
    stated.amt = num(m[1]);
  }
  return { type: 'sewing', job, rows, stated };
}

function detect(pages) {
  const t = pages
    .map((p) =>
      mkLines(p)
        .map((l) => l.t)
        .join(' ')
    )
    .join(' ')
    .toUpperCase();
  if (t.includes('THREAD BOOKING STATEMENT')) return 'sewing';
  if (t.includes('MAIN SIZE LABEL')) return 'offset';
  return null;
}

function parseBooking(pages) {
  const d = detect(pages);
  if (d === 'sewing') return parseSewing(pages);
  if (d === 'offset') return parseOffset(pages);
  return null;
}

const nn = (v) => (v === '' || v == null ? null : Number.isNaN(+v) ? v : +v);

const TABLE_COLS = [
  { key: 'sample', label: 'SampleNo', numeric: false, wide: false },
  { key: 'style', label: 'KeyEntry1 Style', numeric: false, wide: false },
  { key: 'color', label: 'KeyEntry2 Color', numeric: false, wide: false },
  { key: 'po', label: 'KeyEntry3 PO', numeric: false, wide: false },
  { key: 'order', label: 'KeyEntry4 Order No', numeric: false, wide: false },
  { key: 'jo', label: 'KeyEntry5 JO', numeric: false, wide: false },
  { key: 'size', label: 'KeyEntry6 Size', numeric: false, wide: false },
  { key: 'model', label: 'KeyEntry7 Model', numeric: true, wide: false },
  { key: 'item', label: 'KeyEntry9 Item', numeric: false, wide: true },
  { key: 'qty', label: 'BreakDownQTY', numeric: true, wide: false },
  { key: 'base', label: 'Base', numeric: false, wide: false },
  { key: 'price', label: 'Price', numeric: true, wide: false },
  { key: 'unit', label: 'Unit', numeric: false, wide: false },
];

export default function MaSewingOffsetPdfTool() {
  const [sampleNo, setSampleNo] = useState('OFF003016');
  const [priceOverride, setPriceOverride] = useState('');
  const [blankRow2, setBlankRow2] = useState(true);
  const [fileName, setFileName] = useState('G-offset.xlsx');
  const [uploadedName, setUploadedName] = useState('');
  const [dragActive, setDragActive] = useState(false);

  const [parsedMeta, setParsedMeta] = useState(null); // { type, job, stated }
  const [rows, setRows] = useState([]);
  const [statusMsg, setStatusMsg] = useState({ text: '', type: '' });
  const [exportMsg, setExportMsg] = useState({ text: '', type: '' });

  const fileInputRef = useRef(null);

  const summary = useMemo(() => {
    if (!parsedMeta) return null;
    const totalQty = rows.reduce((s, r) => s + (+r.qty || 0), 0);
    const totalAmt = rows.reduce(
      (s, r) =>
        s + ((+r.qty || 0) * (+r.price || 0)) / (/DZ/i.test(r.unit) ? 12 : 1),
      0
    );
    const st = parsedMeta.stated || {};
    const fmt = (n) =>
      n.toLocaleString('en-US', {
        minimumFractionDigits: 2,
        maximumFractionDigits: 2,
      });

    let chk = '';
    let isMismatch = false;
    if (st.amt != null || st.qty != null) {
      const okq = st.qty == null || st.qty === totalQty;
      const oka = st.amt == null || Math.abs(st.amt - totalAmt) < 0.01;
      if (okq && oka) {
        chk = ' · matches the statement total';
      } else {
        isMismatch = true;
        const unitLabel = parsedMeta.type === 'offset' ? 'pcs' : 'cones';
        const parts = [];
        if (st.qty != null) {
          parts.push(`${st.qty.toLocaleString('en-US')} ${unitLabel}`);
        }
        if (st.amt != null) {
          parts.push(`$${fmt(st.amt)}`);
        }
        chk = ` · differs from the statement total (${parts.join(', ')})`;
      }
    }

    const typeLabel =
      parsedMeta.type === 'offset' ? 'Offset label' : 'Sewing thread';
    const qtyUnit = parsedMeta.type === 'offset' ? 'pcs' : 'cones';

    return {
      text: `${typeLabel}${parsedMeta.job ? ` · ${parsedMeta.job}` : ''} · ${
        rows.length
      } rows · ${totalQty.toLocaleString('en-US')} ${qtyUnit} · $${fmt(
        totalAmt
      )}${chk}`,
      isMismatch,
    };
  }, [parsedMeta, rows]);

  const handleSampleChange = (val) => {
    setSampleNo(val);
    setRows((prev) => prev.map((r) => ({ ...r, sample: val })));
  };

  const handlePriceOverrideChange = (val) => {
    setPriceOverride(val);
    if (val !== '') {
      setRows((prev) => prev.map((r) => ({ ...r, price: val })));
    }
  };

  const handleRowChange = (index, key, val) => {
    setRows((prev) =>
      prev.map((r, i) => (i === index ? { ...r, [key]: val } : r))
    );
  };

  const handleDeleteRow = (index) => {
    setRows((prev) => prev.filter((_, i) => i !== index));
  };

  const handleAddRow = () => {
    setRows((prev) => {
      const last = prev[prev.length - 1] || {};
      return [
        ...prev,
        {
          sample: sampleNo,
          style: '',
          color: '',
          po: 'N/A',
          order: 'N/A',
          jo: 'N/A',
          size: '',
          model: '',
          item: last.item || '',
          qty: '',
          base: last.base || '',
          price: last.price || '',
          unit: last.unit || '',
        },
      ];
    });
  };

  const handlePdfUpload = async (file) => {
    if (!file) return;
    setUploadedName(file.name);
    setExportMsg({ text: '', type: '' });
    setStatusMsg({ text: `Reading ${file.name} …`, type: 'info' });

    try {
      const buffer = await file.arrayBuffer();
      const doc = await pdfjsLib.getDocument({ data: new Uint8Array(buffer) })
        .promise;
      const pages = [];
      for (let p = 1; p <= doc.numPages; p++) {
        const page = await doc.getPage(p);
        const content = await page.getTextContent();
        pages.push(content.items);
      }

      const result = parseBooking(pages);
      if (!result || !result.rows.length) {
        setStatusMsg({
          text: 'This PDF was not recognised as an offset label or sewing thread booking statement, or no rows were found.',
          type: 'error',
        });
        return;
      }

      const hydratedRows = result.rows.map((r) => ({
        ...r,
        sample: sampleNo,
        price: priceOverride !== '' ? priceOverride : r.price,
      }));

      setParsedMeta({
        type: result.type,
        job: result.job,
        stated: result.stated,
      });
      setRows(hydratedRows);
      setFileName(
        result.type === 'offset' ? 'G-offset.xlsx' : 'G-Sewing.xlsx'
      );
      setStatusMsg({ text: '', type: '' });
    } catch (err) {
      setStatusMsg({
        text: `Could not read the PDF: ${(err && err.message) || err}`,
        type: 'error',
      });
    }
  };

  const handleDownloadExcel = () => {
    if (!rows.length) {
      setExportMsg({ text: 'No rows to download.', type: 'error' });
      return;
    }

    let outName = fileName.trim() || 'output.xlsx';
    if (!/\.xlsx$/i.test(outName)) outName += '.xlsx';

    try {
      const aoa = [HEAD1];
      if (blankRow2) aoa.push([]);

      rows.forEach((r) => {
        const a = new Array(23).fill(null);
        a[9] = r.sample;
        a[10] = r.style;
        a[11] = r.color;
        a[12] = r.po;
        a[13] = r.order;
        a[14] = r.jo;
        a[15] = r.size || null;
        a[16] = nn(r.model);
        a[18] = r.item;
        a[19] = nn(r.qty);
        a[20] = r.base;
        a[21] = nn(r.price);
        a[22] = r.unit;
        aoa.push(a);
      });

      const s1 = XLSX.utils.aoa_to_sheet(aoa);
      aoa.forEach((_, i) =>
        [12, 13, 14].forEach((c) => {
          const cell = s1[XLSX.utils.encode_cell({ r: i, c })];
          if (cell) {
            cell.t = 's';
            cell.v = String(cell.v);
            cell.z = '@';
          }
        })
      );
      s1['!cols'] = [
        31, 20, 38, 10, 14, 20, 23, 7, 5, 12, 26, 14, 12, 13, 13, 10, 6, 6, 31,
        9, 5, 10, 8,
      ].map((w) => ({ wch: w }));

      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, s1, 'Sheet1');
      XLSX.utils.book_append_sheet(
        wb,
        XLSX.utils.aoa_to_sheet([HEAD2]),
        'Sheet2'
      );

      const wbOut = XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
      const blob = new Blob([wbOut], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = outName;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1500);

      setExportMsg({ text: `Downloaded ${outName}`, type: 'ok' });
    } catch (err) {
      setExportMsg({
        text: `Download failed: ${(err && err.message) || err}`,
        type: 'error',
      });
    }
  };

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased">
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 py-6 sm:py-8 space-y-6">
        {/* Hero Header Card */}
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
                  <FileText className="w-6 h-6 text-indigo-300" />
                </div>
                <div>
                  <h1 className="text-2xl sm:text-3xl font-bold tracking-tight">
                    M&amp;A Booking Statement to Excel
                  </h1>
                  <p className="text-sm text-slate-300 mt-0.5">
                    Upload the booking statement PDF from the buyer. Offset
                    label and sewing thread statements are detected
                    automatically, and the Excel rows appear below.
                  </p>
                </div>
              </div>
            </div>

            {uploadedName && (
              <div className="inline-flex items-center gap-2 px-3.5 py-2 rounded-2xl bg-white/10 border border-white/15 text-xs font-mono text-indigo-100">
                <CheckCircle2 className="w-4 h-4 text-emerald-400 shrink-0" />
                <span className="truncate max-w-[240px]">{uploadedName}</span>
              </div>
            )}
          </div>
        </div>

        {/* PDF Upload & Global Controls Card */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
          <div className="grid grid-cols-1 md:grid-cols-12 gap-4 items-end">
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
                handlePdfUpload(e.dataTransfer.files?.[0]);
              }}
              className={`md:col-span-6 rounded-2xl border-2 border-dashed p-5 text-center cursor-pointer transition-all ${
                dragActive
                  ? 'border-indigo-500 bg-indigo-50/70'
                  : 'border-slate-300 hover:border-indigo-400 hover:bg-slate-50/80'
              }`}
            >
              <input
                ref={fileInputRef}
                type="file"
                accept="application/pdf,.pdf"
                className="hidden"
                onChange={(e) => handlePdfUpload(e.target.files?.[0])}
              />
              <div className="flex items-center justify-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center shrink-0">
                  <Upload className="w-5 h-5" />
                </div>
                <div className="text-left">
                  <p className="text-sm font-semibold text-slate-900">
                    Choose a booking statement PDF
                  </p>
                  <p className="text-xs text-slate-500 truncate max-w-[260px]">
                    {uploadedName || 'or drop it here'}
                  </p>
                </div>
              </div>
            </div>

            <div className="md:col-span-3">
              <label className="flex flex-col gap-1.5 text-xs font-medium text-slate-600">
                <span>Sample No (applies to all rows)</span>
                <input
                  type="text"
                  value={sampleNo}
                  onChange={(e) => handleSampleChange(e.target.value)}
                  className="px-3.5 py-2.5 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                />
              </label>
            </div>

            <div className="md:col-span-3">
              <label className="flex flex-col gap-1.5 text-xs font-medium text-slate-600">
                <span>Price override (optional)</span>
                <input
                  type="number"
                  step="any"
                  placeholder="from PDF"
                  value={priceOverride}
                  onChange={(e) => handlePriceOverrideChange(e.target.value)}
                  className="px-3.5 py-2.5 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                />
              </label>
            </div>
          </div>

          {statusMsg.text && (
            <div
              role="status"
              className={`flex items-center gap-2 text-xs font-medium px-3.5 py-2.5 rounded-xl ${
                statusMsg.type === 'error'
                  ? 'bg-rose-50 text-rose-700 border border-rose-200'
                  : 'bg-indigo-50 text-indigo-700 border border-indigo-200'
              }`}
            >
              <AlertCircle className="w-4 h-4 shrink-0" />
              <span>{statusMsg.text}</span>
            </div>
          )}
        </div>

        {/* Parsed Output Table & Export Controls */}
        {parsedMeta && (
          <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
            {summary && (
              <div
                className={`flex items-center gap-2 text-sm font-semibold px-4 py-3 rounded-xl border ${
                  summary.isMismatch
                    ? 'bg-rose-50/80 text-rose-700 border-rose-200'
                    : 'bg-emerald-50/80 text-emerald-700 border-emerald-200'
                }`}
              >
                {summary.isMismatch ? (
                  <AlertCircle className="w-4 h-4 shrink-0" />
                ) : (
                  <CheckCircle2 className="w-4 h-4 shrink-0" />
                )}
                <span>{summary.text}</span>
              </div>
            )}

            <div className="overflow-x-auto rounded-xl border border-slate-200/80">
              <table className="w-full border-collapse text-left">
                <thead>
                  <tr className="bg-slate-50/90 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                    {TABLE_COLS.map((col) => (
                      <th key={col.key} className="py-2.5 px-2.5 whitespace-nowrap">
                        {col.label}
                      </th>
                    ))}
                    <th className="py-2.5 px-2 w-10 text-center"></th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 text-sm">
                  {rows.map((row, idx) => (
                    <tr key={idx} className="hover:bg-slate-50/60">
                      {TABLE_COLS.map((col) => (
                        <td key={col.key} className="p-1">
                          <input
                            type="text"
                            value={row[col.key] ?? ''}
                            onChange={(e) =>
                              handleRowChange(idx, col.key, e.target.value)
                            }
                            className={`w-full px-2 py-1 text-xs rounded-lg bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-400 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                              col.numeric ? 'text-right font-mono min-w-[70px]' : 'min-w-[68px]'
                            } ${col.wide ? 'min-w-[200px]' : ''}`}
                          />
                        </td>
                      ))}
                      <td className="p-1 text-center">
                        <button
                          type="button"
                          onClick={() => handleDeleteRow(idx)}
                          aria-label="Remove row"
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

            {/* Bottom Action Bar */}
            <div className="flex flex-wrap items-center gap-3 pt-2">
              <button
                type="button"
                onClick={handleAddRow}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-sm font-medium bg-slate-900 hover:bg-indigo-600 text-white transition-colors cursor-pointer"
              >
                <Plus className="w-4 h-4" />
                Add row
              </button>

              <label className="inline-flex items-center gap-2 text-xs font-medium text-slate-600 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={blankRow2}
                  onChange={(e) => setBlankRow2(e.target.checked)}
                  className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                />
                <span>Leave row 2 blank, as in your sample</span>
              </label>

              <div className="flex-1" />

              <input
                type="text"
                aria-label="File name"
                value={fileName}
                onChange={(e) => setFileName(e.target.value)}
                className="w-48 px-3.5 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />

              <button
                type="button"
                onClick={handleDownloadExcel}
                className="inline-flex items-center gap-2 px-4 py-2 rounded-xl text-sm font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs transition-colors cursor-pointer"
              >
                <Download className="w-4 h-4" />
                Download Excel
              </button>
            </div>

            {exportMsg.text && (
              <div
                role="status"
                className={`text-xs font-semibold ${
                  exportMsg.type === 'error'
                    ? 'text-rose-600'
                    : 'text-emerald-600'
                }`}
              >
                {exportMsg.text}
              </div>
            )}
          </div>
        )}
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/ma-sewing-offset-pdf'],
};