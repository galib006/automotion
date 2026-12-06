import React, { useState, useMemo, useRef } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';
import {
  ArrowLeft,
  Calendar,
  Download,
  FileSpreadsheet,
  FileText,
  FileCode,
  RefreshCw,
  Search,
  SlidersHorizontal,
  Upload,
  CheckCircle2,
  AlertCircle,
  RotateCcw,
  Layers,
  Package,
} from 'lucide-react';

const CO = 'Texas Packages & Accessories Ltd.';
const BASE_TITLE = 'Order Summary Report';
const BASE_API_URL =
  'https://tpl-api.ebs365.info/api/OrderReport/BI_OrderRelatedInformationReport';

const REPS = [
  {
    k: 'marketing',
    f: 'MarketingName',
    t: 'Marketing-Wise Pending Summary',
    h: 'Marketing',
  },
  {
    k: 'section',
    f: 'ProductCategoryName',
    t: 'Section-Wise Pending Summary',
    h: 'Section',
  },
  {
    k: 'customer',
    f: 'CName',
    t: 'Customer-Wise Pending Summary',
    h: 'Customer',
  },
  {
    k: 'delivery',
    f: 'FName',
    t: 'Delivery Place-Wise Pending Summary',
    h: 'Delivery Place',
  },
];

const COLS = [
  'W. Count',
  'Order Qty',
  'Order Value ($)',
  'Delivered Qty',
  'Delivered Value ($)',
  'Pending Qty',
  'Pending Value ($)',
  'Pending %',
];

const HF = ['wc', 'oq', 'ov', 'dq', 'dv', 'pq', 'pv', 'pp'];

const MN = [
  'January',
  'February',
  'March',
  'April',
  'May',
  'June',
  'July',
  'August',
  'September',
  'October',
  'November',
  'December',
];

const SORT_FIELDS = {
  pv: 'Pending Value ($)',
  pq: 'Pending Qty',
  pp: 'Pending %',
  ov: 'Order Value ($)',
  oq: 'Order Qty',
  dv: 'Delivered Value ($)',
  dq: 'Delivered Qty',
  wc: 'W. Count',
};

const formatYYYYMMDD = (d) => {
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return `${yyyy}-${mm}-${dd}`;
};

const getDefaultDates = () => {
  const end = new Date();
  const start = new Date();
  start.setDate(end.getDate() - 15);
  return {
    startDate: formatYYYYMMDD(start),
    endDate: formatYYYYMMDD(end),
  };
};

const buildDefaultApiUrl = (startStr, endStr) => {
  const params = new URLSearchParams({
    CompanyID: '1',
    ProductCategoryID: '0',
    ProductSubCategoryID: '0',
    MarketingID: '0',
    CustomerID: '0',
    BuyerID: '0',
    JobCardID: '0',
    StartDate: `${startStr}T00:00:00.000Z`,
    EndDate: `${endStr}T00:00:00.000Z`,
    CommandID: '3',
    EmpID: '0',
  });
  return `${BASE_API_URL}?${params.toString()}`;
};

const money = (n) =>
  '$' +
  (+n || 0).toLocaleString('en-US', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });

const qty = (n) => Math.round(+n || 0).toLocaleString('en-US');

const num = (v) => {
  const n = parseFloat(v);
  return isNaN(n) ? 0 : n;
};

const mkey = (r) => (r.OrderReceiveDate || '').slice(0, 7);

const mlabel = (k) =>
  k
    ? new Date(+k.slice(0, 4), +k.slice(5, 7) - 1, 1).toLocaleString('en-US', {
        month: 'short',
        year: 'numeric',
      })
    : 'No date';

const pct = (g) => (g.ov > 0 ? (g.pv / g.ov) * 100 : 0);
const fp = (n) => n.toFixed(2) + '%';

const cells = (g) => [
  g.wc,
  qty(g.oq),
  money(g.ov),
  qty(g.dq),
  money(g.dv),
  qty(g.pq),
  money(g.pv),
  fp(pct(g)),
];

export default function OrderSummaryReportTool() {
  const defaultRange = useMemo(() => getDefaultDates(), []);

  // API & Date Picker State
  const [apiStartDate, setApiStartDate] = useState(defaultRange.startDate);
  const [apiEndDate, setApiEndDate] = useState(defaultRange.endDate);
  const [apiUrl, setApiUrl] = useState(() =>
    buildDefaultApiUrl(defaultRange.startDate, defaultRange.endDate)
  );
  const [method, setMethod] = useState('GET');
  const [tok, setTok] = useState('');
  const [hdr, setHdr] = useState('');
  const [postBody, setPostBody] = useState('');
  const [rawJson, setRawJson] = useState('');

  // Data & UI State
  const [data, setData] = useState([]);
  const [srcLabel, setSrcLabel] = useState('No data loaded');
  const [panelOpen, setPanelOpen] = useState(true);
  const [apiStatus, setApiStatus] = useState({ type: '', text: '' });
  const [loading, setLoading] = useState(false);
  const [toastMsg, setToastMsg] = useState('');

  // Report Navigation & Filtering State
  const [page, setPage] = useState('all'); // 'marketing' | 'section' | 'customer' | 'delivery' | 'all'
  const [monthMode, setMonthMode] = useState('all'); // 'all' | 'sel' | 'custom'
  const [selectedMonths, setSelectedMonths] = useState(() => new Set());
  const [fromDate, setFromDate] = useState('');
  const [toDate, setToDate] = useState('');
  const [searchQuery, setSearchQuery] = useState('');
  const [sortVal, setSortVal] = useState('pvd');
  const [topLimit, setTopLimit] = useState(0);
  const [hideZero, setHideZero] = useState(false);

  const fileInputRef = useRef(null);

  const showToast = (m) => {
    setToastMsg(m);
    setTimeout(() => {
      setToastMsg((prev) => (prev === m ? '' : prev));
    }, 2600);
  };

  // Date pickers synchronized with editable API URL (constrained: start <= end, end >= start)
  const handleApiStartChange = (e) => {
    const nextStart = e.target.value;
    if (!nextStart) return;
    const clampedEnd = apiEndDate && nextStart > apiEndDate ? nextStart : apiEndDate;
    setApiStartDate(nextStart);
    if (clampedEnd !== apiEndDate) setApiEndDate(clampedEnd);

    try {
      const parsed = new URL(apiUrl);
      parsed.searchParams.set('StartDate', `${nextStart}T00:00:00.000Z`);
      parsed.searchParams.set('EndDate', `${clampedEnd}T00:00:00.000Z`);
      setApiUrl(parsed.toString());
    } catch {
      setApiUrl(buildDefaultApiUrl(nextStart, clampedEnd));
    }
  };

  const handleApiEndChange = (e) => {
    const nextEnd = e.target.value;
    if (!nextEnd) return;
    const clampedStart =
      apiStartDate && nextEnd < apiStartDate ? nextEnd : apiStartDate;
    setApiEndDate(nextEnd);
    if (clampedStart !== apiStartDate) setApiStartDate(clampedStart);

    try {
      const parsed = new URL(apiUrl);
      parsed.searchParams.set('StartDate', `${clampedStart}T00:00:00.000Z`);
      parsed.searchParams.set('EndDate', `${nextEnd}T00:00:00.000Z`);
      setApiUrl(parsed.toString());
    } catch {
      setApiUrl(buildDefaultApiUrl(clampedStart, nextEnd));
    }
  };

  const handleApiUrlManualChange = (e) => {
    const val = e.target.value;
    setApiUrl(val);
    try {
      const parsed = new URL(val);
      const sParam = parsed.searchParams.get('StartDate');
      const eParam = parsed.searchParams.get('EndDate');
      if (sParam && sParam.length >= 10) {
        const sDay = sParam.slice(0, 10);
        if (!apiEndDate || sDay <= apiEndDate) setApiStartDate(sDay);
      }
      if (eParam && eParam.length >= 10) {
        const eDay = eParam.slice(0, 10);
        if (!apiStartDate || eDay >= apiStartDate) setApiEndDate(eDay);
      }
    } catch {
      // Allow free typing while URL is incomplete
    }
  };

  const resetApiDefault = () => {
    const fresh = getDefaultDates();
    setApiStartDate(fresh.startDate);
    setApiEndDate(fresh.endDate);
    setApiUrl(buildDefaultApiUrl(fresh.startDate, fresh.endDate));
    setApiStatus({ type: '', text: '' });
  };

  // Core JSON normalization loader (exact match to original HTML logic)
  const loadRecords = (rawArr, label) => {
    let arr = rawArr;
    for (let i = 0; i < 3 && typeof arr === 'string'; i++) {
      arr = JSON.parse(arr);
    }
    if (arr && arr.d !== undefined && !Array.isArray(arr)) {
      arr = arr.d;
    }
    if (typeof arr === 'string') {
      arr = JSON.parse(arr);
    }
    if (arr && !Array.isArray(arr)) {
      arr =
        arr.data ||
        arr.Data ||
        arr.result ||
        arr.items ||
        Object.values(arr).find(Array.isArray);
    }
    if (!Array.isArray(arr) || !arr.length || typeof arr[0] !== 'object') {
      throw new Error('Expected a non-empty JSON array of order objects');
    }

    setData(arr);
    setSrcLabel(`${label} · ${arr.length} rows`);
    setMonthMode('all');
    setSelectedMonths(new Set());
    setFromDate('');
    setToDate('');
    setPanelOpen(false);
    showToast(`Loaded ${arr.length} rows`);
    return arr.length;
  };

  const handleFromPaste = () => {
    try {
      loadRecords(JSON.parse(rawJson), 'Pasted JSON');
    } catch (e) {
      showToast('Invalid JSON: ' + e.message);
    }
  };

  const handleFromFile = (e) => {
    const f = e.target.files?.[0];
    if (!f) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        loadRecords(JSON.parse(reader.result), f.name);
      } catch (err) {
        showToast('Invalid file: ' + err.message);
      }
    };
    reader.readAsText(f);
  };

  const handleFromApi = async () => {
    try {
      const headers = { Accept: 'application/json' };
      if (hdr.trim()) {
        Object.assign(headers, JSON.parse(hdr));
      }
      if (tok.trim()) {
        headers.Authorization =
          'Bearer ' + tok.trim().replace(/^Bearer\s+/i, '');
      }
      const opts = { method, headers };
      if (method === 'POST') {
        headers['Content-Type'] = 'application/json';
        if (postBody.trim()) opts.body = postBody;
      }

      setLoading(true);
      setApiStatus({ type: 'wait', text: 'Fetching…' });

      const res = await fetch(apiUrl.trim(), opts);
      if (!res.ok) {
        throw new Error('server replied HTTP ' + res.status);
      }
      const tx = await res.text();
      const count = loadRecords(JSON.parse(tx), 'API');
      setApiStatus({
        type: 'ok',
        text: `Loaded ${count} rows from API`,
      });
    } catch (e) {
      const cors = /fetch|network|Failed/i.test(e.message);
      setApiStatus({
        type: 'err',
        text:
          'Could not load: ' +
          e.message +
          (cors
            ? ' — the browser blocked the request (CORS / https / network). Ask your API team to allow this origin, or open the API URL in a browser tab, copy the JSON, and use Paste/Upload instead.'
            : ''),
      });
    } finally {
      setLoading(false);
    }
  };

  const triggerDownload = (blob, filename) => {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = filename;
    a.click();
    setTimeout(() => URL.revokeObjectURL(a.href), 2000);
  };

  const handleSaveStandalone = () => {
    if (!data.length) return showToast('Load data first');
    const safeJson = JSON.stringify(data).replace(/</g, '\\u003c');
    const htmlSnapshot = `<!DOCTYPE html>
<html lang="en">
<head><meta charset="utf-8"><title>${CO} - ${BASE_TITLE}</title></head>
<body>
<pre id="embed" style="display:none">${safeJson}</pre>
<p>Exported ${data.length} records from AutoWeb Pro Order Summary Report.</p>
</body>
</html>`;
    triggerDownload(
      new Blob([htmlSnapshot], { type: 'text/html' }),
      'order-summary-report-standalone.html'
    );
    showToast('Standalone file saved');
  };

  // Month chip & date range filtering
  const handlePickMonth = (m) => {
    setFromDate('');
    setToDate('');
    if (m === 'all') {
      setSelectedMonths(new Set());
      setMonthMode('all');
    } else {
      setSelectedMonths((prev) => {
        const next = new Set(prev);
        if (next.has(m)) next.delete(m);
        else next.add(m);
        setMonthMode(next.size ? 'sel' : 'all');
        return next;
      });
    }
  };

  const handleFromDateChange = (val) => {
    setFromDate(val);
    if (toDate && val && val > toDate) setToDate(val);
    setMonthMode('custom');
  };

  const handleToDateChange = (val) => {
    setToDate(val);
    if (fromDate && val && val < fromDate) setFromDate(val);
    setMonthMode('custom');
  };

  const resetFilters = () => {
    setSearchQuery('');
    setHideZero(false);
    setTopLimit(0);
    setSortVal('pvd');
    setMonthMode('all');
    setSelectedMonths(new Set());
    setFromDate('');
    setToDate('');
  };

  // Filtered rows based on active month chips or custom From/To dates
  const filteredRows = useMemo(() => {
    return data.filter((r) => {
      const d = (r.OrderReceiveDate || '').slice(0, 10);
      if (monthMode === 'custom') {
        if (fromDate && d < fromDate) return false;
        if (toDate && d > toDate) return false;
        return true;
      }
      return !selectedMonths.size || selectedMonths.has(mkey(r));
    });
  }, [data, monthMode, fromDate, toDate, selectedMonths]);

  // Totals calculator
  const calcTotals = (rs) => {
    const w = new Set();
    const t = { wc: 0, oq: 0, ov: 0, dq: 0, dv: 0, pq: 0, pv: 0 };
    for (const r of rs) {
      w.add(r.WorkOrderNo);
      t.oq += num(r.BreakDownQTY);
      t.ov += num(r.TotalOrderValue);
      t.dq += num(r.ChallanQTY);
      t.dv += num(r.ChallanValue);
      t.pq += num(r.BalanceQTY);
      t.pv += num(r.BalanceValue);
    }
    t.wc = w.size;
    return t;
  };

  const allDataTotals = useMemo(() => calcTotals(data), [data]);
  const activeTotals = useMemo(() => calcTotals(filteredRows), [filteredRows]);

  const monthKeys = useMemo(
    () => [...new Set(data.map(mkey))].sort(),
    [data]
  );

  // Dynamic report title based on selected months
  const dynamicTitle = useMemo(() => {
    const ks = [...new Set(filteredRows.map(mkey).filter(Boolean))].sort();
    if (!ks.length) return BASE_TITLE;
    const ys = new Set(ks.map((k) => k.slice(0, 4)));
    const nm = (k) =>
      MN[+k.slice(5, 7) - 1] + (ys.size > 1 ? ' ' + k.slice(0, 4) : '');
    const idx = (k) => +k.slice(0, 4) * 12 + +k.slice(5, 7);
    const contig = ks.every((k, i) => !i || idx(k) - idx(ks[i - 1]) === 1);
    if (ks.length === 1) return `${BASE_TITLE} (${nm(ks[0])})`;
    if (contig || ks.length > 3) {
      return `${BASE_TITLE} (${nm(ks[0])} to ${nm(ks[ks.length - 1])})`;
    }
    return `${BASE_TITLE} (${ks.slice(0, -1).map(nm).join(', ')} & ${nm(
      ks[ks.length - 1]
    )})`;
  }, [filteredRows]);

  // Aggregation & sorting per report
  const buildReport = (rep, rs) => {
    const map = new Map();
    for (const r of rs) {
      const n = (r[rep.f] || '').toString().trim() || '(Unspecified)';
      let g = map.get(n);
      if (!g) {
        g = { name: n, wo: new Set(), oq: 0, ov: 0, dq: 0, dv: 0, pq: 0, pv: 0 };
        map.set(n, g);
      }
      g.wo.add(r.WorkOrderNo);
      g.oq += num(r.BreakDownQTY);
      g.ov += num(r.TotalOrderValue);
      g.dq += num(r.ChallanQTY);
      g.dv += num(r.ChallanValue);
      g.pq += num(r.BalanceQTY);
      g.pv += num(r.BalanceValue);
    }

    const q = searchQuery.trim().toLowerCase();
    const full = [...map.values()]
      .map((g) => ({ ...g, wc: g.wo.size }))
      .filter(
        (g) =>
          (!q || g.name.toLowerCase().includes(q)) &&
          (!hideZero || g.pv > 0.005)
      );

    const hi = [...full].sort((a, b) => b.pv - a.pv)[0];
    const nz = full.filter((g) => g.pv > 0);
    const lo = nz.length > 1 ? [...nz].sort((a, b) => a.pv - b.pv)[0] : null;

    const t = full.reduce(
      (s, g) => {
        s.oq += g.oq;
        s.ov += g.ov;
        s.dq += g.dq;
        s.dv += g.dv;
        s.pq += g.pq;
        s.pv += g.pv;
        return s;
      },
      { oq: 0, ov: 0, dq: 0, dv: 0, pq: 0, pv: 0 }
    );
    const w = new Set();
    full.forEach((g) => g.wo.forEach((x) => w.add(x)));
    t.wc = w.size;

    const f = sortVal.slice(0, -1);
    const d = sortVal.slice(-1);
    full.sort((a, b) => {
      if (f === 'name') {
        return d === 'a'
          ? a.name.localeCompare(b.name)
          : b.name.localeCompare(a.name);
      }
      const x = f === 'pp' ? pct(a) : a[f];
      const y = f === 'pp' ? pct(b) : b[f];
      return d === 'a' ? x - y : y - x;
    });

    return {
      list: topLimit ? full.slice(0, topLimit) : full,
      hi,
      lo,
      t,
      n: full.length,
    };
  };

  const handleHeaderSort = (f) => {
    const first = f === 'name' ? 'a' : 'd';
    const sec = first === 'a' ? 'd' : 'a';
    setSortVal((prev) => (prev === f + first ? f + sec : f + first));
  };

  // ---------- Exports (PDF, Excel, CSV) ----------
  const getTableBundle = (k) => {
    const rep = REPS.find((r) => r.k === k);
    const b = buildReport(rep, filteredRows);
    return {
      rep,
      b,
      head: [rep.h, ...COLS],
      body: b.list.map((g) => [g.name, ...cells(g)]),
      foot: ['Grand Total', ...cells(b.t)],
    };
  };

  const stamp = () => new Date().toISOString().slice(0, 10);

  const exportPdf = (keys, filename) => {
    if (!data.length) return showToast('Load data first');
    const doc = new jsPDF({
      orientation: 'landscape',
      unit: 'mm',
      format: 'a4',
    });

    keys.forEach((k, idx) => {
      const x = getTableBundle(k);
      if (idx > 0) doc.addPage();

      doc.setFillColor(20, 33, 61);
      doc.rect(0, 0, 297, 26, 'F');
      doc.setTextColor(255);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(19);
      doc.text(CO, 14, 11.5);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(12);
      doc.text(dynamicTitle, 14, 19.5);

      doc.setTextColor(20, 33, 61);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(15);
      doc.text(x.rep.t, 14, 36);

      const right = {};
      for (let i = 1; i < 9; i++) right[i] = { halign: 'right' };

      autoTable(doc, {
        startY: 41,
        margin: { left: 10, right: 10 },
        head: [x.head],
        body: x.body,
        foot: [x.foot],
        theme: 'grid',
        styles: {
          fontSize: 11,
          cellPadding: 2.6,
          textColor: [0, 0, 0],
          lineColor: [150, 150, 150],
          lineWidth: 0.15,
        },
        headStyles: {
          fillColor: [228, 233, 242],
          textColor: [0, 0, 0],
          fontStyle: 'bold',
          halign: 'right',
          fontSize: 10.5,
        },
        footStyles: {
          fillColor: [228, 233, 242],
          textColor: [0, 0, 0],
          fontStyle: 'bold',
        },
        columnStyles: right,
        showFoot: 'lastPage',
        didParseCell: (d) => {
          if (d.section === 'head' && d.column.index === 0) {
            d.cell.styles.halign = 'left';
          }
          if (d.section === 'foot' && d.column.index > 0) {
            d.cell.styles.halign = 'right';
          }
          if (d.section !== 'head' && d.column.index >= 7) {
            d.cell.styles.textColor = [192, 54, 44];
            d.cell.styles.fontStyle = 'bold';
          }
        },
        didDrawCell: (d) => {
          if (d.section !== 'body' || d.column.index !== 8) return;
          const g = x.b.list[d.row.index];
          if (!g) return;
          const p = Math.min(100, pct(g));
          const c =
            p >= 70 ? [192, 54, 44] : p >= 35 ? [200, 121, 26] : [15, 123, 95];
          const w = ((d.cell.width - 0.8) * p) / 100;
          if (w <= 0) return;
          doc.saveGraphicsState();
          doc.setGState(new doc.GState({ opacity: 0.3 }));
          doc.setFillColor(c[0], c[1], c[2]);
          doc.rect(d.cell.x + 0.4, d.cell.y + 0.4, w, d.cell.height - 0.8, 'F');
          doc.restoreGraphicsState();
        },
      });
    });

    const pageCount = doc.internal.getNumberOfPages();
    for (let i = 1; i <= pageCount; i++) {
      doc.setPage(i);
      doc.setFontSize(8);
      doc.setTextColor(120);
      doc.text(`${CO} · Page ${i} of ${pageCount}`, 14, 204);
    }
    doc.save(filename);
  };

  const buildSheet = (k) => {
    const x = getTableBundle(k);
    const aoa = [[CO], [dynamicTitle], [x.rep.t], [], x.head];
    const r0 = 5;
    const nr = (g) => [
      g.name,
      g.wc,
      Math.round(g.oq),
      +g.ov.toFixed(2),
      Math.round(g.dq),
      +g.dv.toFixed(2),
      Math.round(g.pq),
      +g.pv.toFixed(2),
      +(pct(g) / 100).toFixed(4),
    ];
    x.b.list.forEach((g) => aoa.push(nr(g)));
    aoa.push(nr({ ...x.b.t, name: 'Grand Total' }));

    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const fm = {
      1: '#,##0',
      2: '#,##0',
      3: '$#,##0.00',
      4: '#,##0',
      5: '$#,##0.00',
      6: '#,##0',
      7: '$#,##0.00',
      8: '0.00%',
    };
    for (let r = r0; r < aoa.length; r++) {
      for (const c in fm) {
        const addr = XLSX.utils.encode_cell({ r, c: +c });
        if (ws[addr]) ws[addr].z = fm[c];
      }
    }
    ws['!cols'] = [{ wch: 34 }, ...Array(8).fill({ wch: 18 })];
    ws['!merges'] = [0, 1, 2].map((r) => ({ s: { r, c: 0 }, e: { r, c: 8 } }));
    return ws;
  };

  const exportExcel = (keys, filename) => {
    if (!data.length) return showToast('Load data first');
    const wb = XLSX.utils.book_new();
    keys.forEach((k) => {
      const rep = REPS.find((r) => r.k === k);
      XLSX.utils.book_append_sheet(
        wb,
        buildSheet(k),
        rep.h.slice(0, 24) + ' Wise'
      );
    });
    XLSX.writeFile(wb, filename);
  };

  const exportCsv = (k) => {
    if (!data.length) return showToast('Load data first');
    const x = getTableBundle(k);
    const q = (v) => '"' + String(v).replace(/"/g, '""') + '"';
    const row = (g) => [
      g.name,
      g.wc,
      g.oq.toFixed(0),
      g.ov.toFixed(2),
      g.dq.toFixed(0),
      g.dv.toFixed(2),
      g.pq.toFixed(0),
      g.pv.toFixed(2),
      fp(pct(g)),
    ];
    const lines = [
      x.head,
      ...x.b.list.map(row),
      row({ ...x.b.t, name: 'Grand Total' }),
    ];
    triggerDownload(
      new Blob(['\ufeff' + lines.map((r) => r.map(q).join(',')).join('\r\n')], {
        type: 'text/csv',
      }),
      `${k}-pending-summary-${stamp()}.csv`
    );
  };

  const visibleReports =
    page === 'all' ? REPS : REPS.filter((r) => r.k === page);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased p-4 sm:p-6 lg:p-8">
      <div className="max-w-[1560px] mx-auto space-y-6">
        {/* Hero Header Card */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-col lg:flex-row lg:items-center lg:justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/support"
                className="inline-flex items-center gap-2 text-xs font-medium text-indigo-200 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-4 h-4" />
                Back to Support
              </Link>
              <div className="flex items-center gap-3">
                <span className="inline-flex items-center justify-center w-10 h-10 rounded-xl bg-indigo-500/20 border border-indigo-400/30 font-extrabold text-indigo-200">
                  TP
                </span>
                <div>
                  <h1 className="text-2xl sm:text-3xl font-bold tracking-tight">
                    {data.length > 0 ? dynamicTitle : BASE_TITLE}
                  </h1>
                  <p className="text-xs sm:text-sm text-indigo-200/80">
                    {CO} · <span className="font-mono">{srcLabel}</span>
                  </p>
                </div>
              </div>
            </div>

            {/* Top Action Toolbar */}
            <div className="flex flex-wrap items-center gap-2.5">
              <button
                type="button"
                onClick={() =>
                  exportExcel(
                    REPS.map((r) => r.k),
                    `order-summary-all-reports-${stamp()}.xlsx`
                  )
                }
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold bg-emerald-600 hover:bg-emerald-700 text-white transition-colors cursor-pointer"
              >
                <FileSpreadsheet className="w-4 h-4" />
                All 4 Reports · Excel
              </button>

              <button
                type="button"
                onClick={() =>
                  exportPdf(
                    REPS.map((r) => r.k),
                    `order-summary-all-reports-${stamp()}.pdf`
                  )
                }
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold bg-white/10 hover:bg-white/20 text-white border border-white/15 transition-colors cursor-pointer"
              >
                <FileText className="w-4 h-4" />
                All 4 Reports · PDF
              </button>

              <button
                type="button"
                onClick={() => setPanelOpen((v) => !v)}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold bg-indigo-600 hover:bg-indigo-700 text-white transition-colors cursor-pointer"
              >
                <SlidersHorizontal className="w-4 h-4" />
                {panelOpen ? 'Hide Data Source' : 'Data Source / API'}
              </button>

              <button
                type="button"
                onClick={handleSaveStandalone}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold bg-white/10 hover:bg-white/20 text-white border border-white/15 transition-colors cursor-pointer"
              >
                <FileCode className="w-4 h-4" />
                Save Standalone
              </button>
            </div>
          </div>

          {/* Report Tabs */}
          <div className="mt-6 pt-4 border-t border-white/10 flex flex-wrap gap-2">
            {REPS.map((r) => (
              <button
                key={r.k}
                type="button"
                onClick={() => setPage(r.k)}
                className={`px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold transition-all cursor-pointer ${
                  page === r.k
                    ? 'bg-indigo-600 text-white shadow-sm'
                    : 'bg-white/5 text-slate-300 hover:bg-white/10 hover:text-white'
                }`}
              >
                {r.t.replace(' Pending Summary', '')}
              </button>
            ))}
            <button
              type="button"
              onClick={() => setPage('all')}
              className={`inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-semibold transition-all cursor-pointer ${
                page === 'all'
                  ? 'bg-indigo-600 text-white shadow-sm'
                  : 'bg-white/5 text-slate-300 hover:bg-white/10 hover:text-white'
              }`}
            >
              <Layers className="w-3.5 h-3.5" />
              All Reports (Combined View)
            </button>
          </div>
        </div>

        {/* Data Source / API Configuration Panel */}
        {panelOpen && (
          <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
            <div className="grid grid-cols-1 lg:grid-cols-2 gap-6">
              {/* Left Column: REST API + Constrained Date Pickers */}
              <div className="space-y-3.5">
                <div className="flex items-center justify-between">
                  <h3 className="text-base font-bold text-slate-900">
                    Fetch from REST API
                  </h3>
                  <button
                    type="button"
                    onClick={resetApiDefault}
                    className="text-xs font-medium text-indigo-600 hover:text-indigo-700 inline-flex items-center gap-1 cursor-pointer"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    Reset Last 15 Days
                  </button>
                </div>

                {/* Constrained Start Date & End Date Pickers */}
                <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 p-3.5 rounded-xl bg-slate-50 border border-slate-200/80">
                  <div className="space-y-1">
                    <label
                      htmlFor="api-start-date"
                      className="flex items-center justify-between text-[11px] font-bold uppercase tracking-wider text-slate-600"
                    >
                      <span className="inline-flex items-center gap-1">
                        <Calendar className="w-3.5 h-3.5 text-indigo-600" />
                        Start Date (15d ago)
                      </span>
                      <span className="font-mono text-[10px] text-slate-400">
                        Max {apiEndDate}
                      </span>
                    </label>
                    <input
                      id="api-start-date"
                      type="date"
                      value={apiStartDate}
                      max={apiEndDate}
                      onChange={handleApiStartChange}
                      className="w-full px-3 py-2 rounded-xl bg-white border border-slate-200 font-mono text-xs sm:text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 cursor-pointer"
                    />
                  </div>

                  <div className="space-y-1">
                    <label
                      htmlFor="api-end-date"
                      className="flex items-center justify-between text-[11px] font-bold uppercase tracking-wider text-slate-600"
                    >
                      <span className="inline-flex items-center gap-1">
                        <Calendar className="w-3.5 h-3.5 text-indigo-600" />
                        End Date (Today)
                      </span>
                      <span className="font-mono text-[10px] text-slate-400">
                        Min {apiStartDate}
                      </span>
                    </label>
                    <input
                      id="api-end-date"
                      type="date"
                      value={apiEndDate}
                      min={apiStartDate}
                      onChange={handleApiEndChange}
                      className="w-full px-3 py-2 rounded-xl bg-white border border-slate-200 font-mono text-xs sm:text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30 cursor-pointer"
                    />
                  </div>
                </div>

                {/* Editable Default API URL */}
                <div className="space-y-1">
                  <label className="block text-[11px] font-bold uppercase tracking-wider text-slate-500">
                    API Endpoint URL (Editable)
                  </label>
                  <input
                    type="url"
                    value={apiUrl}
                    onChange={handleApiUrlManualChange}
                    placeholder="https://tpl-api.ebs365.info/api/OrderReport/..."
                    className="w-full px-3.5 py-2.5 rounded-xl bg-slate-50 border border-slate-200 font-mono text-xs text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-3 gap-2.5">
                  <select
                    value={method}
                    onChange={(e) => setMethod(e.target.value)}
                    className="px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 text-sm focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  >
                    <option value="GET">GET</option>
                    <option value="POST">POST</option>
                  </select>
                  <input
                    type="text"
                    value={tok}
                    onChange={(e) => setTok(e.target.value)}
                    placeholder="Bearer token (optional)"
                    className="sm:col-span-2 px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 text-sm focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </div>

                <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
                  <input
                    type="text"
                    value={hdr}
                    onChange={(e) => setHdr(e.target.value)}
                    placeholder="Extra headers JSON (optional)"
                    className="px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 font-mono text-xs focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                  <input
                    type="text"
                    value={postBody}
                    onChange={(e) => setPostBody(e.target.value)}
                    placeholder="POST body JSON (optional)"
                    className="px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 font-mono text-xs focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </div>

                <div className="flex flex-wrap items-center gap-3 pt-1">
                  <button
                    type="button"
                    onClick={handleFromApi}
                    disabled={loading}
                    className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-semibold bg-indigo-600 hover:bg-indigo-700 disabled:opacity-60 text-white transition-colors cursor-pointer"
                  >
                    <RefreshCw
                      className={`w-4 h-4 ${loading ? 'animate-spin' : ''}`}
                    />
                    {loading ? 'Fetching…' : 'Fetch & show data'}
                  </button>

                  <a
                    href={apiUrl}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="text-xs font-medium text-slate-600 hover:text-indigo-600 underline"
                  >
                    Open API URL in new tab
                  </a>
                </div>

                {apiStatus.text && (
                  <div
                    className={`flex items-start gap-2 p-3 rounded-xl text-xs sm:text-sm ${
                      apiStatus.type === 'ok'
                        ? 'bg-emerald-50 text-emerald-800 border border-emerald-200'
                        : apiStatus.type === 'err'
                        ? 'bg-amber-50 text-amber-900 border border-amber-200'
                        : 'bg-indigo-50 text-indigo-800 border border-indigo-200'
                    }`}
                  >
                    {apiStatus.type === 'ok' ? (
                      <CheckCircle2 className="w-4 h-4 shrink-0 mt-0.5 text-emerald-600" />
                    ) : (
                      <AlertCircle className="w-4 h-4 shrink-0 mt-0.5" />
                    )}
                    <span>{apiStatus.text}</span>
                  </div>
                )}
              </div>

              {/* Right Column: Paste JSON or Upload File */}
              <div className="space-y-3.5 flex flex-col">
                <h3 className="text-base font-bold text-slate-900">
                  Paste JSON or upload file
                </h3>
                <textarea
                  value={rawJson}
                  onChange={(e) => setRawJson(e.target.value)}
                  placeholder='[{"MarketingName":"…","WorkOrderNo":"SO-004499-2026",…}]'
                  className="flex-1 min-h-[180px] w-full p-3.5 rounded-xl bg-slate-50 border border-slate-200 font-mono text-xs text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                />
                <div className="flex flex-wrap items-center gap-3">
                  <button
                    type="button"
                    onClick={handleFromPaste}
                    className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition-colors cursor-pointer"
                  >
                    Load pasted JSON
                  </button>

                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".json,application/json"
                    onChange={handleFromFile}
                    className="hidden"
                  />
                  <button
                    type="button"
                    onClick={() => fileInputRef.current?.click()}
                    className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-semibold bg-slate-100 hover:bg-slate-200 text-slate-800 transition-colors cursor-pointer"
                  >
                    <Upload className="w-4 h-4" />
                    Upload .json file
                  </button>
                </div>
              </div>
            </div>
          </div>
        )}

        {/* Empty State */}
        {!data.length ? (
          <div className="bg-white rounded-2xl border-2 border-dashed border-slate-200 p-12 text-center space-y-3">
            <div className="w-14 h-14 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center mx-auto">
              <Package className="w-7 h-7" />
            </div>
            <h2 className="text-xl font-bold text-slate-900">
              No data loaded yet
            </h2>
            <p className="text-sm text-slate-500 max-w-lg mx-auto">
              Verify or edit the API URL above (defaulting to the last 15 days)
              and press <b>Fetch &amp; show data</b>, or paste / upload your
              order JSON. All four reports and the month filters will appear
              here.
            </p>
          </div>
        ) : (
          <>
            {/* Period Month Chips */}
            <div className="space-y-2">
              <div className="text-xs font-bold uppercase tracking-wider text-slate-500">
                PERIOD · tap one or more months to combine them (title updates
                automatically)
              </div>
              <div className="flex gap-2.5 overflow-x-auto pb-2">
                <button
                  type="button"
                  onClick={() => handlePickMonth('all')}
                  className={`flex-none min-w-[144px] text-left rounded-2xl border p-3.5 transition-all cursor-pointer ${
                    monthMode === 'all'
                      ? 'bg-indigo-50/80 border-indigo-500 ring-1 ring-indigo-500'
                      : 'bg-white border-slate-200 hover:border-slate-300'
                  }`}
                >
                  <div className="font-bold text-sm text-slate-900">
                    All months
                  </div>
                  <div className="text-xs text-slate-500 font-mono">
                    {allDataTotals.wc} W/O
                  </div>
                  <div className="text-xs font-bold text-rose-600 font-mono mt-0.5">
                    {money(allDataTotals.pv)} pending
                  </div>
                </button>

                {monthKeys.map((k) => {
                  const t = calcTotals(data.filter((r) => mkey(r) === k));
                  const isOn =
                    selectedMonths.has(k) && monthMode !== 'custom';
                  return (
                    <button
                      key={k}
                      type="button"
                      onClick={() => handlePickMonth(k)}
                      className={`flex-none min-w-[144px] text-left rounded-2xl border p-3.5 transition-all cursor-pointer ${
                        isOn
                          ? 'bg-indigo-50/80 border-indigo-500 ring-1 ring-indigo-500'
                          : 'bg-white border-slate-200 hover:border-slate-300'
                      }`}
                    >
                      <div className="font-bold text-sm text-slate-900">
                        {mlabel(k)}
                      </div>
                      <div className="text-xs text-slate-500 font-mono">
                        {t.wc} W/O
                      </div>
                      <div className="text-xs font-bold text-rose-600 font-mono mt-0.5">
                        {money(t.pv)} pending
                      </div>
                    </button>
                  );
                })}
              </div>
            </div>

            {/* Filter & Sort Control Bar */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs flex flex-wrap items-center gap-3">
              <div className="relative flex-1 min-w-[220px]">
                <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
                <input
                  type="search"
                  value={searchQuery}
                  onChange={(e) => setSearchQuery(e.target.value)}
                  placeholder="Search in active report…"
                  className="w-full pl-9 pr-3.5 py-2 rounded-xl bg-slate-50 border border-slate-200 text-sm focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                />
              </div>

              <select
                value={sortVal}
                onChange={(e) => setSortVal(e.target.value)}
                title="Sort"
                className="px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 text-sm max-w-[260px] focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              >
                {Object.keys(SORT_FIELDS).map((f) => (
                  <optgroup key={f} label={SORT_FIELDS[f]}>
                    <option value={`${f}d`}>
                      ↓ Highest to Lowest · {SORT_FIELDS[f]}
                    </option>
                    <option value={`${f}a`}>
                      ↑ Lowest to Highest · {SORT_FIELDS[f]}
                    </option>
                  </optgroup>
                ))}
                <optgroup label="Name">
                  <option value="namea">A → Z (Alphabetical)</option>
                  <option value="named">Z → A</option>
                </optgroup>
              </select>

              <select
                value={topLimit}
                onChange={(e) => setTopLimit(+e.target.value)}
                title="Rows to show"
                className="px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 text-sm focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              >
                <option value={0}>Show all rows</option>
                <option value={5}>Top 5</option>
                <option value={10}>Top 10</option>
                <option value={20}>Top 20</option>
              </select>

              <label className="inline-flex items-center gap-2 px-3 py-2 rounded-xl bg-slate-50 border border-slate-200 text-sm cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={hideZero}
                  onChange={(e) => setHideZero(e.target.checked)}
                  className="rounded text-indigo-600 focus:ring-indigo-500"
                />
                Hide fully delivered
              </label>

              <button
                type="button"
                onClick={resetFilters}
                className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl bg-slate-100 hover:bg-slate-200 text-slate-700 text-sm font-medium transition-colors cursor-pointer"
              >
                <RotateCcw className="w-3.5 h-3.5" />
                Reset filters
              </button>

              <div className="flex flex-wrap items-center gap-2 text-xs font-medium text-slate-600">
                <label className="inline-flex items-center gap-1.5">
                  From
                  <input
                    type="date"
                    value={fromDate}
                    max={toDate || undefined}
                    onChange={(e) => handleFromDateChange(e.target.value)}
                    className="px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 font-mono text-xs text-slate-800"
                  />
                </label>
                <label className="inline-flex items-center gap-1.5">
                  To
                  <input
                    type="date"
                    value={toDate}
                    min={fromDate || undefined}
                    onChange={(e) => handleToDateChange(e.target.value)}
                    className="px-2.5 py-1.5 rounded-xl bg-slate-50 border border-slate-200 font-mono text-xs text-slate-800"
                  />
                </label>
              </div>
            </div>

            {/* 4 KPI Summary Cards */}
            <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-4 gap-4">
              <div className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs border-l-4 border-l-indigo-600">
                <div className="text-xs font-bold uppercase tracking-wider text-slate-500">
                  📋 Total W. Count
                </div>
                <div className="text-2xl sm:text-3xl font-extrabold text-slate-900 font-mono mt-1">
                  {activeTotals.wc}
                </div>
                <div className="text-xs text-slate-500 mt-1">
                  distinct work orders
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs border-l-4 border-l-indigo-600">
                <div className="text-xs font-bold uppercase tracking-wider text-slate-500">
                  🧾 Total Order Value
                </div>
                <div className="text-2xl sm:text-3xl font-extrabold text-slate-900 font-mono mt-1">
                  {money(activeTotals.ov)}
                </div>
                <div className="text-xs text-slate-500 font-mono mt-1">
                  {qty(activeTotals.oq)} pcs ordered
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs border-l-4 border-l-emerald-600">
                <div className="text-xs font-bold uppercase tracking-wider text-slate-500">
                  🚚 Total Delivered Value
                </div>
                <div className="text-2xl sm:text-3xl font-extrabold text-slate-900 font-mono mt-1">
                  {money(activeTotals.dv)}
                </div>
                <div className="text-xs text-slate-500 font-mono mt-1">
                  {qty(activeTotals.dq)} pcs delivered ·{' '}
                  {fp(
                    activeTotals.ov
                      ? (activeTotals.dv / activeTotals.ov) * 100
                      : 0
                  )}
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs border-l-4 border-l-rose-600">
                <div className="text-xs font-bold uppercase tracking-wider text-slate-500">
                  ⏳ Total Pending Value
                </div>
                <div className="text-2xl sm:text-3xl font-extrabold text-rose-600 font-mono mt-1">
                  {money(activeTotals.pv)}
                </div>
                <div className="text-xs text-slate-500 font-mono mt-1">
                  {qty(activeTotals.pq)} pcs pending ·{' '}
                  {fp(
                    activeTotals.ov
                      ? (activeTotals.pv / activeTotals.ov) * 100
                      : 0
                  )}
                </div>
              </div>
            </div>

            {/* Report Sections */}
            <div className="space-y-8">
              {visibleReports.map((rep) => {
                const b = buildReport(rep, filteredRows);
                const note =
                  b.list.length < b.n
                    ? `Showing top ${b.list.length} of ${b.n} · Grand Total covers all ${b.n}`
                    : `${b.n} rows`;

                return (
                  <section
                    key={rep.k}
                    className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4"
                  >
                    {/* Section Header + Export Buttons */}
                    <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                      <div>
                        <h2 className="text-lg sm:text-xl font-bold text-slate-900">
                          {rep.t}
                        </h2>
                        <p className="text-xs text-slate-500">{note}</p>
                      </div>

                      <div className="flex flex-wrap gap-2">
                        <button
                          type="button"
                          onClick={() =>
                            exportPdf(
                              [rep.k],
                              `${rep.k}-pending-summary-${stamp()}.pdf`
                            )
                          }
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition-colors cursor-pointer"
                        >
                          <Download className="w-3.5 h-3.5" />
                          PDF
                        </button>
                        <button
                          type="button"
                          onClick={() =>
                            exportExcel(
                              [rep.k],
                              `${rep.k}-pending-summary-${stamp()}.xlsx`
                            )
                          }
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white transition-colors cursor-pointer"
                        >
                          <Download className="w-3.5 h-3.5" />
                          Excel
                        </button>
                        <button
                          type="button"
                          onClick={() => exportCsv(rep.k)}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-slate-100 hover:bg-slate-200 text-slate-800 transition-colors cursor-pointer"
                        >
                          <Download className="w-3.5 h-3.5" />
                          CSV
                        </button>
                      </div>
                    </div>

                    {/* Highest / Lowest Pending Callout Banners */}
                    <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
                      <div className="rounded-xl bg-emerald-50 border border-emerald-200/80 px-4 py-3 text-emerald-900 text-xs sm:text-sm">
                        <span className="block text-[10px] font-extrabold uppercase tracking-widest text-emerald-700">
                          ▲ Highest pending
                        </span>
                        <span className="font-semibold">
                          {b.hi
                            ? `${b.hi.name} — ${money(b.hi.pv)} · ${qty(
                                b.hi.pq
                              )} pcs · ${fp(pct(b.hi))}`
                            : '—'}
                        </span>
                      </div>

                      <div className="rounded-xl bg-amber-50 border border-amber-200/80 px-4 py-3 text-amber-900 text-xs sm:text-sm">
                        <span className="block text-[10px] font-extrabold uppercase tracking-widest text-amber-700">
                          ▼ Lowest pending (non-zero)
                        </span>
                        <span className="font-semibold">
                          {b.lo
                            ? `${b.lo.name} — ${money(b.lo.pv)} · ${qty(
                                b.lo.pq
                              )} pcs · ${fp(pct(b.lo))}`
                            : '—'}
                        </span>
                      </div>
                    </div>

                    {/* Responsive Summary Table */}
                    <div className="overflow-x-auto max-h-[70vh] rounded-xl border border-slate-200">
                      {b.list.length ? (
                        <table className="min-w-[1040px] w-full border-collapse text-sm font-mono">
                          <thead className="sticky top-0 z-10 bg-slate-50/90 text-slate-800 border-b-2 border-slate-300">
                            <tr>
                              <th
                                onClick={() => handleHeaderSort('name')}
                                title="Click to sort"
                                className="px-4 py-3.5 text-left font-sans font-bold cursor-pointer hover:bg-indigo-50 select-none whitespace-nowrap"
                              >
                                {rep.h}
                                {sortVal === 'named'
                                  ? ' ▼'
                                  : sortVal === 'namea'
                                  ? ' ▲'
                                  : ''}
                              </th>
                              {COLS.map((c, idx) => {
                                const fKey = HF[idx];
                                const arrow =
                                  sortVal === `${fKey}d`
                                    ? ' ▼'
                                    : sortVal === `${fKey}a`
                                    ? ' ▲'
                                    : '';
                                return (
                                  <th
                                    key={c}
                                    onClick={() => handleHeaderSort(fKey)}
                                    title="Click to sort"
                                    className="px-4 py-3.5 text-right font-sans font-bold cursor-pointer hover:bg-indigo-50 select-none whitespace-nowrap"
                                  >
                                    {c}
                                    {arrow}
                                  </th>
                                );
                              })}
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-100 bg-white">
                            {b.list.map((g) => {
                              const rowCells = cells(g);
                              const p = pct(g);
                              const barColor =
                                p >= 70
                                  ? 'bg-rose-500'
                                  : p >= 35
                                  ? 'bg-amber-500'
                                  : 'bg-emerald-500';
                              return (
                                <tr
                                  key={g.name}
                                  className="hover:bg-indigo-50/50 transition-colors"
                                >
                                  <td className="px-4 py-3 text-left font-sans font-bold text-slate-900">
                                    {g.name}
                                  </td>
                                  {rowCells.map((val, idx) => {
                                    if (idx === 7) {
                                      return (
                                        <td key={idx} className="px-4 py-3">
                                          <div className="relative min-w-[120px] h-7 rounded-lg bg-slate-100 overflow-hidden flex items-center justify-end px-2.5">
                                            <div
                                              className={`absolute left-0 top-0 bottom-0 opacity-25 ${barColor}`}
                                              style={{
                                                width: `${Math.min(100, p)}%`,
                                              }}
                                            />
                                            <span className="relative font-extrabold text-rose-600 text-xs sm:text-sm">
                                              {val}
                                            </span>
                                          </div>
                                        </td>
                                      );
                                    }
                                    return (
                                      <td
                                        key={idx}
                                        className={`px-4 py-3 text-right whitespace-nowrap ${
                                          idx === 6
                                            ? 'font-extrabold text-rose-600'
                                            : 'text-slate-800'
                                        }`}
                                      >
                                        {val}
                                      </td>
                                    );
                                  })}
                                </tr>
                              );
                            })}
                          </tbody>
                          <tfoot className="sticky bottom-0 bg-slate-100 border-t-2 border-slate-300 font-extrabold text-slate-900">
                            <tr>
                              <td className="px-4 py-3.5 text-left font-sans">
                                Grand Total
                              </td>
                              {cells(b.t).map((val, idx) => (
                                <td
                                  key={idx}
                                  className={`px-4 py-3.5 text-right whitespace-nowrap ${
                                    idx >= 6 ? 'text-rose-600' : ''
                                  }`}
                                >
                                  {val}
                                </td>
                              ))}
                            </tr>
                          </tfoot>
                        </table>
                      ) : (
                        <div className="p-8 text-center text-sm text-slate-500">
                          No matching records for this filter.
                        </div>
                      )}
                    </div>
                  </section>
                );
              })}
            </div>
          </>
        )}
      </div>

      {/* Toast Notification */}
      {toastMsg && (
        <div className="fixed left-1/2 -translate-x-1/2 bottom-6 z-50 bg-slate-900 text-white px-5 py-2.5 rounded-xl text-sm font-medium shadow-lg">
          {toastMsg}
        </div>
      )}
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/order-summary-report'],
};