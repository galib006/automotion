import React, { useState, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ArrowLeft,
  Upload,
  Trash2,
  Plus,
  Copy,
  Download,
  FileSpreadsheet,
  Eye,
  EyeOff,
  Layers,
  CheckSquare,
  Square,
  FolderArchive,
  X,
  AlertTriangle,
} from 'lucide-react';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

/* ---------- CONSTANTS & SCHEMA ---------- */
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
  'PriceUnit',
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

const GL = [
  ['CompanyName', 'Company'],
  ['CustomerName', 'Customer'],
  ['Production', 'Production'],
  ['BuyerName', 'Buyer'],
  ['BrandName', 'Brand'],
  ['ProductCategoryName', 'Product category'],
  ['ProductSubCategoryName', 'Sub-category'],
  ['CustomerReferenceNo', 'Customer reference no.'],
  ['SampleName', 'Sample name'],
];

const mkRow = (o = {}) => ({
  id: 'r' + Date.now() + Math.random().toString(36).slice(2, 7),
  no: '',
  style: '',
  color: '',
  po: '',
  size: '',
  desc: '',
  qty: 0,
  base: 'PC',
  price: '',
  unit: '/DZ',
  ...o,
});

const amt = (r) =>
  ((+r.qty || 0) * (+r.price || 0)) / (/dz/i.test(r.unit) ? 12 : 1);

const money = (n) =>
  '$' +
  n.toLocaleString('en-US', {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });

const stamp = () => new Date().toISOString().slice(0, 10);
const fname = (b) => (b.file || 'G-booking').replace(/\.xlsx$/i, '') + '.xlsx';

/* ---------- ZERO-DEPENDENCY STORE ZIP BUILDER (FOR MULTI-FILE EXPORT) ---------- */
function buildZipBlob(files) {
  const crcTable = new Uint32Array(256);
  for (let i = 0; i < 256; i++) {
    let c = i;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    crcTable[i] = c;
  }
  const crc32 = (buf) => {
    let crc = 0xffffffff;
    for (let i = 0; i < buf.length; i++) {
      crc = crcTable[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
    }
    return (crc ^ 0xffffffff) >>> 0;
  };

  const encoder = new TextEncoder();
  const localParts = [];
  const centralParts = [];
  let offset = 0;

  for (const { name, data } of files) {
    const nameBytes = encoder.encode(name);
    const bytes = data instanceof Uint8Array ? data : new Uint8Array(data);
    const crc = crc32(bytes);

    const localHeader = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(localHeader.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint16(6, 0, true);
    lv.setUint16(8, 0, true);
    lv.setUint16(10, 0, true);
    lv.setUint16(12, 0, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, bytes.length, true);
    lv.setUint32(22, bytes.length, true);
    lv.setUint16(26, nameBytes.length, true);
    lv.setUint16(28, 0, true);
    localHeader.set(nameBytes, 30);

    localParts.push(localHeader, bytes);

    const centralHeader = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(centralHeader.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint16(8, 0, true);
    cv.setUint16(10, 0, true);
    cv.setUint16(12, 0, true);
    cv.setUint16(14, 0, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, bytes.length, true);
    cv.setUint32(24, bytes.length, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint16(30, 0, true);
    cv.setUint16(32, 0, true);
    cv.setUint16(34, 0, true);
    cv.setUint16(36, 0, true);
    cv.setUint32(38, 0, true);
    cv.setUint32(42, offset, true);
    centralHeader.set(nameBytes, 46);

    centralParts.push(centralHeader);
    offset += localHeader.length + bytes.length;
  }

  const centralSize = centralParts.reduce((sum, p) => sum + p.length, 0);
  const eocd = new Uint8Array(22);
  const ev = new DataView(eocd.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(4, 0, true);
  ev.setUint16(6, 0, true);
  ev.setUint16(8, files.length, true);
  ev.setUint16(10, files.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, offset, true);
  ev.setUint16(20, 0, true);

  return new Blob([...localParts, ...centralParts, eocd], {
    type: 'application/zip',
  });
}

/* ---------- READERS: FILE -> POSITIONED TEXT ITEMS ---------- */
async function readPdf(buf) {
  const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise;
  const out = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const pg = await pdf.getPage(p);
    const vp = pg.getViewport({ scale: 1 });
    const tc = await pg.getTextContent();
    tc.items.forEach((i) => {
      const s = (i.str || '').trim();
      if (!s) return;
      const t = pdfjsLib.Util.transform(vp.transform, i.transform);
      out.push({ s, x: t[4] + (i.width || 0) / 2, y: p * 10000 + t[5] });
    });
  }
  return out;
}

async function readXlsx(buf) {
  const wb = XLSX.read(buf, { type: 'array' });
  const out = [];
  wb.SheetNames.forEach((sheetName, wi) => {
    const ws = wb.Sheets[sheetName];
    if (!ws || !ws['!ref']) return;
    const range = XLSX.utils.decode_range(ws['!ref']);
    const merges = ws['!merges'] || [];

    const isMergedSlave = (r, c) =>
      merges.some(
        (m) =>
          r >= m.s.r &&
          r <= m.e.r &&
          c >= m.s.c &&
          c <= m.e.c &&
          !(r === m.s.r && c === m.s.c)
      );

    for (let r = range.s.r; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        if (isMergedSlave(r, c)) continue;
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        if (!cell) continue;
        const raw =
          cell.w !== undefined ? String(cell.w) : String(cell.v ?? '');
        const s = raw.trim();
        if (s) {
          out.push({
            s,
            x: (c + 1) * 80,
            y: wi * 10000 + (r + 1) * 10,
          });
        }
      }
    }
  });
  return out;
}

/* ---------- PARSER: LAYOUT-DRIVEN ---------- */
const numOf = (s) =>
  /^[\$S]?\s*[\d,]+(\.\d+)?$/.test(s)
    ? parseFloat(s.replace(/[\$S,\s]/g, ''))
    : null;

const CODE = /^(?=.*[A-Za-z])(?=.*\d)[A-Za-z0-9\-_\/]{5,}$/;

const friendly = (n) =>
  /elastic/i.test(n)
    ? ['Elastic', 'G-Elastic']
    : /box/i.test(n)
      ? ['Offset Box', 'G-offset_Box']
      : /sticker/i.test(n)
        ? ['Offset Barcode Sticker', 'G-offset_Sticker']
        : /care/i.test(n)
          ? ['Care Label', 'G-CARE_LABEL']
          : /woven/i.test(n)
            ? ['Woven Label', 'G-Woven_LABEL']
            : /thread/i.test(n)
              ? ['Sewing Thread', 'G-Sewing_Thread']
              : /gum/i.test(n)
                ? ['Gum Tape', 'G-GumTape']
                : [n, 'G-' + n.replace(/[^\w-]+/g, '_')];

const threadDesc = (d) => {
  if (/thread/i.test(d)) return d;
  const m = d.match(
    /(\d[\d,.]*)\s*(MTRS|MTR|METERS?|METRES?|YDS?|YARDS?|M)\b/i
  );
  const len = m
    ? m[1].replace(/,/g, '') + ' ' + (/^y/i.test(m[2]) ? 'YDS' : 'MTR')
    : '';
  const spec = d
    .replace(m ? m[0] : '', '')
    .replace(/[()\-–]/g, ' ')
    .replace(/filament/gi, '')
    .replace(/\s+/g, ' ')
    .trim();
  const fil = /\d\s*D\b/i.test(spec) || /filament/i.test(d);
  return [fil ? 'Filament Thread' : 'Sewing Thread', spec, len]
    .filter(Boolean)
    .join(' ');
};

function groupPoLines(poItems) {
  const sorted = [...poItems].sort((a, b) => a.y - b.y || a.x - b.x);
  const groups = [];
  for (const item of sorted) {
    const s = item.s.trim();
    if (!s) continue;
    const isStart = /^[A-Z]{2,}\/[A-Z0-9]/i.test(s) && !/^\/FS/i.test(s);
    if (isStart || groups.length === 0) {
      groups.push([item]);
    } else {
      groups[groups.length - 1].push(item);
    }
  }
  return groups.map((g) => ({
    y: g[0].y,
    text: g.map((i) => i.s.trim()).join(''),
  }));
}

function parseItems(items, src) {
  const lines = [];
  [...items]
    .sort((a, b) => a.y - b.y || a.x - b.x)
    .forEach((i) => {
      const l = lines[lines.length - 1];
      if (l && Math.abs(i.y - l.y) <= 4) l.it.push(i);
      else lines.push({ y: i.y, it: [i], t: '' });
    });

  lines.forEach((l) => {
    l.it.sort((a, b) => a.x - b.x);
    l.t = l.it.map((i) => i.s).join(' ');
  });

  const out = [];
  lines.forEach((L, h) => {
    if (
      !(
        L.it.some((i) => /^po\b/i.test(i.s)) &&
        L.it.some((i) => /qty/i.test(i.s))
      )
    )
      return;

    const col = [];
    L.it.forEach((i) => {
      const t = i.s.toLowerCase();
      let k = null;
      if (/^po/.test(t)) k = 'po';
      else if (/logo/.test(t)) k = 'ignore';
      else if (/item|picture/.test(t)) k = 'item';
      else if (/doz/.test(t)) k = 'doz';
      else if (/^qty/.test(t) && !col.some((c) => c.k === 'qty')) k = 'qty';
      else if (/price/.test(t)) k = 'price';
      else if (/amount/.test(t)) k = 'amt';
      else if (/^size/.test(t)) k = 'size';
      else if (/colou?r/.test(t)) k = 'color';
      else if (/descri/.test(t)) k = 'desc';
      else if (/^style/.test(t)) k = 'style';
      if (k) col.push({ k, x: i.x, s: i.s });
    });

    const qc = col.find((c) => c.k === 'qty');
    if (!qc) return;

    let title = '';
    let bno = '';
    let date = '';
    for (let k = h - 1; k >= Math.max(0, h - 8); k--) {
      const t = lines[k].t;
      if (!bno) {
        const m = t.match(/Booking No:?\s*(\S+)/i);
        if (m) bno = m[1];
      }
      if (!date) {
        const m = t.match(/Date:?\s*(\d[\d\-/.]+)/i);
        if (m) date = m[1];
      }
      if (!title) {
        const A = lines[k].it;
        const bi = A.findIndex(
          (i) => /booking/i.test(i.s) && !/booking no/i.test(i.s)
        );
        if (bi >= 0) {
          let k0 = bi;
          while (k0 > 0 && A[k0].x - A[k0 - 1].x <= 110) k0--;
          title = A.slice(k0, bi + 1)
            .map((i) => i.s)
            .join(' ')
            .replace(/booking/gi, '')
            .replace(/\s+/g, ' ')
            .trim();
        }
      }
    }

    title = title || 'Booking ' + (out.length + 1);
    const [name, file] = friendly(title);
    const hasDoz = col.some((c) => c.k === 'doz');
    let base = 'PC';
    let unit = hasDoz ? '/DZ' : '/PC';
    if (/yds/i.test(qc.s)) {
      base = 'YDS';
      unit = '/YDS';
    } else if (/cone/i.test(qc.s)) {
      base = 'cone';
      unit = '/cone';
    } else if (/roll/i.test(qc.s)) {
      base = 'Roll';
      unit = '/Roll';
    }
    if (/thread/i.test(title)) {
      base = 'cone';
      unit = '/cone';
    }
    if (/gum/i.test(title)) {
      base = 'Roll';
      unit = '/Roll';
    }

    const near = (x) =>
      col.reduce((a, c) => (Math.abs(c.x - x) < Math.abs(a.x - x) ? c : a));
    const pc = col.find((c) => c.k === 'price');
    const ac = col.find((c) => c.k === 'amt');

    const poP = [];
    const rows = [];
    const orph = [];
    // Track style codes per TOTAL=-delimited block so multi-style sheets don't bleed styles across blocks
    let blockId = 0;
    const blockCodes = new Map();

    for (let j = h + 1; j < lines.length; j++) {
      const M = lines[j];

      // Stop if we hit a new table header on the same page
      const isNextHeader =
        M.it.some((i) => /^po\b/i.test(i.s)) &&
        M.it.some((i) => /qty/i.test(i.s));
      if (isNextHeader) break;

      // Stop at GRAND TOTAL or footer metadata
      if (
        M.it.some(
          (i) =>
            /^grand\s*total/i.test(i.s) ||
            /^(to|date:?|delivery.*)$/i.test(i.s) ||
            /booking no/i.test(i.s)
        ) ||
        /grand\s*total/i.test(M.t)
      )
        break;

      // Advance block counter on intermediate subtotals (e.g. TOTAL=) instead of breaking
      if (M.it.some((i) => /^total/i.test(i.s))) {
        blockId++;
        continue;
      }

      const r = mkRow({ desc: '', base, unit });
      r._t = [];
      r._block = blockId;
      let hasQ = false;
      const nums = [];

      M.it.forEach((i, ix) => {
        if (/^[-–]$/.test(i.s) && ix > 0 && near(M.it[ix - 1].x).k === 'po') {
          poP.push({ y: i.y, x: i.x, s: '-' });
          return;
        }
        const c = near(i.x);
        if (c.k === 'ignore') return;

        const v = numOf(i.s);
        if (c.k === 'po') poP.push({ y: i.y, x: i.x, s: i.s });
        else if (/^[\$\-–=]+$/.test(i.s)) return;
        else if (i.s === 'S' && ['doz', 'price', 'amt', 'qty'].includes(c.k))
          return;
        else if (
          i.s === 'S' &&
          ['size', 'style', 'item', 'color'].includes(c.k)
        ) {
          r._t.push({ y: i.y, x: i.x, k: 'size', s: 'S' });
        } else if (c.k === 'item' || c.k === 'style') {
          // Split comma/space-separated style codes in merged cells
          const parts = i.s.split(/[,;\s]+/).filter(Boolean);
          parts.forEach((part) => {
            const cleanCode = part.replace(/[,;]+$/g, '').trim();
            if (CODE.test(cleanCode)) {
              if (!blockCodes.has(blockId)) blockCodes.set(blockId, []);
              blockCodes.get(blockId).push({ y: i.y, s: cleanCode });
            }
          });
        } else if (c.k === 'qty') {
          if (v != null && !hasQ) {
            r.qty = v;
            hasQ = true;
          }
        } else if (['doz', 'price', 'amt'].includes(c.k)) {
          if (v != null) nums.push({ v, x: i.x });
        } else {
          r._t.push({ y: i.y, x: i.x, k: c.k, s: i.s });
        }
      });

      if (!hasQ) {
        orph.push(...r._t);
        continue;
      }
      r.y = M.y;
      const rem = nums
        .filter(
          (n) => Math.abs(n.v - r.qty / 12) > Math.max(0.01, (r.qty / 12) * 0.01)
        )
        .sort((a, b) => a.x - b.x);
      if (rem.length >= 2) r.price = rem[0].v;
      else if (
        rem.length === 1 &&
        pc &&
        (!ac || Math.abs(rem[0].x - pc.x) <= Math.abs(rem[0].x - ac.x))
      )
        r.price = rem[0].v;
      rows.push(r);
    }

    // Match orphan text (such as a first size sitting slightly above its qty row)
    orph.forEach((o) => {
      let bb = null;
      let d = 1e9;
      rows.forEach((r) => {
        const dd = Math.abs(r.y - o.y);
        if (dd < d) {
          d = dd;
          bb = r;
        }
      });
      const maxDist = o.k === 'size' ? 40 : 25;
      if (bb && d <= maxDist) bb._t.push(o);
    });

    rows.forEach((r) => {
      r._t
        .sort((a, c) => a.y - c.y || a.x - c.x)
        .forEach((o) => {
          r[o.k] = (r[o.k] ? r[o.k] + ' ' : '') + o.s;
        });
      delete r._t;

      // Move any trailing "CM" that bled from the COLOR column into SIZE
      if (r.size && /^CM\s+/i.test(r.size)) {
        r.size = r.size.replace(/^CM\s+/i, '').trim();
        if (r.color && !/CM$/i.test(r.color)) {
          r.color = `${r.color} CM`.trim();
        }
      }

      if (!r.desc) r.desc = title;
      if (/thread/i.test(title)) r.desc = threadDesc(r.desc);
    });

    if (rows.length > 1) {
      const L2 = rows[rows.length - 1];
      const sm = rows.slice(0, -1).reduce((a, r) => a + r.qty, 0);
      if (
        !L2.size &&
        !L2.color &&
        L2.desc === title &&
        Math.abs(L2.qty - sm) <= Math.max(1, sm * 0.005)
      )
        rows.pop();
    }

    if (!rows.length) return;

    const poGroups = groupPoLines(poP);

    rows.forEach((r) => {
      if (poGroups.length === 1) {
        r.po = poGroups[0].text;
      } else if (poGroups.length > 1) {
        let best = poGroups[0].text;
        for (const g of poGroups) {
          if (g.y <= r.y + 15) best = g.text;
        }
        r.po = best;
      } else {
        r.po = '';
      }

      // Deduplicate & drop truncated prefix fragments (e.g. "BKK1UT" when "BKK1UTR16TR" exists)
      const rawBlock = blockCodes.get(r._block) || [];
      const uniq = [...new Set(rawBlock.map((c) => c.s))];
      const cleaned = uniq.filter(
        (code) =>
          !uniq.some(
            (other) => other !== code && other.length > code.length && other.startsWith(code)
          )
      );

      r.style = cleaned.join(', ');
      delete r._block;
      delete r.y;
    });

    out.push({
      id: 'b' + Date.now() + out.length + Math.random().toString(36).slice(2, 6),
      name,
      file,
      src,
      bno,
      date,
      on: true,
      rows,
    });
  });

  return out;
}

/* ---------- EXCEL OUTPUT BUILDER ---------- */
const rowCells = (g, r) =>
  [
    g.CompanyName,
    g.CustomerName,
    g.Production,
    g.BuyerName,
    g.BrandName,
    g.ProductCategoryName,
    g.ProductSubCategoryName,
    g.CustomerReferenceNo,
    g.SampleName,
    r.no,
    r.style,
    r.color,
    r.po,
    '',
    '',
    r.size,
    '',
    '',
    r.desc,
    r.qty === '' ? '' : +r.qty,
    r.base,
    r.price === '' ? '' : +r.price,
    r.unit,
  ].map((v) => (v === '' ? null : v));

function buildXlsxArrayBuffer(globals, list) {
  const wb = XLSX.utils.book_new();

  const aoa1 = [HEAD1, new Array(23).fill(null)];
  list.forEach((b) => {
    b.rows.forEach((r) => {
      aoa1.push(rowCells(globals, r));
    });
  });

  const s1 = XLSX.utils.aoa_to_sheet(aoa1);
  s1['!rows'] = [{}, { hpt: 21 }];
  for (let c = 0; c < 23; c++) {
    const addr = XLSX.utils.encode_cell({ r: 1, c });
    if (!s1[addr]) s1[addr] = { t: 'z', v: '' };
    s1[addr].s = {
      fill: {
        patternType: 'solid',
        fgColor: { rgb: 'FF0000' },
        bgColor: { rgb: 'FF0000' },
      },
    };
  }

  const s2 = XLSX.utils.aoa_to_sheet([HEAD2]);

  XLSX.utils.book_append_sheet(wb, s1, 'Sheet1');
  XLSX.utils.book_append_sheet(wb, s2, 'Sheet2');

  return XLSX.write(wb, {
    bookType: 'xlsx',
    type: 'array',
    cellStyles: true,
  });
}

function triggerDownload(name, blob) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = name;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/* ---------- COMPONENT ---------- */
export default function KvalitoBookingStudioTool() {
  const [globals, setGlobals] = useState(() =>
    Object.fromEntries(GL.map(([k]) => [k, '']))
  );
  const [bookings, setBookings] = useState([]);
  const [previewMap, setPreviewMap] = useState({});
  const [bulkDrafts, setBulkDrafts] = useState({});
  const [isDragging, setIsDragging] = useState(false);
  const [toastMsg, setToastMsg] = useState('');
  const [modalState, setModalState] = useState(null);
  const [modalInput, setModalInput] = useState('');

  const fileInputRef = useRef(null);
  const toastTimerRef = useRef(null);

  const showToast = (msg) => {
    setToastMsg(msg);
    if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
    toastTimerRef.current = setTimeout(() => setToastMsg(''), 3200);
  };

  /* ---------- FILE INGESTION ---------- */
  const handleFiles = async (fileList) => {
    const files = Array.from(fileList || []);
    if (!files.length) return;

    let added = 0;
    const newlyFound = [];

    for (const f of files) {
      try {
        const buf = await f.arrayBuffer();
        const ext = (f.name.split('.').pop() || '').toLowerCase();
        const items =
          ext === 'pdf'
            ? await readPdf(buf)
            : ext === 'xlsx'
              ? await readXlsx(buf)
              : null;

        if (!items) {
          showToast(
            /png|jpe?g|webp/.test(ext)
              ? `${f.name} is an image and cannot be read automatically. Please use the PDF or Excel version.`
              : `Unsupported file: ${f.name} (use PDF or XLSX)`
          );
          continue;
        }

        const found = parseItems(items, f.name);
        newlyFound.push(...found);
        added += found.length;
      } catch (err) {
        console.error(err);
        showToast(`Could not read ${f.name}`);
      }
    }

    if (newlyFound.length) {
      setBookings((prev) => [...prev, ...newlyFound]);
    }

    if (added) {
      showToast(`Found ${added} booking section${added > 1 ? 's' : ''}`);
    } else if (files.length) {
      showToast(
        'No booking tables detected. Use “New booking type” to enter one by hand.'
      );
    }
  };

  /* ---------- BOOKING MUTATIONS ---------- */
  const toggleBookingSelect = (id) => {
    setBookings((prev) =>
      prev.map((b) => (b.id === id ? { ...b, on: !b.on } : b))
    );
  };

  const updateBookingFile = (id, file) => {
    setBookings((prev) =>
      prev.map((b) => (b.id === id ? { ...b, file } : b))
    );
  };

  const applyBulkField = (bookingId, field) => {
    const key = `${bookingId}:${field}`;
    const raw = (bulkDrafts[key] || '').trim();
    if (!raw) return;

    setBookings((prev) =>
      prev.map((b) => {
        if (b.id !== bookingId) return b;
        return {
          ...b,
          rows: b.rows.map((r) => ({
            ...r,
            [field]: field === 'price' ? +raw : raw,
          })),
        };
      })
    );
    setBulkDrafts((prev) => ({ ...prev, [key]: '' }));
    showToast('Applied to all rows');
  };

  const updateRowField = (bookingId, rowId, field, value, isNumber = false) => {
    setBookings((prev) =>
      prev.map((b) => {
        if (b.id !== bookingId) return b;
        return {
          ...b,
          rows: b.rows.map((r) => {
            if (r.id !== rowId) return r;
            const parsed = isNumber ? (value === '' ? '' : +value) : value;
            return { ...r, [field]: parsed };
          }),
        };
      })
    );
  };

  const addRow = (bookingId) => {
    setBookings((prev) =>
      prev.map((b) => {
        if (b.id !== bookingId) return b;
        const last = b.rows[b.rows.length - 1] || {};
        return {
          ...b,
          rows: [...b.rows, mkRow({ ...last, qty: 0, no: '' })],
        };
      })
    );
  };

  const duplicateLastRow = (bookingId) => {
    setBookings((prev) =>
      prev.map((b) => {
        if (b.id !== bookingId || !b.rows.length) return b;
        const last = b.rows[b.rows.length - 1];
        return {
          ...b,
          rows: [
            ...b.rows,
            {
              ...last,
              id: 'r' + Date.now() + Math.random().toString(36).slice(2, 7),
            },
          ],
        };
      })
    );
  };

  const deleteRow = (bookingId, rowId) => {
    setBookings((prev) =>
      prev.map((b) => {
        if (b.id !== bookingId) return b;
        return {
          ...b,
          rows: b.rows.filter((r) => r.id !== rowId),
        };
      })
    );
  };

  const confirmRemoveBooking = (b) => {
    setModalInput('');
    setModalState({
      type: 'remove',
      title: 'Remove this booking?',
      text: `“${b.name}” and its rows will be removed.`,
      okLabel: 'Remove',
      danger: true,
      bookingId: b.id,
    });
  };

  const openNewBookingModal = () => {
    setModalInput('');
    setModalState({
      type: 'add',
      title: 'New booking type',
      text: 'Name it, for example Hang Tag or Carton Sticker.',
      placeholder: 'Booking type name',
      okLabel: 'Create',
      danger: false,
    });
  };

  const openResetModal = () => {
    if (!bookings.length) {
      showToast('Nothing to clear');
      return;
    }
    setModalInput('');
    setModalState({
      type: 'reset',
      title: 'Clear all bookings?',
      text: 'Every loaded booking and your edits will be removed.',
      okLabel: 'Clear all',
      danger: true,
    });
  };

  const handleModalConfirm = () => {
    if (!modalState) return;
    if (modalState.type === 'remove') {
      setBookings((prev) => prev.filter((b) => b.id !== modalState.bookingId));
    } else if (modalState.type === 'reset') {
      setBookings([]);
      setPreviewMap({});
      showToast('Cleared');
    } else if (modalState.type === 'add') {
      const n = modalInput.trim();
      if (n) {
        setBookings((prev) => [
          ...prev,
          {
            id: 'c' + Date.now(),
            name: n,
            file: 'G-' + n.replace(/[^\w-]+/g, '_'),
            src: 'manual entry',
            bno: '',
            date: '',
            on: true,
            rows: [mkRow()],
          },
        ]);
        showToast(`Added “${n}”`);
      }
    }
    setModalState(null);
  };

  /* ---------- EXPORTS ---------- */
  const downloadSingleBooking = (b) => {
    const ab = buildXlsxArrayBuffer(globals, [b]);
    const blob = new Blob([ab], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const outName = fname(b);
    triggerDownload(outName, blob);
    showToast(`Downloaded ${outName}`);
  };

  const downloadSeparateSelected = () => {
    const selected = bookings.filter((b) => b.on);
    if (!selected.length) return;
    if (selected.length === 1) {
      downloadSingleBooking(selected[0]);
      return;
    }

    const used = {};
    const zipEntries = selected.map((b) => {
      let n = fname(b);
      if (used[n]) {
        const k = ++used[n];
        n = n.replace(/\.xlsx$/i, `_${k}.xlsx`);
      } else {
        used[n] = 1;
      }
      return {
        name: n,
        data: buildXlsxArrayBuffer(globals, [b]),
      };
    });

    const zipBlob = buildZipBlob(zipEntries);
    const zipName = `bookings-separate-${stamp()}.zip`;
    triggerDownload(zipName, zipBlob);
    showToast(`Downloaded ${zipName}`);
  };

  const downloadCombinedSelected = () => {
    const selected = bookings.filter((b) => b.on);
    if (!selected.length) return;
    const ab = buildXlsxArrayBuffer(globals, selected);
    const blob = new Blob([ab], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const outName = `G-Combined-${stamp()}.xlsx`;
    triggerDownload(outName, blob);
    showToast(`Downloaded ${outName}`);
  };

  /* ---------- SUMMARY METRICS ---------- */
  const selectedBookings = useMemo(
    () => bookings.filter((b) => b.on),
    [bookings]
  );

  const grandTotal = useMemo(
    () =>
      selectedBookings.reduce(
        (sum, b) => sum + b.rows.reduce((acc, r) => acc + amt(r), 0),
        0
      ),
    [selectedBookings]
  );

  const allSelected =
    bookings.length > 0 && selectedBookings.length === bookings.length;

  const toggleSelectAll = () => {
    const target = !allSelected;
    setBookings((prev) => prev.map((b) => ({ ...b, on: target })));
  };

  return (
    <div
      className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased pb-28"
      onDragOver={(e) => {
        e.preventDefault();
        setIsDragging(true);
      }}
      onDragLeave={(e) => {
        if (!e.relatedTarget) setIsDragging(false);
      }}
      onDrop={(e) => {
        e.preventDefault();
        setIsDragging(false);
        if (e.dataTransfer?.files?.length) {
          handleFiles(e.dataTransfer.files);
        }
      }}
    >
      <div className="max-w-7xl mx-auto px-4 sm:px-6 pt-6 space-y-6">
        {/* HERO HEADER */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/kvalito"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-200 hover:text-white transition"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Kvalito Workspace
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center text-indigo-200 font-bold">
                  <FileSpreadsheet className="w-5 h-5" />
                </div>
                <div>
                  <h1 className="text-xl sm:text-2xl font-bold tracking-tight">
                    Kvalito Booking Studio
                  </h1>
                  <p className="text-xs sm:text-sm text-slate-300">
                    Turn PDF or Excel buyer bookings into G-ERP import-ready Excel workbooks
                  </p>
                </div>
              </div>
            </div>

            <div className="flex flex-wrap items-center gap-2.5">
              <input
                ref={fileInputRef}
                type="file"
                accept=".pdf,.xlsx"
                multiple
                className="hidden"
                onChange={(e) => {
                  handleFiles(e.target.files);
                  e.target.value = '';
                }}
              />
              <button
                type="button"
                onClick={() => fileInputRef.current?.click()}
                className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-medium bg-indigo-600 hover:bg-indigo-700 text-white shadow-sm transition cursor-pointer"
              >
                <Upload className="w-4 h-4" />
                Upload Buyer File
              </button>
              <button
                type="button"
                onClick={openResetModal}
                className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-sm font-medium bg-white/10 hover:bg-white/20 text-white border border-white/15 transition cursor-pointer"
              >
                <Trash2 className="w-4 h-4" />
                Clear All
              </button>
            </div>
          </div>
        </div>

        {/* MAIN TWO-COLUMN LAYOUT */}
        <div className="grid grid-cols-1 lg:grid-cols-[290px_1fr] gap-6 items-start">
          {/* LEFT SIDEBAR: SHARED HEADER FIELDS */}
          <aside className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs lg:sticky lg:top-6 space-y-4">
            <div className="flex items-center justify-between">
              <h2 className="text-xs font-semibold uppercase tracking-wider text-slate-500">
                Shared Header Fields
              </h2>
              <span className="text-[11px] font-mono text-slate-400">
                Sheet1 cols 1–9
              </span>
            </div>

            <div className="space-y-3">
              {GL.map(([key, label]) => (
                <label key={key} className="block">
                  <span className="block text-xs font-medium text-slate-600 mb-1">
                    {label}
                  </span>
                  <input
                    type="text"
                    value={globals[key]}
                    onChange={(e) =>
                      setGlobals((prev) => ({ ...prev, [key]: e.target.value }))
                    }
                    className="w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 focus:border-indigo-500 transition"
                  />
                </label>
              ))}
            </div>

            <div className="rounded-xl bg-indigo-50/80 border border-indigo-100 p-3 text-xs text-indigo-900 leading-relaxed">
              Optional. These fill the same columns on every row of every file. Sample no., Style, Color, and PO no. are set inside each booking.
            </div>
          </aside>

          {/* RIGHT WORKSPACE: DROPZONE OR PARSED BOOKINGS */}
          <main className="space-y-5">
            {bookings.length === 0 ? (
              <div
                onClick={() => fileInputRef.current?.click()}
                className={`bg-white rounded-2xl border-2 border-dashed p-12 sm:p-16 text-center transition cursor-pointer ${
                  isDragging
                    ? 'border-indigo-500 bg-indigo-50/60'
                    : 'border-slate-300 hover:border-indigo-400 hover:bg-slate-50/50'
                }`}
              >
                <div className="w-14 h-14 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center mx-auto mb-4">
                  <Upload className="w-7 h-7" />
                </div>
                <h2 className="text-lg sm:text-xl font-bold text-slate-900 mb-2">
                  Drop the buyer file here
                </h2>
                <p className="text-sm text-slate-500 max-w-md mx-auto mb-6">
                  PDF or Excel booking sheets. Every booking table found becomes its own editable Excel file.
                </p>
                <button
                  type="button"
                  onClick={(e) => {
                    e.stopPropagation();
                    fileInputRef.current?.click();
                  }}
                  className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-medium bg-indigo-600 hover:bg-indigo-700 text-white shadow-xs transition cursor-pointer"
                >
                  Choose File
                </button>
              </div>
            ) : (
              bookings.map((b) => {
                const subTotal = b.rows.reduce((sum, r) => sum + amt(r), 0);
                const isPreviewOpen = !!previewMap[b.id];

                return (
                  <section
                    key={b.id}
                    className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden"
                  >
                    {/* BOOKING CARD HEADER */}
                    <div className="px-5 py-4 border-b border-slate-200/80 flex flex-wrap items-center gap-3 bg-slate-50/50">
                      <input
                        type="checkbox"
                        checked={b.on}
                        onChange={() => toggleBookingSelect(b.id)}
                        aria-label={`Select ${b.name}`}
                        className="w-4 h-4 rounded accent-indigo-600 cursor-pointer"
                      />
                      <h3 className="text-base font-bold text-slate-900">
                        {b.name}
                      </h3>
                      <span className="text-xs font-mono px-2.5 py-0.5 rounded-full bg-slate-100 border border-slate-200 text-slate-600">
                        {b.rows.length} row{b.rows.length !== 1 ? 's' : ''}
                      </span>
                      {b.bno && (
                        <span className="text-xs font-mono px-2.5 py-0.5 rounded-full bg-indigo-50 border border-indigo-200 text-indigo-700">
                          {b.bno}
                        </span>
                      )}
                      {b.date && (
                        <span className="text-xs font-mono px-2.5 py-0.5 rounded-full bg-slate-100 border border-slate-200 text-slate-600">
                          {b.date}
                        </span>
                      )}
                      <span className="text-xs px-2.5 py-0.5 rounded-full bg-slate-100 border border-slate-200 text-slate-500">
                        from {b.src}
                      </span>

                      <div className="flex-1" />

                      <div className="flex flex-wrap items-center gap-2">
                        <button
                          type="button"
                          onClick={() =>
                            setPreviewMap((prev) => ({
                              ...prev,
                              [b.id]: !prev[b.id],
                            }))
                          }
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium bg-slate-900 hover:bg-indigo-600 text-white transition cursor-pointer"
                        >
                          {isPreviewOpen ? (
                            <>
                              <EyeOff className="w-3.5 h-3.5" />
                              Hide Preview
                            </>
                          ) : (
                            <>
                              <Eye className="w-3.5 h-3.5" />
                              Preview
                            </>
                          )}
                        </button>
                        <button
                          type="button"
                          onClick={() => downloadSingleBooking(b)}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium bg-emerald-600 hover:bg-emerald-700 text-white transition cursor-pointer"
                        >
                          <Download className="w-3.5 h-3.5" />
                          Download Excel
                        </button>
                        <button
                          type="button"
                          onClick={() => confirmRemoveBooking(b)}
                          className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium bg-white border border-slate-200 text-slate-600 hover:border-rose-300 hover:text-rose-600 transition cursor-pointer"
                        >
                          <Trash2 className="w-3.5 h-3.5" />
                          Remove
                        </button>
                      </div>
                    </div>

                    {/* BULK META CONTROLS — Sequence: File name, Sample no., Style, Color, PO no., Price */}
                    <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-6 gap-3 px-5 py-3.5 bg-white border-b border-slate-100">
                      <label className="block">
                        <span className="block text-[11px] font-medium text-slate-500 mb-1">
                          File name
                        </span>
                        <input
                          type="text"
                          value={b.file}
                          onChange={(e) =>
                            updateBookingFile(b.id, e.target.value)
                          }
                          className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </label>

                      {[
                        ['no', 'Set Sample no. for all', 'type, Enter'],
                        ['style', 'Set Style for all', 'type, Enter'],
                        ['color', 'Set Color for all', 'type, Enter'],
                        ['po', 'Set PO no. for all', 'type, Enter'],
                        ['price', 'Set Price for all', 'e.g. 0.080'],
                      ].map(([field, label, placeholder]) => {
                        const dKey = `${b.id}:${field}`;
                        return (
                          <label key={field} className="block">
                            <span className="block text-[11px] font-medium text-slate-500 mb-1">
                              {label}
                            </span>
                            <input
                              type={field === 'price' ? 'number' : 'text'}
                              step={field === 'price' ? '0.001' : undefined}
                              min={field === 'price' ? '0' : undefined}
                              placeholder={placeholder}
                              value={bulkDrafts[dKey] || ''}
                              onChange={(e) =>
                                setBulkDrafts((prev) => ({
                                  ...prev,
                                  [dKey]: e.target.value,
                                }))
                              }
                              onKeyDown={(e) => {
                                if (e.key === 'Enter') {
                                  e.preventDefault();
                                  applyBulkField(b.id, field);
                                }
                              }}
                              onBlur={() => applyBulkField(b.id, field)}
                              className="w-full rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                          </label>
                        );
                      })}
                    </div>

                    {/* EDITABLE LINE ITEMS TABLE — Sequence: Sample no., Style, Color, PO no. */}
                    <div className="overflow-x-auto">
                      <table className="w-full min-w-[1140px] border-collapse text-left">
                        <thead>
                          <tr className="bg-slate-50/90 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                            <th className="py-2.5 px-3">Sample no.</th>
                            <th className="py-2.5 px-3">Style</th>
                            <th className="py-2.5 px-3">Color</th>
                            <th className="py-2.5 px-3">PO no.</th>
                            <th className="py-2.5 px-3">Size</th>
                            <th className="py-2.5 px-3">Description</th>
                            <th className="py-2.5 px-3 text-right">Qty</th>
                            <th className="py-2.5 px-3">Base</th>
                            <th className="py-2.5 px-3 text-right">Price</th>
                            <th className="py-2.5 px-3">Unit</th>
                            <th className="py-2.5 px-3 text-right">Amount</th>
                            <th className="py-2.5 px-2 w-10"></th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100 text-xs">
                          {b.rows.map((r) => (
                            <tr
                              key={r.id}
                              className="hover:bg-slate-50/70 transition-colors"
                            >
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.no}
                                  onChange={(e) =>
                                    updateRowField(
                                      b.id,
                                      r.id,
                                      'no',
                                      e.target.value
                                    )
                                  }
                                  className="w-24 rounded-lg bg-transparent hover:bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 px-2 py-1.5 font-mono text-slate-900 outline-none"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.style}
                                  onChange={(e) =>
                                    updateRowField(
                                      b.id,
                                      r.id,
                                      'style',
                                      e.target.value
                                    )
                                  }
                                  className="w-36 rounded-lg bg-transparent hover:bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 px-2 py-1.5 font-mono text-slate-900 outline-none"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.color}
                                  onChange={(e) =>
                                    updateRowField(
                                      b.id,
                                      r.id,
                                      'color',
                                      e.target.value
                                    )
                                  }
                                  className="w-24 rounded-lg bg-transparent hover:bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 px-2 py-1.5 text-slate-900 outline-none"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.po}
                                  onChange={(e) =>
                                    updateRowField(
                                      b.id,
                                      r.id,
                                      'po',
                                      e.target.value
                                    )
                                  }
                                  className="w-36 rounded-lg bg-transparent hover:bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 px-2 py-1.5 font-mono text-slate-900 outline-none"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.size}
                                  onChange={(e) =>
                                    updateRowField(
                                      b.id,
                                      r.id,
                                      'size',
                                      e.target.value
                                    )
                                  }
                                  className="w-16 rounded-lg bg-transparent hover:bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 px-2 py-1.5 font-mono text-slate-900 outline-none"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.desc}
                                  onChange={(e) =>
                                    updateRowField(
                                      b.id,
                                      r.id,
                                      'desc',
                                      e.target.value
                                    )
                                  }
                                  className="w-52 rounded-lg bg-transparent hover:bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 px-2 py-1.5 text-slate-900 outline-none"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="number"
                                  min="0"
                                  step="any"
                                  value={r.qty}
                                  onChange={(e) =>
                                    updateRowField(
                                      b.id,
                                      r.id,
                                      'qty',
                                      e.target.value,
                                      true
                                    )
                                  }
                                  className="w-24 text-right rounded-lg bg-transparent hover:bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 px-2 py-1.5 font-mono text-slate-900 outline-none"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.base}
                                  onChange={(e) =>
                                    updateRowField(
                                      b.id,
                                      r.id,
                                      'base',
                                      e.target.value
                                    )
                                  }
                                  className="w-16 rounded-lg bg-transparent hover:bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 px-2 py-1.5 font-mono text-slate-900 outline-none"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="number"
                                  step="0.001"
                                  min="0"
                                  value={r.price}
                                  onChange={(e) =>
                                    updateRowField(
                                      b.id,
                                      r.id,
                                      'price',
                                      e.target.value,
                                      true
                                    )
                                  }
                                  className="w-20 text-right rounded-lg bg-transparent hover:bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 px-2 py-1.5 font-mono text-slate-900 outline-none"
                                />
                              </td>
                              <td className="p-1.5">
                                <input
                                  type="text"
                                  value={r.unit}
                                  onChange={(e) =>
                                    updateRowField(
                                      b.id,
                                      r.id,
                                      'unit',
                                      e.target.value
                                    )
                                  }
                                  className="w-16 rounded-lg bg-transparent hover:bg-slate-50 border border-transparent hover:border-slate-200 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20 px-2 py-1.5 font-mono text-slate-900 outline-none"
                                />
                              </td>
                              <td className="px-3 py-1.5 text-right font-mono font-semibold text-slate-900 whitespace-nowrap">
                                {money(amt(r))}
                              </td>
                              <td className="px-2 py-1.5 text-center">
                                <button
                                  type="button"
                                  onClick={() => deleteRow(b.id, r.id)}
                                  aria-label="Delete row"
                                  className="p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer"
                                >
                                  <X className="w-3.5 h-3.5" />
                                </button>
                              </td>
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>

                    {/* SHEET1 & SHEET2 TEMPLATE PREVIEW */}
                    {isPreviewOpen && (
                      <div className="px-5 py-4 bg-slate-50 border-t border-slate-200/80 space-y-2">
                        <div className="text-xs font-medium text-slate-500">
                          Sheet1 · Row 2 blank & red · Sheet2 header-only ({HEAD2.length} columns)
                        </div>
                        <div className="overflow-x-auto rounded-xl border border-slate-200 bg-white">
                          <table className="border-collapse text-[11px] font-mono whitespace-nowrap">
                            <thead>
                              <tr className="bg-slate-100 text-slate-600">
                                <th className="border border-slate-200 px-2 py-1">
                                  #
                                </th>
                                {HEAD1.map((h) => (
                                  <th
                                    key={h}
                                    className="border border-slate-200 px-2 py-1 font-semibold"
                                  >
                                    {h}
                                  </th>
                                ))}
                              </tr>
                            </thead>
                            <tbody>
                              <tr className="bg-red-600 text-white">
                                <td className="border border-red-700 px-2 py-0.5 text-center">
                                  2
                                </td>
                                {HEAD1.map((h) => (
                                  <td
                                    key={h}
                                    className="border border-red-700 px-2 py-0.5"
                                  />
                                ))}
                              </tr>
                              {b.rows.map((r, i) => (
                                <tr key={r.id}>
                                  <td className="border border-slate-200 px-2 py-1 text-slate-400">
                                    {i + 3}
                                  </td>
                                  {rowCells(globals, r).map((val, ci) => (
                                    <td
                                      key={ci}
                                      className="border border-slate-200 px-2 py-1 text-slate-800"
                                    >
                                      {val ?? ''}
                                    </td>
                                  ))}
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      </div>
                    )}

                    {/* BOOKING CARD FOOTER */}
                    <div className="px-5 py-3 bg-slate-50/60 border-t border-slate-200/80 flex flex-wrap items-center gap-2.5">
                      <button
                        type="button"
                        onClick={() => addRow(b.id)}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium bg-white border border-slate-200 text-slate-700 hover:border-indigo-400 hover:text-indigo-600 transition cursor-pointer"
                      >
                        <Plus className="w-3.5 h-3.5" />
                        Add row
                      </button>
                      <button
                        type="button"
                        onClick={() => duplicateLastRow(b.id)}
                        className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-medium bg-white border border-slate-200 text-slate-700 hover:border-indigo-400 hover:text-indigo-600 transition cursor-pointer"
                      >
                        <Copy className="w-3.5 h-3.5" />
                        Duplicate last
                      </button>

                      <div className="flex-1" />

                      <span className="text-xs text-slate-500">Subtotal</span>
                      <span className="text-sm font-mono font-bold text-slate-900">
                        {money(subTotal)}
                      </span>
                    </div>
                  </section>
                );
              })
            )}
          </main>
        </div>
      </div>

      {/* STICKY BOTTOM ACTION BAR */}
      <div className="fixed inset-x-0 bottom-0 z-20 bg-white/90 backdrop-blur-md border-t border-slate-200 shadow-lg">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 py-3 flex flex-wrap items-center gap-3">
          <div>
            <div className="text-xs text-slate-500">
              <span className="font-mono font-semibold text-slate-800">
                {selectedBookings.length}
              </span>{' '}
              of{' '}
              <span className="font-mono font-semibold text-slate-800">
                {bookings.length}
              </span>{' '}
              files selected
            </div>
            <div className="text-lg font-mono font-bold text-slate-900">
              {money(grandTotal)}
            </div>
          </div>

          <div className="flex-1" />

          <button
            type="button"
            disabled={!bookings.length}
            onClick={toggleSelectAll}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-medium bg-white border border-slate-200 text-slate-700 hover:border-indigo-400 disabled:opacity-40 disabled:cursor-not-allowed transition cursor-pointer"
          >
            {allSelected ? (
              <>
                <Square className="w-4 h-4" />
                Clear selection
              </>
            ) : (
              <>
                <CheckSquare className="w-4 h-4" />
                Select all
              </>
            )}
          </button>

          <button
            type="button"
            onClick={openNewBookingModal}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-medium bg-slate-900 hover:bg-indigo-600 text-white transition cursor-pointer"
          >
            <Plus className="w-4 h-4" />
            New booking type
          </button>

          <button
            type="button"
            disabled={!selectedBookings.length}
            onClick={downloadSeparateSelected}
            className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs sm:text-sm font-medium bg-emerald-600 hover:bg-emerald-700 text-white disabled:opacity-40 disabled:cursor-not-allowed transition cursor-pointer"
          >
            <FolderArchive className="w-4 h-4" />
            Download separate
          </button>

          <button
            type="button"
            disabled={selectedBookings.length < 2}
            onClick={downloadCombinedSelected}
            className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs sm:text-sm font-medium bg-indigo-600 hover:bg-indigo-700 text-white disabled:opacity-40 disabled:cursor-not-allowed transition cursor-pointer"
          >
            <Layers className="w-4 h-4" />
            Combine into one file
          </button>
        </div>
      </div>

      {/* CONFIRMATION / INPUT MODAL */}
      {modalState && (
        <div
          className="fixed inset-0 z-50 bg-slate-950/50 backdrop-blur-xs flex items-center justify-center p-4"
          onClick={(e) => {
            if (e.target === e.currentTarget) setModalState(null);
          }}
        >
          <div className="bg-white rounded-2xl border border-slate-200 p-6 w-full max-w-md shadow-2xl space-y-4">
            <div className="flex items-start gap-3">
              {modalState.danger && (
                <div className="w-9 h-9 rounded-xl bg-rose-50 text-rose-600 flex items-center justify-center shrink-0">
                  <AlertTriangle className="w-5 h-5" />
                </div>
              )}
              <div>
                <h4 className="text-base font-bold text-slate-900">
                  {modalState.title}
                </h4>
                <p className="text-sm text-slate-500 mt-1">{modalState.text}</p>
              </div>
            </div>

            {modalState.type === 'add' && (
              <input
                type="text"
                autoFocus
                placeholder={modalState.placeholder}
                value={modalInput}
                onChange={(e) => setModalInput(e.target.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter') handleModalConfirm();
                  if (e.key === 'Escape') setModalState(null);
                }}
                className="w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            )}

            <div className="flex justify-end gap-2 pt-2">
              <button
                type="button"
                onClick={() => setModalState(null)}
                className="px-4 py-2 rounded-xl text-sm font-medium bg-white border border-slate-200 text-slate-700 hover:bg-slate-50 transition cursor-pointer"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={handleModalConfirm}
                className={`px-4 py-2 rounded-xl text-sm font-medium text-white transition cursor-pointer ${
                  modalState.danger
                    ? 'bg-rose-600 hover:bg-rose-700'
                    : 'bg-indigo-600 hover:bg-indigo-700'
                }`}
              >
                {modalState.okLabel}
              </button>
            </div>
          </div>
        </div>
      )}

      {/* TOAST NOTIFICATION */}
      {toastMsg && (
        <div className="fixed left-1/2 bottom-24 -translate-x-1/2 z-40 px-4 py-2.5 rounded-xl bg-slate-900 text-white text-xs sm:text-sm font-medium shadow-xl">
          {toastMsg}
        </div>
      )}
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/kvalito-booking-studio'],
};
