import React, { useState, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Download,
  Archive,
  Trash2,
  Plus,
  RefreshCw,
  ChevronDown,
  ChevronUp,
  AlertCircle,
  CheckCircle2,
  Layers,
} from 'lucide-react';

if (pdfjsLib?.GlobalWorkerOptions) {
  pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;
}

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
  ...[1, 2, 3, 4, 5, 6, 7, 8, 9].map((n) => 'KeyEntryName' + n),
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
    (t, d) => (/confirm|^$/i.test(d) ? 'PE Blister Poly (' : 'PE Blister Poly (' + d + ')'),
    { nc: 1, ns: 1, base: 'DZN', unit: '/PC' },
  ],
  [/gum\s*tape/i, 'Gumtape', 'GUMTAPE', { nc: 1, ns: 1, base: 'ROLL', unit: '/ROLL' }],
  [
    /indicator/i,
    'Offset',
    (t, d) => {
      const m = d.match(/^(.+?)\s*cm$/i);
      return t + (m ? ' (' + m[1] + ') CM' : d ? ' (' + d + ')' : '');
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

function parseNum(v) {
  if (typeof v === 'number') return Number.isNaN(v) ? null : v;
  const s = String(v ?? '').replace(/,/g, '').trim();
  if (!s || !/^[+-]?(\d+\.?\d*|\.\d+)$/.test(s)) return null;
  const n = parseFloat(s);
  return Number.isNaN(n) ? null : n;
}

const isBlankRow = (r) => !r || r.every((x) => clean(x) === '');

// Convert DOCX binary into a 2D array (aoa) handling merged cells properly
async function docxToAoa(buf) {
  const zip = await JSZip.loadAsync(buf);
  const docFile = zip.file('word/document.xml');
  if (!docFile) throw new Error('Invalid Word (.docx) file: missing document.xml');
  const xmlText = await docFile.async('string');
  const parser = new DOMParser();
  const xml = parser.parseFromString(xmlText, 'application/xml');
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const getText = (el) =>
    Array.from(el.getElementsByTagNameNS(W, 't'))
      .map((t) => t.textContent)
      .join(' ');
  const aoa = [];
  const body = xml.getElementsByTagNameNS(W, 'body')[0];
  if (!body) return aoa;

  for (const node of Array.from(body.childNodes)) {
    const ln = node.localName;
    if (ln === 'p') {
      const t = clean(getText(node));
      if (t) aoa.push([t]);
    } else if (ln === 'tbl') {
      const trs = Array.from(node.getElementsByTagNameNS(W, 'tr'));
      const vMergeState = [];
      for (const tr of trs) {
        const row = [];
        let colIdx = 0;
        const tcs = Array.from(tr.getElementsByTagNameNS(W, 'tc'));
        for (const tc of tcs) {
          const tcPr = tc.getElementsByTagNameNS(W, 'tcPr')[0];
          let span = 1;
          let vMerge = null;
          if (tcPr) {
            const gs = tcPr.getElementsByTagNameNS(W, 'gridSpan')[0];
            if (gs) {
              const val =
                gs.getAttributeNS(W, 'val') || gs.getAttribute('w:val') || gs.getAttribute('val');
              if (val) span = Math.max(1, parseInt(val, 10) || 1);
            }
            const vm = tcPr.getElementsByTagNameNS(W, 'vMerge')[0];
            if (vm) {
              const val =
                vm.getAttributeNS(W, 'val') || vm.getAttribute('w:val') || vm.getAttribute('val');
              vMerge = val === 'restart' ? 'restart' : 'continue';
            }
          }
          let cellText = clean(getText(tc));
          if (vMerge === 'continue') {
            cellText = vMergeState[colIdx] || '';
          } else {
            for (let s = 0; s < span; s++) vMergeState[colIdx + s] = cellText;
          }
          for (let s = 0; s < span; s++) {
            row.push(cellText);
            colIdx++;
          }
        }
        aoa.push(row);
        aoa.push([]);
      }
      aoa.push([]);
    }
  }

  const cleaned = [];
  for (let i = 0; i < aoa.length; i++) {
    if (aoa[i].length === 0) {
      if (cleaned.length && cleaned[cleaned.length - 1].length > 0) cleaned.push([]);
    } else {
      cleaned.push(aoa[i]);
    }
  }
  return cleaned;
}

// Convert PDF binary into a structured 2D array (aoa) using coordinate clustering
async function pdfToAoa(buf, onStatus) {
  const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise;
  const aoa = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    if (onStatus) onStatus(`Reading PDF page ${p} of ${pdf.numPages}...`);
    const page = await pdf.getPage(p);
    const content = await page.getTextContent();
    const items = [];
    for (const it of content.items) {
      const str = clean(it.str);
      if (!str) continue;
      const x = it.transform[4];
      const y = it.transform[5];
      const w = it.width || 0;
      const h = it.height || Math.abs(it.transform[3]) || 10;
      items.push({ str, x, y, w, h });
    }
    if (!items.length) continue;

    items.sort((a, b) => b.y - a.y || a.x - b.x);
    const lines = [];
    for (const it of items) {
      const tol = Math.max(4, it.h * 0.45);
      let line = lines.find((l) => Math.abs(l.y - it.y) <= tol);
      if (!line) {
        line = { y: it.y, items: [] };
        lines.push(line);
      }
      line.items.push(it);
    }
    lines.sort((a, b) => b.y - a.y);

    const mergedLines = lines.map((l) => {
      l.items.sort((a, b) => a.x - b.x);
      const cells = [];
      for (const it of l.items) {
        const prev = cells[cells.length - 1];
        const gap = prev ? it.x - (prev.x + prev.w) : 999;
        if (prev && gap < 8) {
          prev.str = clean(prev.str + ' ' + it.str);
          prev.w = it.x + it.w - prev.x;
        } else {
          cells.push({ str: it.str, x: it.x, w: it.w });
        }
      }
      return cells;
    });

    const allX = [];
    for (const line of mergedLines) {
      for (const c of line) allX.push(c.x);
    }
    allX.sort((a, b) => a - b);
    const colCenters = [];
    for (const x of allX) {
      const found = colCenters.find((cx) => Math.abs(cx - x) <= 16);
      if (!found) colCenters.push(x);
    }
    colCenters.sort((a, b) => a - b);

    for (const line of mergedLines) {
      if (line.length === 1) {
        aoa.push([line[0].str]);
        continue;
      }
      const row = new Array(colCenters.length).fill('');
      for (const cell of line) {
        let bestIdx = 0;
        let bestDist = Infinity;
        for (let ci = 0; ci < colCenters.length; ci++) {
          const d = Math.abs(colCenters[ci] - cell.x);
          if (d < bestDist) {
            bestDist = d;
            bestIdx = ci;
          }
        }
        row[bestIdx] = row[bestIdx] ? clean(row[bestIdx] + ' ' + cell.str) : cell.str;
      }
      aoa.push(row);
    }
    aoa.push([]);
  }
  return aoa;
}

function extractSizes(headerRow, nextRow) {
  if (isBlankRow(nextRow)) return null;
  const hc = headerRow.map((x) => clean(x).toLowerCase());
  const sizeTokens =
    /^(xxxs|xxs|xs|s|m|l|xl|xxl|2xl|3xl|4xl|5xl|os|one\s*size|\d{1,3}|\d{1,2}\/\d{1,2}|[smlx]{1,4}\/[smlx]{1,4})$/i;
  const sizes = [];
  nextRow.forEach((v, k) => {
    const txt = clean(v);
    if (!txt) return;
    if (txt.toLowerCase() === hc[k] && hc[k] !== 'size') return;
    if (/^(sl|style|body\s*color|color|item|total|remarks|qty|quantity|unit|pcs)$/i.test(txt)) return;
    sizes.push([k, txt]);
  });
  if (!sizes.length) return null;
  const hasSizeCol = sizes.some(([k, txt]) => hc[k] === 'size' || sizeTokens.test(txt));
  return hasSizeCol ? sizes : null;
}

function parseBookingAoa(aoa) {
  const out = [];
  let title = '';
  for (let i = 0; i < aoa.length; i++) {
    const r = aoa[i];
    const c = r.map((x) => clean(x).toLowerCase());
    const si = c.findIndex(
      (x) => x === 'style' || x === 'style no' || x === 'style no.' || x === 'style code'
    );
    const bi = c.findIndex(
      (x) => x === 'body color' || x === 'color' || x === 'colour' || x === 'body colour'
    );
    if (si < 0 || bi < 0) {
      const nonEmpty = r.map((x) => clean(x)).filter(Boolean);
      const uniqueVals = [...new Set(nonEmpty)];
      if (uniqueVals.length === 1) {
        const cand = uniqueVals[0];
        if (!/^(sl|total|chaity\s+composite)/i.test(cand) && cand.length > 2) title = cand;
      }
      continue;
    }
    const ii = c.findIndex((x) => x === 'item' || x === 'item name' || x === 'description');
    const dci = c.findIndex((x) => x === 'drawstring color' || x === 'drawstring colour');
    const sizeRow = aoa[i + 1] || [];
    const tt = title.replace(/\s*booking\s+for.*$/i, '').trim();

    const pushGroup = (rows, item, base, dtxt) => {
      if (!rows.length) return;
      const m = RULES.find((x) => x[0].test(title)) || RULES.find((x) => x[0].test(item));
      const o = (m && m[3]) || {};
      const file = m ? m[1] : 'Skip';
      const nm = m && m[2] ? (typeof m[2] === 'function' ? m[2](tt, dtxt || '') : m[2]) : null;
      if (nm) rows.forEach((row) => (row.item = nm));
      rows.forEach((row) => {
        row.item = row.item.replace(/^(tunnel elastic)(?!\s*600d)/i, '$1 600D');
      });
      if (o.nc) rows.forEach((row) => (row.color = ''));
      if (o.ns) rows.forEach((row) => (row.size = ''));
      const pe = PR.find((x) => x[0].test(rows[0].item));
      const pr = o.price || (pe ? pe[1] : null) || { Elastic: '0.0473' }[file] || '0';
      rows.forEach((row) => (row.price = pr));
      const b = o.base || base;
      const yard = ['Elastic', 'Twill', 'Drawstring'].includes(file);
      out.push({
        id: `grp-${out.length}-${Date.now()}`,
        title: (title + ' / ' + item).replace(/ \/ $/, '').replace(/^ \/ /, ''),
        file,
        gname: rows[0].item,
        sample: '',
        price: pr,
        base: b,
        unit: o.unit || (pe && pe[2]) || (yard ? '/' + b : '/DZ'),
        rows,
      });
    };

    let style = '';
    let color = '';
    let item = '';
    let j;
    const extractedSizes = extractSizes(r, sizeRow);

    if (extractedSizes) {
      const rows = [];
      const ci = dci >= 0 ? dci : bi;
      const ti = c.findIndex((x) => x.startsWith('total'));
      const sizes = extractedSizes;
      for (j = i + 2; j < aoa.length; j++) {
        const rr = aoa[j];
        if (rr.slice(0, 4).some((x) => clean(x).toLowerCase() === 'total') || isBlankRow(rr)) break;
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
            item: it + (wi && sz ? ' - ' + sz : ''),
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

function applyRenumber(groups, numConfig) {
  const counters = {};
  FILES.forEach((f) => {
    counters[f] = numConfig[f][1] === '' ? null : Number(numConfig[f][1]);
  });
  return groups.map((g) => {
    if (g.file === 'Skip' || counters[g.file] === null || Number.isNaN(counters[g.file])) {
      return { ...g, sample: '' };
    }
    const sample = numConfig[g.file][0] + String(counters[g.file]++).padStart(6, '0');
    return { ...g, sample };
  });
}

export default function EnsaChaityGFileGeneratorTool() {
  const [groups, setGroups] = useState([]);
  const [numConfig, setNumConfig] = useState(() => {
    const init = {};
    FILES.forEach((f) => {
      init[f] = [DEF[f][0], DEF[f][1]];
    });
    return init;
  });
  const [meta, setMeta] = useState(() => META_FIELDS.map(() => ''));
  const [metaOpen, setMetaOpen] = useState(false);
  const [statusMsg, setStatusMsg] = useState('');
  const [toastMsg, setToastMsg] = useState('');
  const [errorMsg, setErrorMsg] = useState('');
  const [loadedFile, setLoadedFile] = useState(null);
  const [isDragging, setIsDragging] = useState(false);
  const fileInputRef = useRef(null);

  const usedFiles = useMemo(
    () => FILES.filter((f) => groups.some((g) => g.file === f)),
    [groups]
  );

  const statsSummary = useMemo(() => {
    const fileCounts = FILES.map((f) => {
      const rowCount = groups
        .filter((g) => g.file === f)
        .reduce((acc, g) => acc + g.rows.length, 0);
      return { file: f, count: rowCount };
    });
    const skippedCount = groups.filter((g) => g.file === 'Skip').length;
    return { fileCounts, skippedCount };
  }, [groups]);

  const showToast = (txt) => {
    setToastMsg(txt);
    setTimeout(() => {
      setToastMsg((prev) => (prev === txt ? '' : prev));
    }, 4000);
  };

  const handleLoadFile = async (file) => {
    if (!file) return;
    const ext = file.name.split('.').pop().toLowerCase();
    setErrorMsg('');
    setStatusMsg(`Reading ${file.name}...`);
    try {
      const buf = await file.arrayBuffer();
      let aoa = [];
      if (ext === 'docx') {
        aoa = await docxToAoa(buf);
      } else if (ext === 'pdf') {
        aoa = await pdfToAoa(buf, setStatusMsg);
      } else if (ext === 'xlsx' || ext === 'xls') {
        const wb = XLSX.read(buf, { type: 'array' });
        for (const sName of wb.SheetNames) {
          const sAoa = XLSX.utils.sheet_to_json(wb.Sheets[sName], {
            header: 1,
            defval: '',
            raw: true,
          });
          aoa.push(...sAoa, []);
        }
      } else {
        throw new Error('Unsupported file type. Please upload .xlsx, .xls, .docx, or .pdf.');
      }
      const parsed = parseBookingAoa(aoa);
      setStatusMsg('');
      if (!parsed.length) {
        setErrorMsg('No booking tables found. Expected columns: Style, Body Color, Item, sizes.');
        return;
      }
      setGroups(applyRenumber(parsed, numConfig));
      setLoadedFile({ name: file.name, ext: ext.toUpperCase() });
    } catch (err) {
      setStatusMsg('');
      setErrorMsg('Could not read this file: ' + (err?.message || String(err)));
    }
  };

  const handleNumConfigChange = (fileKey, idx, value) => {
    const updatedConfig = {
      ...numConfig,
      [fileKey]: idx === 0 ? [value, numConfig[fileKey][1]] : [numConfig[fileKey][0], value],
    };
    setNumConfig(updatedConfig);
    setGroups((prev) => applyRenumber(prev, updatedConfig));
  };

  const handleApplySampleNo = () => {
    setGroups((prev) => applyRenumber(prev, numConfig));
    showToast('Sample numbers updated.');
  };

  const handleClearAll = () => {
    setGroups([]);
    setLoadedFile(null);
    setErrorMsg('');
    setStatusMsg('');
    setToastMsg('');
  };

  const handleGroupFieldChange = (gi, field, value) => {
    setGroups((prev) => {
      const next = prev.map((g, idx) => {
        if (idx !== gi) return g;
        const updatedGroup = { ...g, [field]: value };
        if (field === 'price' || field === 'gname') {
          const rowKey = field === 'price' ? 'price' : 'item';
          updatedGroup.rows = g.rows.map((r) => ({ ...r, [rowKey]: value }));
        }
        return updatedGroup;
      });
      return field === 'file' ? applyRenumber(next, numConfig) : next;
    });
  };

  const handleRowFieldChange = (gi, ri, field, value) => {
    setGroups((prev) =>
      prev.map((g, idx) => {
        if (idx !== gi) return g;
        const nextRows = g.rows.map((r, rIdx) => {
          if (rIdx !== ri) return r;
          return {
            ...r,
            [field]: field === 'qty' && value !== '' ? Number(value) : value,
          };
        });
        return { ...g, rows: nextRows };
      })
    );
  };

  const handleDeleteRow = (gi, ri) => {
    setGroups((prev) =>
      prev.map((g, idx) => {
        if (idx !== gi) return g;
        const nextRows = [...g.rows];
        nextRows.splice(ri, 1);
        return { ...g, rows: nextRows };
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

  const buildRowsForFile = (f) => {
    const out = [];
    groups
      .filter((g) => g.file === f)
      .forEach((g) =>
        g.rows.forEach((r) =>
          out.push([
            ...meta,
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
          ])
        )
      );
    return out;
  };

  const makeWorkbookBlob = async (f) => {
    const rows = buildRowsForFile(f);
    if (!rows.length) return null;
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
  };

  const triggerDownload = (filename, blob) => {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast(`Downloaded ${filename}`);
  };

  const handleDownloadSingle = async (f) => {
    const blob = await makeWorkbookBlob(f);
    if (blob) triggerDownload(`G-${f}.xlsx`, blob);
  };

  const handleDownloadAllZip = async () => {
    const zip = new JSZip();
    let count = 0;
    for (const f of usedFiles) {
      const blob = await makeWorkbookBlob(f);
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

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased py-6 px-4 sm:px-6 lg:px-8">
      <div className="max-w-6xl mx-auto space-y-6">
        {/* Hero Header Card */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4 mb-4">
            <Link
              to="/buyer/ensa"
              className="inline-flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-indigo-300 hover:text-white transition-colors"
            >
              <ArrowLeft className="w-4 h-4" />
              Back to Ensa / Chaity Tools
            </Link>
            <span className="inline-flex items-center gap-1.5 px-3 py-1 rounded-full text-xs font-semibold bg-indigo-500/20 text-indigo-200 border border-indigo-400/20">
              <Layers className="w-3.5 h-3.5" />
              Multi-Format Booking → G-Files
            </span>
          </div>
          <h1 className="text-2xl sm:text-3xl font-bold tracking-tight">
            Ensa / Chaity G-File Generator
          </h1>
          <p className="mt-2 text-sm sm:text-base text-slate-300 max-w-3xl">
            Upload the buyer’s booking file (Excel, Word, or PDF). G-files are built automatically
            with Row 2 left blank on a solid red fill, and every field remains inline-editable.
          </p>
        </div>

        {/* Upload Dropzone Card */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
          <div
            onClick={() => fileInputRef.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragEnter={(e) => {
              e.preventDefault();
              setIsDragging(true);
            }}
            onDragLeave={(e) => {
              e.preventDefault();
              setIsDragging(false);
            }}
            onDrop={(e) => {
              e.preventDefault();
              setIsDragging(false);
              if (e.dataTransfer.files?.[0]) {
                handleLoadFile(e.dataTransfer.files[0]);
              }
            }}
            className={`border-2 border-dashed rounded-2xl p-8 text-center cursor-pointer transition-all ${
              isDragging
                ? 'border-indigo-500 bg-indigo-50/70'
                : 'border-slate-300 bg-slate-50/60 hover:border-indigo-400 hover:bg-indigo-50/30'
            }`}
          >
            <div className="mx-auto w-12 h-12 rounded-2xl bg-indigo-100 text-indigo-600 flex items-center justify-center mb-3">
              <Upload className="w-6 h-6" />
            </div>
            <p className="text-base font-semibold text-slate-900">
              Click or drop the buyer’s booking file here
            </p>
            <p className="mt-1 text-xs sm:text-sm text-slate-500">
              Supports Excel (<span className="font-mono">.xlsx, .xls</span>), Word (
              <span className="font-mono">.docx</span>), and PDF (
              <span className="font-mono">.pdf</span>) booking files (Labels, Tags, Poly, Elastic,
              Drawstring…)
            </p>

            {statusMsg && (
              <div className="mt-3 inline-flex items-center gap-2 px-3 py-1.5 rounded-lg bg-indigo-50 text-indigo-700 text-xs font-semibold">
                <RefreshCw className="w-3.5 h-3.5 animate-spin" />
                {statusMsg}
              </div>
            )}

            <input
              ref={fileInputRef}
              type="file"
              accept=".xlsx,.xls,.docx,.pdf"
              className="hidden"
              onChange={(e) => {
                if (e.target.files?.[0]) {
                  handleLoadFile(e.target.files[0]);
                }
                e.target.value = '';
              }}
            />
          </div>

          {errorMsg && (
            <div className="mt-4 flex items-start gap-2.5 p-3.5 rounded-xl bg-rose-50 border border-rose-200 text-rose-800 text-sm">
              <AlertCircle className="w-4 h-4 shrink-0 mt-0.5 text-rose-600" />
              <span>{errorMsg}</span>
            </div>
          )}
        </div>

        {/* Workspace */}
        {groups.length > 0 && (
          <>
            {/* Prefix & Sample Number Controls + Header Meta Fields */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-5">
              {usedFiles.length > 0 && (
                <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-6 gap-3">
                  {usedFiles.map((f) => (
                    <React.Fragment key={f}>
                      <div>
                        <label className="block text-xs font-semibold text-slate-600 mb-1">
                          {f} prefix
                        </label>
                        <input
                          type="text"
                          value={numConfig[f][0]}
                          onChange={(e) => handleNumConfigChange(f, 0, e.target.value)}
                          className="w-full px-3 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </div>
                      <div>
                        <label className="block text-xs font-semibold text-slate-600 mb-1">
                          {f} Sample No. start
                        </label>
                        <input
                          type="number"
                          value={numConfig[f][1]}
                          onChange={(e) => handleNumConfigChange(f, 1, e.target.value)}
                          className="w-full px-3 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </div>
                    </React.Fragment>
                  ))}
                </div>
              )}

              <div className="flex flex-wrap items-center gap-3 pt-1">
                <button
                  type="button"
                  onClick={handleApplySampleNo}
                  className="inline-flex items-center gap-2 px-4 py-2 rounded-xl text-sm font-semibold bg-indigo-600 hover:bg-indigo-700 text-white transition-colors cursor-pointer"
                >
                  <RefreshCw className="w-4 h-4" />
                  Apply Sample No.
                </button>
                <button
                  type="button"
                  onClick={handleClearAll}
                  className="inline-flex items-center gap-2 px-4 py-2 rounded-xl text-sm font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition-colors cursor-pointer"
                >
                  <Trash2 className="w-4 h-4" />
                  Clear all data
                </button>
                {loadedFile && (
                  <span className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-indigo-50 text-indigo-700 border border-indigo-200/70">
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    Loaded: {loadedFile.name} ({loadedFile.ext})
                  </span>
                )}
              </div>

              {/* Collapsible Header Meta Fields */}
              <div className="border-t border-slate-100 pt-4">
                <button
                  type="button"
                  onClick={() => setMetaOpen((prev) => !prev)}
                  className="inline-flex items-center gap-2 text-sm font-semibold text-slate-800 hover:text-indigo-600 transition-colors cursor-pointer"
                >
                  {metaOpen ? (
                    <ChevronUp className="w-4 h-4 text-slate-500" />
                  ) : (
                    <ChevronDown className="w-4 h-4 text-slate-500" />
                  )}
                  Header fields (optional, same on every row)
                </button>
                {metaOpen && (
                  <div className="mt-3 grid grid-cols-1 sm:grid-cols-3 lg:grid-cols-5 gap-3">
                    {META_FIELDS.map((fieldLabel, idx) => (
                      <div key={fieldLabel}>
                        <label className="block text-xs font-semibold text-slate-600 mb-1">
                          {fieldLabel}
                        </label>
                        <input
                          type="text"
                          value={meta[idx]}
                          onChange={(e) => {
                            const next = [...meta];
                            next[idx] = e.target.value;
                            setMeta(next);
                          }}
                          className="w-full px-3 py-2 text-sm rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                      </div>
                    ))}
                  </div>
                )}
              </div>
            </div>

            {/* Parsed Item Groups */}
            <div className="space-y-4">
              {groups.map((g, gi) => (
                <section
                  key={g.id}
                  className={`bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs transition-opacity ${
                    g.file === 'Skip' ? 'opacity-60' : ''
                  }`}
                >
                  <div className="flex flex-wrap items-center justify-between gap-2 pb-3 mb-4 border-b border-slate-100">
                    <h2 className="text-sm sm:text-base font-bold text-slate-900">{g.title}</h2>
                    <span
                      className={`px-2.5 py-0.5 rounded-lg text-xs font-semibold ${
                        g.file === 'Skip'
                          ? 'bg-slate-100 text-slate-600'
                          : 'bg-indigo-50 text-indigo-700 border border-indigo-200/60'
                      }`}
                    >
                      {g.file === 'Skip' ? 'Skipped' : `G-${g.file}.xlsx`}
                    </span>
                  </div>

                  {/* Group-Level Controls */}
                  <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3 mb-4">
                    <div>
                      <label className="block text-xs font-semibold text-slate-600 mb-1">
                        Goes to
                      </label>
                      <select
                        value={g.file}
                        onChange={(e) => handleGroupFieldChange(gi, 'file', e.target.value)}
                        className="w-full px-3 py-2 text-sm rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      >
                        {[...FILES, 'Skip'].map((opt) => (
                          <option key={opt} value={opt}>
                            {opt}
                          </option>
                        ))}
                      </select>
                    </div>
                    <div>
                      <label className="block text-xs font-semibold text-slate-600 mb-1">
                        Item name (all rows)
                      </label>
                      <input
                        type="text"
                        value={g.gname}
                        onChange={(e) => handleGroupFieldChange(gi, 'gname', e.target.value)}
                        className="w-full px-3 py-2 text-sm rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-semibold text-slate-600 mb-1">
                        Sample No.
                      </label>
                      <input
                        type="text"
                        value={g.sample}
                        onChange={(e) => handleGroupFieldChange(gi, 'sample', e.target.value)}
                        className="w-full px-3 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-semibold text-slate-600 mb-1">
                        Price
                      </label>
                      <input
                        type="number"
                        step="any"
                        value={g.price}
                        onChange={(e) => handleGroupFieldChange(gi, 'price', e.target.value)}
                        className="w-full px-3 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-semibold text-slate-600 mb-1">
                        Base
                      </label>
                      <input
                        type="text"
                        value={g.base}
                        onChange={(e) => handleGroupFieldChange(gi, 'base', e.target.value)}
                        className="w-full px-3 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </div>
                    <div>
                      <label className="block text-xs font-semibold text-slate-600 mb-1">
                        Unit
                      </label>
                      <input
                        type="text"
                        value={g.unit}
                        onChange={(e) => handleGroupFieldChange(gi, 'unit', e.target.value)}
                        className="w-full px-3 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </div>
                  </div>

                  {/* Responsive Rows Table */}
                  <div className="overflow-x-auto rounded-xl border border-slate-200/80">
                    <table className="w-full min-w-[680px] text-left border-collapse">
                      <thead>
                        <tr className="bg-slate-50/90 border-b border-slate-200/80 text-xs font-semibold text-slate-600">
                          <th className="py-2.5 px-3">Style</th>
                          <th className="py-2.5 px-3">Color</th>
                          <th className="py-2.5 px-3">Size</th>
                          <th className="py-2.5 px-3">Item</th>
                          <th className="py-2.5 px-3 w-28">Qty</th>
                          <th className="py-2.5 px-3 w-28">Price</th>
                          <th className="py-2.5 px-2 w-10"></th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100 text-sm">
                        {g.rows.map((r, ri) => (
                          <tr key={ri} className="hover:bg-slate-50/60">
                            {['style', 'color', 'size', 'item', 'qty', 'price'].map((k) => (
                              <td key={k} className="p-1.5">
                                <input
                                  type={k === 'qty' || k === 'price' ? 'number' : 'text'}
                                  step={k === 'qty' || k === 'price' ? 'any' : undefined}
                                  value={r[k]}
                                  onChange={(e) =>
                                    handleRowFieldChange(gi, ri, k, e.target.value)
                                  }
                                  className={`w-full px-2.5 py-1.5 text-sm rounded-lg bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                                    k === 'qty' || k === 'price' || k === 'style' ? 'font-mono' : ''
                                  }`}
                                />
                              </td>
                            ))}
                            <td className="p-1.5 text-center">
                              <button
                                type="button"
                                onClick={() => handleDeleteRow(gi, ri)}
                                title="Delete row"
                                className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors cursor-pointer"
                              >
                                <Trash2 className="w-4 h-4" />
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
                    className="mt-3 inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-slate-100 hover:bg-slate-200/80 text-slate-700 transition-colors cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Add row
                  </button>
                </section>
              ))}
            </div>

            {/* Export Action Bar */}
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
              {toastMsg && (
                <span className="inline-flex items-center gap-1.5 text-sm font-semibold text-emerald-700">
                  <CheckCircle2 className="w-4 h-4" />
                  {toastMsg}
                </span>
              )}
            </div>

            {/* Stats & Footnote Card */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs space-y-2 text-xs sm:text-sm text-slate-600">
              <div className="flex flex-wrap items-center gap-x-3 gap-y-1 font-mono text-slate-800">
                {statsSummary.fileCounts.map((item) => (
                  <span key={item.file}>
                    {item.file}: <strong>{item.count}</strong> rows
                  </span>
                ))}
                <span>
                  · Skipped groups: <strong>{statsSummary.skippedCount}</strong>
                </span>
              </div>
              <p className="text-xs text-slate-500">
                Quantities are rounded to whole numbers (for example 259.56 becomes 260). Items with
                no matching rule (for example Magnet, Rubber Patch) are set to Skip. Pick a file
                for them if you need them.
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