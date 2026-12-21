import React, { useState, useEffect, useRef, useMemo, useCallback } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import pdfjsWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ArrowLeft,
  Layers,
  Undo2,
  Redo2,
  SlidersHorizontal,
  ArrowDownCircle,
  FileSpreadsheet,
  UploadCloud,
  FileUp,
  ClipboardPaste,
  FileCog,
  Trash2,
  Sparkles,
  FileCheck2,
  Wand2,
  ListOrdered,
  Tags,
  Ruler,
  BadgeDollarSign,
  LayoutGrid,
  Grid,
  List,
  RefreshCw,
  BookmarkPlus,
  Plus,
  FileOutput,
  FileDown,
  Download,
  Table as TableIcon,
  Database,
  ScanSearch,
  BarChart3,
  WandSparkles,
  Search,
  X,
  CheckSquare,
  ClipboardCopy,
  Copy,
  CheckCircle2,
  PieChart,
  Palette,
  Briefcase,
  DatabaseZap,
  Eraser,
} from 'lucide-react';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfjsWorkerUrl;

// =========================================================================
// 1. CONSTANTS & EXACT G-FORMAT SCHEMAS
// =========================================================================
const DEFAULT_SHEET1_HEADERS = [
  'CompanyName', 'CustomerName', 'Production', 'BuyerName', 'BrandName',
  'ProductCategoryName', 'ProductSubCategoryName', 'CustomerReferenceNo', 'SampleName', 'SampleNo',
  'KeyEntry1', 'KeyEntry2', 'KeyEntry3', 'KeyEntry4', 'KeyEntry5',
  'KeyEntry6', 'KeyEntry7', 'KeyEntry8', 'KeyEntry9',
  'BreakDownQTY', 'Base', 'Price', 'Price',
];

const DEFAULT_SHEET2_HEADERS = [
  'CompanyName', 'CustomerName', 'BuyerName', 'BrandName', 'ProductCategoryName',
  'ProductSubCategoryName', 'CustomerReferenceNo', 'SampleName', 'Length', 'Height',
  'Width', 'MesurmentUnit', 'KeyEntryName1', 'KeyEntryName2', 'KeyEntryName3',
  'KeyEntryName4', 'KeyEntryName5', 'KeyEntryName6', 'KeyEntryName7', 'KeyEntryName8',
  'KeyEntryName9',
];

const SHEET1_FIELD_KEYS = [
  'CompanyName', 'CustomerName', 'Production', 'BuyerName', 'BrandName',
  'ProductCategoryName', 'ProductSubCategoryName', 'CustomerReferenceNo', 'SampleName', 'SampleNo',
  'KeyEntry1', 'KeyEntry2', 'KeyEntry3', 'KeyEntry4', 'KeyEntry5',
  'KeyEntry6', 'KeyEntry7', 'KeyEntry8', 'KeyEntry9',
  'BreakDownQTY', 'Base', 'Price', 'PriceUnit',
];

const KNOWN_COLOR_REGEX = /\b(OFF\s*WHITE|BRIGHT\s*WHITE|WHITE|BLACK|NAVY|DARK\s*NAVY|RED|BLUE|ROYAL\s*BLUE|SKY\s*BLUE|GREY|GRAY|HEATHER\s*GREY|IVORY|CREAM|PINK|LIGHT\s*PINK|GREEN|OLIVE|YELLOW|BROWN|BEIGE|CHARCOAL|MAROON|TEAL|ORANGE|PURPLE|LAVENDER|ECRU|NATURAL)\b/i;

const COLOR_DOT_MAP = {
  WHITE: 'bg-white border border-slate-300',
  'OFF WHITE': 'bg-amber-50 border border-slate-300',
  'BRIGHT WHITE': 'bg-white border border-sky-300',
  BLACK: 'bg-slate-900 border border-slate-600',
  NAVY: 'bg-blue-950',
  RED: 'bg-rose-600',
  BLUE: 'bg-blue-600',
  GREY: 'bg-slate-400',
  GRAY: 'bg-slate-400',
  IVORY: 'bg-amber-100 border border-amber-300',
  CREAM: 'bg-yellow-100 border border-yellow-300',
  PINK: 'bg-pink-400',
  GREEN: 'bg-emerald-600',
  YELLOW: 'bg-amber-400',
  BROWN: 'bg-amber-800',
  BEIGE: 'bg-stone-300',
  MAROON: 'bg-red-900',
  TEAL: 'bg-teal-600',
  ORANGE: 'bg-orange-500',
  PURPLE: 'bg-purple-600',
};

// =========================================================================
// 2. PURE PARSING, NORMALIZATION & POLISHING HELPERS
// =========================================================================
function toTitleCase(str) {
  return String(str || '')
    .toLowerCase()
    .replace(/\b[a-z]/g, (ch) => ch.toUpperCase());
}

function formatNumber(n) {
  const num = Number(n) || 0;
  return num % 1 === 0
    ? num.toLocaleString()
    : num.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function extractColorFromText(text) {
  const m = String(text || '').match(KNOWN_COLOR_REGEX);
  return m ? m[1].replace(/\s+/g, ' ').trim().toUpperCase() : '';
}

function normalizeUnit(u) {
  const low = String(u || '').toLowerCase().trim();
  if (low === 'cm' || low === 'cms') return 'CM';
  if (low === 'mm' || low === 'mms') return 'MM';
  if (low === 'in' || low === 'inch' || low === 'inches') return 'INCH';
  if (low === 'm' || low === 'mtr' || low === 'mtrs') return 'MTR';
  if (low === 'yd' || low === 'yds' || low === 'yard' || low === 'yards') return 'YARD';
  return low.toUpperCase();
}

function normalizeSpecUnit(u) {
  const low = String(u || '').toLowerCase().trim();
  if (low === 'dnr' || low === 'denier') return 'Dnr';
  if (low === 'gsm') return 'Gsm';
  if (low === 'oz') return 'Oz';
  if (low === 'ply') return 'Ply';
  if (low === 'gauge') return 'Gauge';
  return toTitleCase(low);
}

function normalizeBaseUOM(u) {
  const low = String(u || '').toLowerCase().trim();
  if (!low) return 'yard';
  if (low.startsWith('yd') || low.startsWith('yard')) return 'yard';
  if (low.startsWith('pc') || low.startsWith('piece')) return 'pcs';
  if (low.startsWith('mtr') || low === 'm' || low.startsWith('meter')) return 'mtr';
  if (low.startsWith('grs') || low.startsWith('gross')) return 'gross';
  if (low.startsWith('cone')) return 'cone';
  if (low.startsWith('roll')) return 'roll';
  return low;
}

function extractMeasurements(text) {
  const str = String(text || '').trim();
  let width = '';
  let length = '';
  let height = '';
  let unit = '';
  let spec = '';

  const specPatterns = [
    /(\d+(?:\.\d+)?)\s*(dnr|denier|gsm|oz|ply|gauge)\b/i,
    /(#\s*\d+)/i,
  ];
  for (const sp of specPatterns) {
    const m = str.match(sp);
    if (m) {
      if (m[2]) {
        spec = `${m[1]} ${normalizeSpecUnit(m[2])}`;
      } else {
        spec = m[1].replace(/\s+/g, ' ').trim();
      }
      break;
    }
  }

  const dim3 = str.match(/(\d+(?:\.\d+)?)\s*[xX×*]\s*(\d+(?:\.\d+)?)\s*[xX×*]\s*(\d+(?:\.\d+)?)\s*(cm|mm|m|mtr|inch|inches|in|yd|yds)\b/i);
  if (dim3) {
    length = dim3[1];
    width = dim3[2];
    height = dim3[3];
    unit = normalizeUnit(dim3[4]);
    return { width, length, height, unit, spec, summary: `${length}x${width}x${height} ${unit}${spec ? ' | ' + spec : ''}` };
  }

  const dim2 = str.match(/(\d+(?:\.\d+)?)\s*[xX×*]\s*(\d+(?:\.\d+)?)\s*(cm|mm|m|mtr|inch|inches|in|yd|yds)\b/i);
  if (dim2) {
    length = dim2[1];
    width = dim2[2];
    unit = normalizeUnit(dim2[3]);
    return { width, length, height, unit, spec, summary: `${length}x${width} ${unit}${spec ? ' | ' + spec : ''}` };
  }

  const singleDim = str.match(/(?:width|w|dia|size)?\s*(\d+(?:\.\d+)?)\s*(cm|mm|m|mtr|inch|inches|in)\b/i);
  if (singleDim) {
    width = singleDim[1];
    unit = normalizeUnit(singleDim[2]);
  }

  const summaryParts = [];
  if (width) summaryParts.push(`${width} ${unit}`.trim());
  if (spec) summaryParts.push(spec);

  return {
    width,
    length,
    height,
    unit,
    spec,
    summary: summaryParts.join(' | ') || 'Standard',
  };
}

function formatStandardItemDescription(rawDesc, itemGroup = 'Elastic', fallbackSpec = '') {
  const raw = String(rawDesc || '').replace(/\|/g, ' ').replace(/\s+/g, ' ').trim();
  if (!raw) return '';

  const meas = extractMeasurements(raw);
  const grpClean = String(itemGroup || '').trim();
  const isElastic = /elastic/i.test(raw) || /elastic/i.test(grpClean);
  const isSoft = /\bsoft\b/i.test(raw);

  if (isElastic && (meas.width || meas.length || meas.spec)) {
    const baseName = isSoft ? 'Soft Elastic' : 'Elastic';
    if (!meas.spec && fallbackSpec) meas.spec = fallbackSpec;
    let dimToken = '';
    if (meas.length && meas.width && meas.height) {
      dimToken = `${meas.length}x${meas.width}x${meas.height} ${meas.unit}`.trim();
    } else if (meas.length && meas.width) {
      dimToken = `${meas.length}x${meas.width} ${meas.unit}`.trim();
    } else if (meas.width) {
      dimToken = `${meas.width} ${meas.unit}`.trim();
    }
    const specPart = [dimToken, meas.spec].filter(Boolean).join(' ').replace(/\s+/g, ' ').trim();
    return specPart ? `${baseName} - ${specPart}` : baseName;
  }

  let cleaned = raw
    .replace(new RegExp(KNOWN_COLOR_REGEX.source, 'gi'), ' ')
    .replace(/[-–—_/]+/g, ' ')
    .replace(/\bwidth\b/gi, ' ')
    .replace(/(\d+(?:\.\d+)?)\s*(cm|mm|m|mtr|inch|inches|in)\b/gi, (_, n, u) => `${n} ${normalizeUnit(u)}`)
    .replace(/(\d+(?:\.\d+)?)\s*(dnr|denier|gsm)\b/gi, (_, n, u) => `${n} ${normalizeSpecUnit(u)}`)
    .replace(/\s+/g, ' ')
    .trim();

  if (grpClean && !new RegExp(`^${grpClean.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'i').test(cleaned)) {
    cleaned = `${toTitleCase(grpClean)} ${cleaned}`.trim();
  }

  cleaned = cleaned
    .split(' ')
    .map((tok) => {
      if (/^(mm|cm|mtr|inch|yd|yds)$/i.test(tok)) return normalizeUnit(tok);
      if (/^(dnr|denier|gsm|oz|ply|gauge)$/i.test(tok)) return normalizeSpecUnit(tok);
      if (/^(pvc|tpu)$/i.test(tok)) return tok.toUpperCase();
      if (/^\d/.test(tok)) return tok;
      return toTitleCase(tok);
    })
    .join(' ');

  if (grpClean) {
    const grpTitle = toTitleCase(grpClean);
    const grpPrefixRe = new RegExp(`^${grpTitle.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\s+`, 'i');
    if (grpPrefixRe.test(cleaned)) {
      cleaned = cleaned.replace(grpPrefixRe, `${grpTitle} - `);
    }
  }

  return cleaned || raw;
}

function getCanonicalItemColorKey(desc, color, measObj = null) {
  const cleanDesc = String(desc || '')
    .toLowerCase()
    .replace(new RegExp(KNOWN_COLOR_REGEX.source, 'gi'), ' ')
    .replace(/[-–—_/]+/g, ' ')
    .replace(/\bwidth\b/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
  const cleanColor = String(color || '').toUpperCase().trim();
  const meas = measObj || extractMeasurements(desc);

  let itemType = cleanDesc
    .replace(/(\d+(?:\.\d+)?)\s*(cm|mm|m|mtr|inch|inches|in|yd|yds|dnr|denier|gsm|oz|ply|gauge)\b/gi, '')
    .replace(/\s+/g, ' ')
    .trim();
  if (!itemType) itemType = 'item';

  if (meas.width || meas.length || meas.spec) {
    const mKey = `${meas.width}|${meas.unit}|${meas.length}|${meas.height}|${meas.spec.toLowerCase().replace(/\s+/g, '')}`;
    return `CANON::${itemType}||${mKey}||${cleanColor}`;
  }
  return `TEXT::${cleanDesc}||${cleanColor}`;
}

function getUniqueItemGroupKey(rec) {
  const desc = rec['Item Description'] || '';
  const color = String(rec['Item Color'] || '').toUpperCase().trim();
  return getCanonicalItemColorKey(desc, color, rec._meas);
}

function cleanRawTableHeaderNoise(raw) {
  let desc = String(raw || '').replace(/\|/g, ' ').replace(/\s+/g, ' ').trim();
  desc = desc.replace(/^(Sl|SI|SItem|Item Group|Image|Item Description|Brand\/Supplier Ref\.|Item Color|Gmts Color|Qty per|Cons Uom|Cons|Unit|Qnty|Onty|WO Qty\.|UOM|Rate|Amount|Remarks)\s+/gi, '');
  return desc.trim();
}

function parseColumnarBooking(pagesData, metadata, footerStyles, fix) {
  const jobRe = /(?:NO\s*sensitive|Contrast\s*Color|As\s*Per\s*Garments?\s*Color)\s*\(\s*Job\s*NO\s*:\s*(CIL-\s*\d{2}-\d+)\s*\)/i;
  const HDR = [
    ['Sl', /^S[lI]$/],
    ['Item Group', /^(Item|Group)$/i],
    ['Item Description', /^Item\s*Description$/i],
    ['Brand', /^Brand\/Supplier/i],
    ['Item Color', /^Item\s*Colou?r$/i],
    ['Gmts Color', /^Gmts\s*Colou?r$/i],
    ['QPU', /^(Qty\s*per|Cons|Cons\s*Uom|Unit)$/i],
    ['Qnty', /^(WO\s*)?(Qty|Qnty|Onty)\.?$/i],
    ['UOM', /^UOM$/i],
    ['Rate', /^Rate$/i],
    ['Amount', /^Amount$/i],
    ['Remarks', /^Remarks$/i],
  ];
  const need = ['Item Description', 'Qnty', 'UOM', 'Rate', 'Amount'];
  const num = (v) => /^[\d,]+\.\d+$/.test(v);
  const headerNoiseRe = /^(Qty\s*per|Cons\s*Uom|Cons|Unit|Item\s*Total|Totall?|Brand\/Supplier\s*Ref\.?|Sl|SI|Image|UOM|Rate|Amount|Remarks)$/i;
  const records = [];
  let carry = null;
  let carryCols = null;
  let icRight = null;

  pagesData.forEach((P) => {
    const items = P.items.map((it) => ({ ...it, str: fix(it.str) }));
    const jobs = items.filter((it) => jobRe.test(it.str)).sort((a, b) => b.y - a.y);
    const endIt = items.find((it) => /^Total\s*Booking/i.test(it.str));
    const pageEnd = endIt ? endIt.y + 1 : -1e9;
    const segs = [];
    if (carry && (!jobs.length || jobs[0].y < 740)) {
      segs.push({ job: carry, top: 1e9, bot: jobs.length ? jobs[0].y : pageEnd, noHdrOk: true });
    }
    jobs.forEach((j, i) => {
      const nextJobY = i + 1 < jobs.length ? jobs[i + 1].y : pageEnd;
      // Same line as Job NO (for Style NO & inline Po No)
      const line = items
        .filter((it) => Math.abs(it.y - j.y) < 2.5)
        .sort((a, b) => a.x - b.x)
        .map((it) => it.str)
        .join(' ');
      // Full block down to the table header (catches Po No on the next line)
      const segHd = items.find((it) => it.y < j.y - 0.5 && it.y > nextJobY && HDR[2][1].test(it.str));
      const hdrTopY = segHd ? segHd.y + 4 : j.y - 40;
      const metaBlock = items
        .filter((it) => it.y <= j.y + 2.5 && it.y >= hdrTopY)
        .sort((a, b) => (Math.abs(b.y - a.y) > 2.5 ? b.y - a.y : a.x - b.x))
        .map((it) => it.str)
        .join(' ');

      const jm = line.match(jobRe);
      const sm = line.match(/Style\s*NO\s*:\s*(.+?)(?=\s*(?:Int\s*Ref|Po\s*Qty|Po\s*No|$))/i);
      const pm = metaBlock.match(/Po\s*No\s*:\s*(.+?)(?=\s*(?:LC\/SC|Sl\b|Item\s*Group|$))/i);

      const fixTok = (v) => {
        const c = v.replace(/\s+/g, '').toLowerCase();
        for (const f of footerStyles) if (f.replace(/\s+/g, '').toLowerCase() === c) return f;
        return v;
      };
      const job = {
        jobNo: jm[1].replace(/\s+/g, ''),
        style: fixTok((sm ? sm[1] : '').replace(/\s+/g, ' ').trim()),
        po: fixTok((pm ? pm[1] : '').replace(/\.+$/, '').trim()),
      };
      segs.push({ job, top: j.y, bot: nextJobY });
    });

    segs.forEach((seg) => {
      carry = seg.job;
      const segItems = items.filter((it) => it.y < seg.top - 0.5 && it.y > seg.bot + (seg.top < 1e8 ? 1 : 0));
      let cols = carryCols;
      let cutoff = seg.top - 1;
      const hd = segItems.find((it) => HDR[2][1].test(it.str));
      if (hd) {
        const found = {};
        icRight = null;
        // Dynamically scan the full multi-line header band (handles 1, 2, or 3-line wrapped headers)
        const hdrBand = segItems.filter((it) => it.y <= hd.y + 8 && it.y >= hd.y - 18);
        hdrBand.forEach((it) =>
          HDR.forEach(([n, re]) => {
            if (re.test(it.str)) {
              (found[n] = found[n] || []).push(it.x + it.w / 2);
              if (n === 'Item Color') icRight = it.x + it.w;
            }
          })
        );
        if (need.every((n) => found[n])) {
          cols = Object.entries(found)
            .map(([n, cs]) => ({ n, c: cs.reduce((a, b) => a + b, 0) / cs.length }))
            .sort((a, b) => a.c - b.c);
          carryCols = cols;
        }
        // Push cutoff dynamically below the lowest header/sub-header word in the band
        const hdrOnlyYs = hdrBand
          .filter((it) => headerNoiseRe.test(it.str) || HDR.some(([, re]) => re.test(it.str)))
          .map((it) => it.y);
        cutoff = (hdrOnlyYs.length ? Math.min(...hdrOnlyYs) : hd.y) - 2.5;
      }
      if (!cols) return;

      const bucket = (it) => {
        const c = it.x + it.w / 2;
        let n = cols[cols.length - 1].n;
        for (let i = 0; i < cols.length - 1; i++) {
          if (c < (cols[i].c + cols[i + 1].c) / 2) {
            n = cols[i].n;
            break;
          }
        }
        if (icRight && (n === 'Item Color' || n === 'Gmts Color')) {
          n = it.x < icRight - 1 ? 'Item Color' : 'Gmts Color';
        }
        return n;
      };

      const totalYs = segItems.filter((it) => /^(Item\s*Total|Totall?)$/i.test(it.str)).map((it) => it.y);
      const data = segItems
        .filter((it) => it.y < cutoff && !totalYs.some((t) => Math.abs(it.y - t) < 2))
        .map((it) => ({ ...it, col: bucket(it) }));

      const anchors = [];
      data
        .filter((it) => it.col === 'Qnty' && num(it.str))
        .forEach((q) => {
          const row = data.filter((o) => Math.abs(o.y - q.y) < 2.5);
          const uom = row.find((o) => o.col === 'UOM');
          const rate = row.find((o) => o.col === 'Rate' && num(o.str));
          const amt = row.find((o) => o.col === 'Amount' && num(o.str));
          if (uom && rate && amt && !anchors.some((a) => Math.abs(a.y - q.y) < 2.5)) {
            anchors.push({
              y: q.y,
              qty: parseFloat(q.str.replace(/,/g, '')),
              uom: uom.str,
              rate: parseFloat(rate.str),
              amount: parseFloat(amt.str.replace(/,/g, '')),
              cells: [],
            });
          }
        });
      if (!anchors.length) return;
      anchors.sort((a, b) => b.y - a.y);

      const groups = data.filter((it) => it.col === 'Item Group' && /^[A-Za-z]/.test(it.str));

      // Assign every item to its row band using dynamic midpoints between consecutive Qnty anchors
      data.forEach((it) => {
        if (it.col === 'Item Group') return;
        let bestIdx = 0;
        for (let i = 0; i < anchors.length; i++) {
          const topBound = i === 0 ? cutoff : (anchors[i - 1].y + anchors[i].y) / 2;
          const botBound = i === anchors.length - 1 ? -1e9 : (anchors[i].y + anchors[i + 1].y) / 2;
          if (it.y <= topBound && it.y > botBound) {
            bestIdx = i;
            break;
          }
        }
        anchors[bestIdx].cells.push(it);
      });

      anchors.forEach((a) => {
        const cell = (n) =>
          a.cells
            .filter((c) => c.col === n && !headerNoiseRe.test(c.str))
            .sort((p, q) => (Math.abs(q.y - p.y) > 1.5 ? q.y - p.y : p.x - q.x))
            .map((c) => c.str)
            .join(' ')
            .replace(/\s+/g, ' ')
            .trim();

        let grp = 'Elastic';
        let gd = 1e9;
        groups.forEach((g) => {
          const d = Math.abs(g.y - a.y);
          if (d < gd) {
            gd = d;
            grp = g.str;
          }
        });

        const raw = cell('Item Description')
          .replace(/\b(Qty\s*per|Cons\s*Uom|Cons|Unit|Item\s*Total)\b/gi, '')
          .replace(/\s+/g, ' ')
          .trim();

        records.push({
          'Job NO': seg.job.jobNo,
          'Style NO': seg.job.style,
          'PO No': seg.job.po || seg.job.style,
          'Item Group': grp,
          'Raw Description': raw,
          'Item Description': formatStandardItemDescription(raw, grp),
          'Item Color': cell('Item Color').toUpperCase(),
          'Gmts Color': cell('Gmts Color'),
          'Qnty': a.qty,
          'UOM': a.uom,
          'Rate': a.rate,
          'Amount': a.amount,
          'Remarks': cell('Remarks') || metadata.remarks,
        });
      });
    });
  });
  return records;
}

function parseBookingText(rawText, sourceName) {
  let ocrFixes = 0;
  let text = String(rawText || '');

  const footerStyles = new Set();
  const footerMatch = text.match(/\*{3,}([^\n]+)/);
  if (footerMatch) {
    footerMatch[1].split(/[_,]/).forEach((tok) => {
      const clean = tok.trim();
      if (/^\d{3,}[A-Z0-9 -]{2,}$/i.test(clean) && !/^CIL-/i.test(clean)) {
        footerStyles.add(clean);
      }
    });
  }

  text = text.replace(/\bPo\s+Otv\.?\s*:/gi, () => {
    ocrFixes++;
    return 'Po Qty.:';
  });
  text = text.replace(/\bOnty\b/gi, () => {
    ocrFixes++;
    return 'Qnty';
  });
  text = text.replace(/\bItem\s+Totall\b/gi, () => {
    ocrFixes++;
    return 'Item Total';
  });
  text = text.replace(/(\b271[A-Z]{2,4}\d{3}[A-Z]?)8(\d{2}\b)/g, (_, a, b) => {
    ocrFixes++;
    return `${a}-${b}`;
  });
  text = text.replace(/(\b\d{4,6})[\s|]+8(\d{2}\b)/g, (_, a, b) => {
    ocrFixes++;
    return `${a} S${b}`;
  });

  const bookingNoMatch = text.match(/Booking\s*No\s*:\s*([A-Z0-9-]+)/i);
  const bookingDateMatch = text.match(/Booking\s*Date\s*:\s*(\d{2}-\d{2}-\d{4})/i);
  const deliveryDateMatch = text.match(/Delivery\s*Date\s*[:\s]*(\d{2}-\d{2}-\d{4})/i);
  const buyerMatch = text.match(/Buyer\.?\s*[:|]\s*([^\n|]+?)(?=\s*(?:Delivery\s*Date|PO\s*Qty|$|\|))/i);
  const merchantMatch = text.match(/Dealing\s*Merchant\s*[:|]\s*([^\n|]+?)(?=\s*(?:Attention|Remarks|Contrast|As\s*Per|NO\s*sensitive|$|\|))/i);
  const remarksMatch = text.match(/Remarks\s*[:|]\s*([A-Z0-9-]+(?:-[A-Z0-9]+)+)/i);
  const currencyMatch = text.match(/Currency\s*[:|]\s*([A-Z]{3})/i);
  const totalMatch = text.match(/Total\s*Booking\s*Amount\s*[:|]?\s*([\d,]+\.\d{2})/i);
  const customerMatch = text.match(/^([^\n|]*(?:Industries|Ltd\.|Limited|Apparels|Garments)[^\n|]*)/im);

  const isContrastBooking = /(?:Contrast\s*Color|As\s*Per\s*Garments?\s*Color)\s*\(\s*Job\s*NO/i.test(text);

  const metadata = {
    bookingNo: bookingNoMatch ? bookingNoMatch[1].trim() : '',
    bookingDate: bookingDateMatch ? bookingDateMatch[1].trim() : '',
    deliveryDate: deliveryDateMatch ? deliveryDateMatch[1].trim() : '',
    customer: customerMatch ? customerMatch[1].trim() : 'Crosswear Industries Ltd.',
    buyer: buyerMatch ? buyerMatch[1].replace(/^[:\s]+/, '').trim() : '',
    merchant: merchantMatch ? merchantMatch[1].replace(/^[:\s]+/, '').trim() : '',
    remarks: remarksMatch ? remarksMatch[1].trim() : '',
    bookingType: /As\s*Per\s*Garments?\s*Color/i.test(text)
      ? 'As Per Garments Color'
      : isContrastBooking
      ? 'Contrast Color'
      : 'NO sensitive',
    currency: currencyMatch ? currencyMatch[1].trim() : 'USD',
    buyerTotalAmount: totalMatch ? parseFloat(totalMatch[1].replace(/,/g, '')) : null,
  };

  const records = [];
  const jobHeaderRegex = /(?:NO\s*sensitive|Contrast\s*Color|As\s*Per\s*Garments?\s*Color)\s*\(\s*Job\s*NO\s*:\s*(CIL-\s*\d{2}-\d+)\s*\)/gi;
  const matches = [...text.matchAll(jobHeaderRegex)];

  if (matches.length > 0) {
    for (let i = 0; i < matches.length; i++) {
      const start = matches[i].index;
      const end = i + 1 < matches.length ? matches[i + 1].index : text.length;
      const block = text.slice(start, end);
      const jobNo = matches[i][1].replace(/\s+/g, '');

      const styleM = block.match(/Style\s*NO\s*:\s*([A-Z0-9- ]+?)(?=\s*(?:Int\s*Ref|Po\s*Qty|Po\s*No|\|))/i);
      let styleNo = styleM ? styleM[1].replace(/\|/g, ' ').replace(/\s+/g, ' ').trim() : '';
      for (const fs of footerStyles) {
        if (fs.replace(/\s+/g, '').toLowerCase() === styleNo.replace(/\s+/g, '').toLowerCase()) {
          styleNo = fs;
          break;
        }
      }

      const poM = block.match(/Po\s*No\s*:\s*([^\n|]+?)(?=\s*(?:LC\/SC|NO\s*sensitive|Contrast\s*Color|As\s*Per\s*Garments?\s*Color|Total\s*Booking|$|\|))/i);
      const poNo = poM ? poM[1].replace(/LC\/SC\s*:?/gi, '').replace(/\.+$/, '').trim() : '';

      const cleanBlock = block
        .replace(/Item\s*Total[^\n]*/gi, '')
        .replace(/\bTotal\s+[\d,.]+[^\n]*/gi, '');

      const lineRegex = /([\d,]+\.\d{2,4})[\s|]*(Yds|Pcs|Mtr|Mtrs|Yard|Yards|Gross|Cone|Roll|Set)[\s|]*(0\.\d{3,5}|\d+\.\d{2,5})[\s|]*([\d,]+\.\d{2,4})/gi;
      let lm;
      let lastMatchEnd = 0;

      while ((lm = lineRegex.exec(cleanBlock)) !== null) {
        const qty = parseFloat(lm[1].replace(/,/g, ''));
        const uom = lm[2].trim();
        const rate = parseFloat(lm[3]);
        const amount = parseFloat(lm[4].replace(/,/g, ''));

        const prefixChunk = cleanBlock.slice(lastMatchEnd, lm.index);
        lastMatchEnd = lm.index + lm[0].length;

        const segment = prefixChunk
          .replace(/^(?:NO\s*sensitive|Contrast\s*Color|As\s*Per\s*Garments?\s*Color)[^\n]*\n?/i, '')
          .replace(/Po\s*No\s*:[^\n]*\n?/gi, '')
          .replace(/Sl\s*\|?\s*Item\s*Group[^\n]*\n?/gi, '')
          .replace(/Unit\s*\|?\s*Qnty[^\n]*\n?/gi, '')
          .replace(/Ref\.\s*:[^\n]*\n?/gi, '');

        const tokens = segment
          .split(/\||\n/)
          .map((t) => t.replace(/^\d+\s+/, '').trim())
          .filter((t) => t && !/^(Sl|SI|SItem|Image|Brand\/Supplier Ref\.|Qty per|Cons Uom|Cons|Unit|UOM|Rate|Amount|Remarks)$/i.test(t));

        let itemGroup = 'Elastic';
        let itemDesc = '';
        let itemColor = '';
        let gmtsColor = '';

        const colorWords = /^(WHITE|BLACK|NAVY|RED|BLUE|GREY|GRAY|IVORY|OFF\s*WHITE|CREAM|PINK|GREEN|YELLOW|BROWN|BEIGE|CHARCOAL|MAROON|TEAL|ORANGE|PURPLE)$/i;
        const groupWords = /^(Elastic|Woven Label|Care Label|Zipper|Button|Twill Tape|Drawcord|Polybag|Thread|Lace|Ribbon)$/i;

        const remainingTokens = [];
        for (const tok of tokens) {
          if (groupWords.test(tok)) itemGroup = tok;
          else if (colorWords.test(tok) && !itemColor) itemColor = tok.toUpperCase();
          else remainingTokens.push(tok);
        }

        if (remainingTokens.length > 0) {
          const first = remainingTokens[0];
          const embeddedColorM = first.match(/^(.+?)\s+(WHITE|BLACK|NAVY|RED|BLUE|GREY|GRAY|IVORY|OFF\s*WHITE|CREAM|PINK|GREEN|YELLOW|BROWN|BEIGE)$/i);
          if (embeddedColorM && !itemColor) {
            itemDesc = embeddedColorM[1].trim();
            itemColor = embeddedColorM[2].toUpperCase();
          } else {
            itemDesc = first;
          }
          if (remainingTokens.length > 1) {
            gmtsColor = remainingTokens.slice(1).join(' ').replace(/\s+/g, ' ').trim();
          }
        }

        if (!itemDesc && records.length > 0 && records[records.length - 1]['Job NO'] === jobNo) {
          itemDesc = records[records.length - 1]['Raw Description'] || records[records.length - 1]['Item Description'];
        }
        const rawDescClean = cleanRawTableHeaderNoise(itemDesc);
        if (!itemColor) itemColor = extractColorFromText(rawDescClean);
        if (!itemColor && records.length > 0 && records[records.length - 1]['Job NO'] === jobNo) {
          itemColor = records[records.length - 1]['Item Color'];
        }

        records.push({
          'Job NO': jobNo,
          'Style NO': styleNo,
          'PO No': poNo || styleNo,
          'Item Group': itemGroup,
          'Raw Description': rawDescClean,
          'Item Description': formatStandardItemDescription(rawDescClean, itemGroup),
          'Item Color': itemColor,
          'Gmts Color': gmtsColor,
          'Qnty': qty,
          'UOM': uom,
          'Rate': rate,
          'Amount': amount,
          'Remarks': metadata.remarks,
        });
      }
    }
  }

  if (records.length === 0) {
    const lines = text.split(/\r?\n/).map((l) => l.trim()).filter(Boolean);
    lines.forEach((line) => {
      const parts = line.includes('\t') ? line.split('\t') : line.includes('|') ? line.split('|') : line.split(',');
      if (parts.length >= 4) {
        const nums = parts.map((p) => parseFloat(p.replace(/,/g, ''))).filter((n) => !Number.isNaN(n));
        if (nums.length >= 2) {
          const rawD = parts[2].trim();
          const extractedC = extractColorFromText(rawD);
          records.push({
            'Job NO': parts[0].trim(),
            'Style NO': parts[1].trim(),
            'PO No': parts[1].trim(),
            'Item Group': 'Elastic',
            'Raw Description': rawD,
            'Item Description': formatStandardItemDescription(rawD, 'Elastic'),
            'Item Color': extractedC,
            'Gmts Color': '',
            'Qnty': nums[0],
            'UOM': 'Yds',
            'Rate': nums[1],
            'Amount': Number((nums[0] * nums[1]).toFixed(4)),
            'Remarks': '',
          });
        }
      }
    });
  }

  return {
    sourceFile: sourceName,
    detectedColumns: ['Job NO', 'Style NO', 'PO No', 'Item Group', 'Item Description', 'Raw Description', 'Item Color', 'Gmts Color', 'Qnty', 'UOM', 'Rate', 'Remarks'],
    records,
    metadata,
    ocrFixes,
  };
}

function parseStructuredPDFPages(pagesData, rawText, sourceName) {
  let ocrFixes = 0;
  let text = String(rawText || '');

  const footerStyles = new Set();
  const footerMatch = text.match(/\*{3,}([^\n]+)/);
  if (footerMatch) {
    footerMatch[1].split(/[_,]/).forEach((tok) => {
      const clean = tok.trim();
      if (/^\d{3,}[A-Z0-9 -]{2,}$/i.test(clean) && !/^CIL-/i.test(clean)) {
        footerStyles.add(clean);
      }
    });
  }

  const fixOcrString = (s) => {
    let out = String(s || '');
    out = out.replace(/\bPo\s+Otv\.?\s*:/gi, () => {
      ocrFixes++;
      return 'Po Qty.:';
    });
    out = out.replace(/\bOnty\b/gi, () => {
      ocrFixes++;
      return 'Qnty';
    });
    out = out.replace(/\bItem\s+Totall\b/gi, () => {
      ocrFixes++;
      return 'Item Total';
    });
    out = out.replace(/(\b271[A-Z]{2,4}\d{3}[A-Z]?)8(\d{2}\b)/g, (_, a, b) => {
      ocrFixes++;
      return `${a}-${b}`;
    });
    out = out.replace(/(\b\d{4,6})[\s|]+8(\d{2}\b)/g, (_, a, b) => {
      ocrFixes++;
      return `${a} S${b}`;
    });
    return out;
  };

  text = fixOcrString(text);

  const bookingNoMatch = text.match(/Booking\s*No\s*:\s*([A-Z0-9-]+)/i);
  const bookingDateMatch = text.match(/Booking\s*Date\s*:\s*(\d{2}-\d{2}-\d{4})/i);
  const deliveryDateMatch = text.match(/Delivery\s*Date[\s:|]*(\d{2}-\d{2}-\d{4})/i);
  const buyerMatch = text.match(/Buyer\.?\s*[:|]\s*([^\n|]+?)(?=\s*(?:Delivery\s*Date|PO\s*Qty|$|\|))/i);
  const merchantMatch = text.match(/Dealing\s*Merchant\s*[:|]\s*([^\n|]+?)(?=\s*(?:Attention|Remarks|Contrast|As\s*Per|NO\s*sensitive|$|\|))/i);
  const remarksMatch = text.match(/Remarks[\s:|]+([A-Z0-9]+(?:-[A-Z0-9]+)+)/i);
  const currencyMatch = text.match(/Currency\s*[:|]\s*([A-Z]{3})/i);
  const totalMatch = text.match(/Total\s*Booking\s*Amount\s*[:|]?\s*([\d,]+\.\d{2})/i);
  const customerMatch = text.match(/^([^\n|]*(?:Industries|Ltd\.|Limited|Apparels|Garments)[^\n|]*)/im);

  const isContrastBooking = /(?:Contrast\s*Color|As\s*Per\s*Garments?\s*Color)\s*\(\s*Job\s*NO/i.test(text);

  const metadata = {
    bookingNo: bookingNoMatch ? bookingNoMatch[1].trim() : '',
    bookingDate: bookingDateMatch ? bookingDateMatch[1].trim() : '',
    deliveryDate: deliveryDateMatch ? deliveryDateMatch[1].trim() : '',
    customer: customerMatch ? customerMatch[1].trim() : 'Crosswear Industries Ltd.',
    buyer: buyerMatch ? buyerMatch[1].replace(/^[:\s]+/, '').trim() : '',
    merchant: merchantMatch ? merchantMatch[1].replace(/^[:\s]+/, '').trim() : '',
    remarks: remarksMatch ? remarksMatch[1].trim() : '',
    bookingType: /As\s*Per\s*Garments?\s*Color/i.test(text)
      ? 'As Per Garments Color'
      : isContrastBooking
      ? 'Contrast Color'
      : 'NO sensitive',
    currency: currencyMatch ? currencyMatch[1].trim() : 'USD',
    buyerTotalAmount: totalMatch ? parseFloat(totalMatch[1].replace(/,/g, '')) : null,
  };

  const geoRecords = parseColumnarBooking(pagesData, metadata, footerStyles, fixOcrString);
  if (geoRecords.length) {
    return {
      sourceFile: sourceName,
      detectedColumns: ['Job NO', 'Style NO', 'PO No', 'Item Group', 'Item Description', 'Raw Description', 'Item Color', 'Gmts Color', 'Qnty', 'UOM', 'Rate', 'Remarks'],
      records: geoRecords,
      metadata,
      ocrFixes,
    };
  }

  return parseBookingText(text, sourceName);
}

async function parsePDFFile(file) {
  const buf = await file.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
  const pagesData = [];
  let fullText = '';

  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const content = await page.getTextContent();
    const items = content.items
      .filter((it) => it.str && it.str.trim() !== '')
      .map((it) => ({
        str: it.str.trim(),
        x: it.transform[4],
        y: it.transform[5],
        w: it.width || it.str.length * 4.2,
        h: Math.abs(it.transform[3]) || 8,
      }));

    const sortedForLines = [...items].sort((a, b) => (Math.abs(b.y - a.y) > 3.2 ? b.y - a.y : a.x - b.x));
    const lines = [];
    let currentLine = [];
    let lastY = null;
    for (const it of sortedForLines) {
      if (lastY === null || Math.abs(it.y - lastY) <= 3.2) {
        currentLine.push(it);
      } else {
        lines.push(currentLine);
        currentLine = [it];
      }
      lastY = it.y;
    }
    if (currentLine.length) lines.push(currentLine);

    const structuredLines = lines.map((lineItems) => {
      lineItems.sort((a, b) => a.x - b.x);
      const avgY = lineItems.reduce((s, it) => s + it.y, 0) / lineItems.length;
      let lineStr = '';
      let prevEnd = null;
      for (const it of lineItems) {
        if (prevEnd !== null) {
          const gap = it.x - prevEnd;
          if (gap > 12) lineStr += ' | ';
          else if (gap > 2.0) lineStr += ' ';
        }
        lineStr += it.str;
        prevEnd = it.x + it.w;
      }
      return { y: avgY, items: lineItems, text: lineStr.trim() };
    });

    pagesData.push({ pageIndex: p - 1, items, lines: structuredLines });
    fullText += structuredLines.map((l) => l.text).join('\n') + '\n';
  }

  return parseStructuredPDFPages(pagesData, fullText, file.name);
}

async function parseSpreadsheetFile(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: 'array' });
  const sheet = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { defval: '' });
  if (!rows.length) return { records: [], detectedColumns: [], metadata: {}, ocrFixes: 0 };

  const cols = Object.keys(rows[0]).filter((c) => !c.startsWith('__EMPTY'));
  const findCol = (patterns) => cols.find((c) => patterns.some((p) => p.test(c))) || '';

  const jobCol = findCol([/job/i, /order\s*no/i]);
  const styleCol = findCol([/style/i]);
  const poCol = findCol([/\bpo\b/i, /purchase/i]);
  const groupCol = findCol([/group/i, /category/i, /item\s*type/i]);
  const descCol = findCol([/desc/i, /item\s*name/i, /trim/i, /particular/i]);
  const colorCol = findCol([/item\s*col/i, /my\s*col/i, /^colou?r$/i]);
  const gmtsColorCol = findCol([/gmts\s*col/i, /garment\s*col/i]);
  const qtyCol = findCol([/qnty/i, /qty/i, /quantity/i, /wo\s*qty/i]);
  const uomCol = findCol([/uom/i, /unit/i, /base/i]);
  const rateCol = findCol([/rate/i, /price/i]);
  const amountCol = findCol([/amount/i, /total/i]);
  const remarksCol = findCol([/remark/i, /note/i]);

  const records = rows
    .filter((r) => {
      const descVal = String(r[descCol] || '').trim();
      const qtyVal = parseFloat(String(r[qtyCol] || '0').replace(/,/g, ''));
      return descVal !== '' || (!Number.isNaN(qtyVal) && qtyVal > 0);
    })
    .map((r) => {
      const qty = parseFloat(String(r[qtyCol] || '0').replace(/,/g, '')) || 0;
      const rate = parseFloat(String(r[rateCol] || '0').replace(/,/g, '')) || 0;
      const amt = amountCol
        ? parseFloat(String(r[amountCol] || '0').replace(/,/g, '')) || Number((qty * rate).toFixed(4))
        : Number((qty * rate).toFixed(4));
      const rawDescStr = String(r[descCol] || '').trim();
      const itemGrpStr = String(r[groupCol] || 'Elastic').trim();
      const rawColorStr = String(r[colorCol] || '').trim().toUpperCase() || extractColorFromText(rawDescStr);
      return {
        ...r,
        'Job NO': String(r[jobCol] || '').trim(),
        'Style NO': String(r[styleCol] || '').trim(),
        'PO No': String(r[poCol] || r[styleCol] || '').trim(),
        'Item Group': itemGrpStr,
        'Raw Description': rawDescStr,
        'Item Description': formatStandardItemDescription(rawDescStr, itemGrpStr),
        'Item Color': rawColorStr,
        'Gmts Color': String(r[gmtsColorCol] || '').trim(),
        'Qnty': qty,
        'UOM': String(r[uomCol] || 'Yds').trim(),
        'Rate': rate,
        'Amount': amt,
        'Remarks': String(r[remarksCol] || '').trim(),
      };
    });

  const totalAmt = records.reduce((s, r) => s + (Number(r['Amount']) || 0), 0);

  return {
    sourceFile: file.name,
    detectedColumns: Array.from(
      new Set([
        'Job NO', 'Style NO', 'PO No', 'Item Group', 'Item Description',
        'Item Color', 'Gmts Color', 'Qnty', 'UOM', 'Rate', 'Remarks', ...cols,
      ])
    ),
    records,
    metadata: {
      bookingNo: file.name.replace(/\.[^.]+$/, ''),
      bookingDate: new Date().toISOString().slice(0, 10),
      deliveryDate: '',
      customer: 'Crosswear Industries Ltd.',
      buyer: '',
      merchant: '',
      remarks: '',
      bookingType: records.some((r) => r['Gmts Color']) ? 'Contrast Color' : 'Spreadsheet Import',
      currency: 'USD',
      buyerTotalAmount: Number(totalAmt.toFixed(2)),
    },
    ocrFixes: 0,
  };
}

function createInitialMappingRules() {
  const rules = {};
  SHEET1_FIELD_KEYS.forEach((k) => {
    rules[k] = { mode: 'empty', value: '' };
  });
  rules['SampleNo'] = { mode: 'auto_sample', value: '' };
  rules['KeyEntry1'] = { mode: 'col', value: 'Style NO' };
  rules['KeyEntry2'] = { mode: 'col', value: 'Item Color' };
  rules['KeyEntry3'] = { mode: 'col', value: 'PO No' };
  rules['KeyEntry5'] = { mode: 'col', value: 'Job NO' };
  rules['KeyEntry9'] = { mode: 'col', value: 'Item Description' };
  rules['BreakDownQTY'] = { mode: 'col', value: 'Qnty' };
  rules['Base'] = { mode: 'col', value: 'UOM' };
  rules['Price'] = { mode: 'col', value: 'Rate' };
  rules['PriceUnit'] = { mode: 'col', value: 'UOM' };
  return rules;
}

function buildSmartMappingRules(detectedColumns, rawRecords) {
  const find = (reList) => detectedColumns.find((c) => reList.some((r) => r.test(c))) || '';
  const styleCol = find([/style/i]);
  const colorCol = find([/item\s*col/i, /my\s*col/i, /^colou?r$/i]);
  const poCol = find([/\bpo\b/i]);
  const jobCol = find([/job/i]);
  const descCol = find([/^item\s*desc/i, /desc/i, /item\s*name/i, /particular/i]);
  const qtyCol = find([/qnty/i, /qty/i]);
  const uomCol = find([/uom/i, /unit/i]);
  const rateCol = find([/rate/i, /price/i]);

  const hasItemColor = rawRecords.some((r) => String(r[colorCol] || '').trim() !== '');
  const rules = {};
  SHEET1_FIELD_KEYS.forEach((k) => {
    rules[k] = { mode: 'empty', value: '' };
  });
  rules['SampleNo'] = { mode: 'auto_sample', value: '' };
  if (styleCol) rules['KeyEntry1'] = { mode: 'col', value: styleCol };
  if (colorCol && hasItemColor) rules['KeyEntry2'] = { mode: 'col', value: colorCol };
  if (poCol) rules['KeyEntry3'] = { mode: 'col', value: poCol };
  if (jobCol) rules['KeyEntry5'] = { mode: 'col', value: jobCol };
  if (descCol) rules['KeyEntry9'] = { mode: 'col', value: descCol };
  if (qtyCol) rules['BreakDownQTY'] = { mode: 'col', value: qtyCol };
  if (uomCol) {
    rules['Base'] = { mode: 'col', value: uomCol };
    rules['PriceUnit'] = { mode: 'col', value: uomCol };
  }
  if (rateCol) rules['Price'] = { mode: 'col', value: rateCol };
  return rules;
}

function polishRecordsPipeline(records, standardizeDesc, specSuggest) {
  const freq = {};
  let missing = 0;
  records.forEach((r) => {
    const raw = r['Raw Description'] || r['Item Description'] || '';
    if (!/elastic/i.test(raw + ' ' + (r['Item Group'] || ''))) return;
    const sp = extractMeasurements(raw).spec;
    if (sp) freq[sp] = (freq[sp] || 0) + 1;
    else missing++;
  });
  const topEntry = Object.entries(freq).sort((a, b) => b[1] - a[1])[0];
  const top = topEntry ? topEntry[0] : '';
  const topCount = topEntry ? topEntry[1] : 0;
  const nextValue = !specSuggest.value || !specSuggest.userEdited ? top : specSuggest.value;
  const fallbackSpec = specSuggest.on ? nextValue : '';

  const nextSpecSuggest = {
    ...specSuggest,
    top,
    topCount,
    missing,
    value: nextValue,
  };

  const polished = records.map((rec) => {
    const copy = { ...rec };
    if (!copy['Raw Description']) {
      copy['Raw Description'] = copy['Item Description'] || '';
    }
    if (!String(copy['Item Color'] || '').trim()) {
      const extracted = extractColorFromText(copy['Raw Description']);
      if (extracted) copy['Item Color'] = extracted;
    } else {
      copy['Item Color'] = String(copy['Item Color']).trim().toUpperCase();
    }

    const rawBase = copy['Raw Description'] || copy['Item Description'] || '';
    const meas = extractMeasurements(rawBase);
    copy._specGuess = false;
    if (fallbackSpec && !meas.spec && /elastic/i.test(rawBase + ' ' + (copy['Item Group'] || ''))) {
      copy._specGuess = true;
      meas.spec = fallbackSpec;
      meas.summary = [meas.width ? `${meas.width} ${meas.unit}`.trim() : '', fallbackSpec].filter(Boolean).join(' | ');
    }
    copy._meas = meas;
    copy['Item Description'] = standardizeDesc
      ? formatStandardItemDescription(rawBase, copy['Item Group'] || 'Elastic', fallbackSpec)
      : rawBase;
    return copy;
  });

  return { records: polished, specSuggest: nextSpecSuggest };
}

function getMappedFieldLabel(keyEntryField, mappingRules) {
  const rule = mappingRules[keyEntryField];
  if (!rule || rule.mode === 'empty') return '';
  if (rule.mode === 'col') {
    if (rule.value === 'Item Color') return 'My Color (Item Color)';
    if (rule.value === 'Item Description') return 'My Description';
    return rule.value;
  }
  if (rule.mode === 'meas' || rule.mode === 'meta') return rule.value;
  if (rule.mode === 'static') return rule.value;
  if (rule.mode === 'formula') return 'Composite';
  return '';
}

function resolveFormula(formula, rec, metadata) {
  return String(formula || '').replace(/\{([^}]+)\}/g, (_, token) => {
    const key = token.trim();
    if (key in rec) return rec[key] ?? '';
    if (rec._meas && key in rec._meas) return rec._meas[key] ?? '';
    if (key in metadata) return metadata[key] ?? '';
    return '';
  });
}

function transformRawToSheets(rawRecords, mappingRules, sampleConfig, catalog, metadata) {
  const sanitizedRules = { ...mappingRules };
  Object.keys(sanitizedRules).forEach((k) => {
    const r = sanitizedRules[k];
    if (r && r.mode === 'col' && /gmts|garment/i.test(String(r.value))) {
      sanitizedRules[k] = { mode: 'empty', value: '' };
    }
    if (r && r.mode === 'formula' && /\{[^}]*(gmts|garment)[^}]*\}/i.test(String(r.value))) {
      sanitizedRules[k] = {
        ...r,
        value: String(r.value).replace(/\s*\(?\{[^}]*(gmts|garment)[^}]*\}\)?/gi, '').trim(),
      };
    }
  });

  const sampleMap = new Map();
  let nextSeq = Number(sampleConfig.startNum) || 1390;

  catalog.forEach((item) => {
    const key = getCanonicalItemColorKey(item.desc, item.color || '');
    sampleMap.set(key, item.sampleNo);
  });

  const getOrAssignSampleNo = (rec) => {
    if (rec._manualSampleNo) return rec._manualSampleNo;
    const desc = rec['Item Description'] || '';
    const color = rec['Item Color'] || '';
    const key = getCanonicalItemColorKey(desc, color, rec._meas);
    if (sampleMap.has(key)) return sampleMap.get(key);

    let prefix = sampleConfig.prefix || 'ELA';
    if (sampleConfig.prefixMode === 'group') {
      const grp = String(rec['Item Group'] || 'TRM').replace(/[^A-Za-z]/g, '').toUpperCase();
      prefix = (grp.slice(0, 3) || 'TRM').padEnd(3, 'X');
    }
    const pad = Number(sampleConfig.padLength) || 6;
    let candidate;
    const usedNos = new Set(sampleMap.values());
    do {
      candidate = `${prefix}${String(nextSeq).padStart(pad, '0')}`;
      nextSeq++;
    } while (usedNos.has(candidate));

    sampleMap.set(key, candidate);
    return candidate;
  };

  const sheet1Rows = rawRecords.map((rec, idx) => {
    const row = { _rawIdx: idx };
    SHEET1_FIELD_KEYS.forEach((field) => {
      const rule = sanitizedRules[field] || { mode: 'empty', value: '' };
      let val = '';

      if (rule.mode === 'empty') {
        val = '';
      } else if (rule.mode === 'auto_sample') {
        val = getOrAssignSampleNo(rec);
      } else if (rule.mode === 'col') {
        val = rec[rule.value] ?? '';
      } else if (rule.mode === 'meas') {
        val = rec._meas ? rec._meas[rule.value] ?? '' : '';
      } else if (rule.mode === 'meta') {
        val = metadata[rule.value] ?? '';
      } else if (rule.mode === 'static') {
        val = rule.value;
      } else if (rule.mode === 'formula') {
        val = resolveFormula(rule.value, rec, metadata);
      }

      if (field === 'BreakDownQTY' || field === 'Price') {
        const num = parseFloat(String(val).replace(/,/g, ''));
        val = Number.isNaN(num) ? 0 : num;
      } else if (field === 'Base') {
        val = normalizeBaseUOM(val || 'yard');
      } else if (field === 'PriceUnit') {
        const baseUnit = normalizeBaseUOM(val || 'yard');
        val = baseUnit.startsWith('/') ? baseUnit : `/${baseUnit}`;
      }

      row[field] = val;
    });

    row._amount = Number(((Number(row['BreakDownQTY']) || 0) * (Number(row['Price']) || 0)).toFixed(4));
    return row;
  });

  const masterMap = new Map();
  sheet1Rows.forEach((r) => {
    const sNo = r['SampleNo'] || 'UNASSIGNED';
    if (!masterMap.has(sNo)) {
      const raw = rawRecords[r._rawIdx] || {};
      const meas = raw._meas || extractMeasurements(r['KeyEntry9'] || raw['Item Description'] || '');
      masterMap.set(sNo, {
        _sampleNo: sNo,
        _myColor: raw['Item Color'] || '',
        CompanyName: r['CompanyName'] || '',
        CustomerName: r['CustomerName'] || '',
        BuyerName: r['BuyerName'] || '',
        BrandName: r['BrandName'] || '',
        ProductCategoryName: r['ProductCategoryName'] || raw['Item Group'] || '',
        ProductSubCategoryName: r['ProductSubCategoryName'] || '',
        CustomerReferenceNo: r['CustomerReferenceNo'] || '',
        SampleName: r['SampleName'] || r['KeyEntry9'] || raw['Item Description'] || sNo,
        Length: meas.length || '',
        Height: meas.height || '',
        Width: meas.width || '',
        MesurmentUnit: meas.unit || '',
        KeyEntryName1: getMappedFieldLabel('KeyEntry1', sanitizedRules),
        KeyEntryName2: getMappedFieldLabel('KeyEntry2', sanitizedRules),
        KeyEntryName3: getMappedFieldLabel('KeyEntry3', sanitizedRules),
        KeyEntryName4: getMappedFieldLabel('KeyEntry4', sanitizedRules),
        KeyEntryName5: getMappedFieldLabel('KeyEntry5', sanitizedRules),
        KeyEntryName6: getMappedFieldLabel('KeyEntry6', sanitizedRules),
        KeyEntryName7: getMappedFieldLabel('KeyEntry7', sanitizedRules),
        KeyEntryName8: getMappedFieldLabel('KeyEntry8', sanitizedRules),
        KeyEntryName9: getMappedFieldLabel('KeyEntry9', sanitizedRules),
      });
    }
  });

  return { sheet1Rows, sheet2Rows: Array.from(masterMap.values()) };
}

// =========================================================================
// 3. MAIN REACT COMPONENT
// =========================================================================
export default function CrosswearTrimFlowTool() {
  const [sheet1Headers, setSheet1Headers] = useState(() => [...DEFAULT_SHEET1_HEADERS]);
  const [sheet2Headers, setSheet2Headers] = useState(() => [...DEFAULT_SHEET2_HEADERS]);
  const [rawRecords, setRawRecords] = useState([]);
  const [detectedColumns, setDetectedColumns] = useState([]);
  const [sourceFiles, setSourceFiles] = useState([]);
  const [metadata, setMetadata] = useState({
    bookingNo: '',
    bookingDate: '',
    deliveryDate: '',
    customer: '',
    buyer: '',
    merchant: '',
    remarks: '',
    bookingType: '',
    currency: 'USD',
    buyerTotalAmount: null,
  });
  const [ocrFixes, setOcrFixes] = useState(0);
  const [mappingRules, setMappingRules] = useState(createInitialMappingRules);
  const [sampleConfig, setSampleConfig] = useState({
    prefixMode: 'fixed',
    prefix: 'ELA',
    startNum: 1390,
    padLength: 6,
  });
  const [catalog, setCatalog] = useState(() => {
    try {
      const saved = localStorage.getItem('trimflow_sample_catalog_v4');
      return saved ? JSON.parse(saved) : [];
    } catch {
      return [];
    }
  });
  const [customPresets, setCustomPresets] = useState(() => {
    try {
      const saved = localStorage.getItem('trimflow_custom_presets_v1');
      return saved ? JSON.parse(saved) : {};
    } catch {
      return {};
    }
  });
  const [activePreset, setActivePreset] = useState('auto-dynamic');
  const [sheet2Edits, setSheet2Edits] = useState({});
  const [selectedRowIndices, setSelectedRowIndices] = useState(() => new Set());
  const [columnView, setColumnView] = useState('compact');
  const [sortCol, setSortCol] = useState(null);
  const [sortAsc, setSortAsc] = useState(true);
  const [includeBlankRow2, setIncludeBlankRow2] = useState(true);
  const [populateSheet2, setPopulateSheet2] = useState(true);
  const [standardizeDesc] = useState(true);
  const [specSuggest, setSpecSuggest] = useState({
    on: true,
    value: '',
    top: '',
    topCount: 0,
    missing: 0,
    userEdited: false,
  });

  // UI & Filter States
  const [activeTab, setActiveTab] = useState('sheet1');
  const [inputSummaryView, setInputSummaryView] = useState('job');
  const [inputSummaryLayout, setInputSummaryLayout] = useState('cards');
  const [appendMode, setAppendMode] = useState(false);
  const [dragOver, setDragOver] = useState(false);
  const [gridSearch, setGridSearch] = useState('');
  const [filterSample, setFilterSample] = useState('');
  const [filterColor, setFilterColor] = useState('');
  const [batchBarOpen, setBatchBarOpen] = useState(false);
  const [batchTargetField, setBatchTargetField] = useState('Item Color');
  const [batchFindVal, setBatchFindVal] = useState('');
  const [batchReplaceVal, setBatchReplaceVal] = useState('');
  const [batchSelectedOnly, setBatchSelectedOnly] = useState(false);
  const [bulkSampleNoInput, setBulkSampleNoInput] = useState('');
  const [mappingDrawerOpen, setMappingDrawerOpen] = useState(false);
  const [newPresetName, setNewPresetName] = useState('');
  const [pasteModalOpen, setPasteModalOpen] = useState(false);
  const [pasteText, setPasteText] = useState('');
  const [toasts, setToasts] = useState([]);

  // History Stack (Undo/Redo)
  const [pastHistory, setPastHistory] = useState([]);
  const [futureHistory, setFutureHistory] = useState([]);

  const buyerFileInputRef = useRef(null);
  const outputSectionRef = useRef(null);

  const showToast = useCallback((message, type = 'info') => {
    const id = Date.now() + Math.random();
    setToasts((prev) => [...prev, { id, message, type }]);
    setTimeout(() => {
      setToasts((prev) => prev.filter((t) => t.id !== id));
    }, 3600);
  }, []);

  const pushHistory = useCallback(() => {
    const snap = JSON.stringify({
      rawRecords,
      detectedColumns,
      sourceFiles,
      metadata,
      mappingRules,
      sampleConfig,
      ocrFixes,
    });
    setPastHistory((prev) => {
      if (prev[prev.length - 1] === snap) return prev;
      return [...prev.slice(-29), snap];
    });
    setFutureHistory([]);
  }, [rawRecords, detectedColumns, sourceFiles, metadata, mappingRules, sampleConfig, ocrFixes]);

  const handleUndo = useCallback(() => {
    if (!pastHistory.length) return;
    const current = JSON.stringify({
      rawRecords,
      detectedColumns,
      sourceFiles,
      metadata,
      mappingRules,
      sampleConfig,
      ocrFixes,
    });
    const prevSnap = JSON.parse(pastHistory[pastHistory.length - 1]);
    setPastHistory((prev) => prev.slice(0, -1));
    setFutureHistory((prev) => [...prev, current]);
    setRawRecords(prevSnap.rawRecords);
    setDetectedColumns(prevSnap.detectedColumns);
    setSourceFiles(prevSnap.sourceFiles);
    setMetadata(prevSnap.metadata);
    setMappingRules(prevSnap.mappingRules);
    setSampleConfig(prevSnap.sampleConfig);
    setOcrFixes(prevSnap.ocrFixes);
    setSelectedRowIndices(new Set());
    showToast('Undid last change.', 'info');
  }, [pastHistory, rawRecords, detectedColumns, sourceFiles, metadata, mappingRules, sampleConfig, ocrFixes, showToast]);

  const handleRedo = useCallback(() => {
    if (!futureHistory.length) return;
    const current = JSON.stringify({
      rawRecords,
      detectedColumns,
      sourceFiles,
      metadata,
      mappingRules,
      sampleConfig,
      ocrFixes,
    });
    const nextSnap = JSON.parse(futureHistory[futureHistory.length - 1]);
    setFutureHistory((prev) => prev.slice(0, -1));
    setPastHistory((prev) => [...prev, current]);
    setRawRecords(nextSnap.rawRecords);
    setDetectedColumns(nextSnap.detectedColumns);
    setSourceFiles(nextSnap.sourceFiles);
    setMetadata(nextSnap.metadata);
    setMappingRules(nextSnap.mappingRules);
    setSampleConfig(nextSnap.sampleConfig);
    setOcrFixes(nextSnap.ocrFixes);
    setSelectedRowIndices(new Set());
    showToast('Redid change.', 'info');
  }, [futureHistory, rawRecords, detectedColumns, sourceFiles, metadata, mappingRules, sampleConfig, ocrFixes, showToast]);

  useEffect(() => {
    const onKeyDown = (e) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z' && !e.shiftKey) {
        if (!e.target?.isContentEditable && e.target?.tagName !== 'INPUT' && e.target?.tagName !== 'TEXTAREA') {
          e.preventDefault();
          handleUndo();
        }
      } else if ((e.ctrlKey || e.metaKey) && (e.key.toLowerCase() === 'y' || (e.key.toLowerCase() === 'z' && e.shiftKey))) {
        if (!e.target?.isContentEditable && e.target?.tagName !== 'INPUT' && e.target?.tagName !== 'TEXTAREA') {
          e.preventDefault();
          handleRedo();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [handleUndo, handleRedo]);

  // Derived Sheet1 & Sheet2
  const { sheet1Rows, sheet2Rows } = useMemo(() => {
    const { sheet1Rows: s1, sheet2Rows: s2 } = transformRawToSheets(
      rawRecords,
      mappingRules,
      sampleConfig,
      catalog,
      metadata
    );
    const mergedS2 = s2.map((row) => ({
      ...row,
      ...(sheet2Edits[row._sampleNo] || {}),
    }));
    return { sheet1Rows: s1, sheet2Rows: mergedS2 };
  }, [rawRecords, mappingRules, sampleConfig, catalog, metadata, sheet2Edits]);

  // Sync catalog helper
  const syncSamplesToCatalog = useCallback(
    (s1Rows, recs, silent = false) => {
      setCatalog((prevCat) => {
        const nextCat = [...prevCat];
        let added = 0;
        s1Rows.forEach((r) => {
          const raw = recs[r._rawIdx] || {};
          const sNo = r['SampleNo'];
          const desc = r['KeyEntry9'] || raw['Item Description'] || '';
          const color = raw['Item Color'] || '';
          const price = Number(r['Price']) || 0;
          if (!sNo || !desc) return;

          const normKey = getCanonicalItemColorKey(desc, color);
          const existingIdx = nextCat.findIndex(
            (c) => getCanonicalItemColorKey(c.desc, c.color || '') === normKey
          );
          const entry = {
            sampleNo: sNo,
            desc,
            color,
            meas: extractMeasurements(desc).summary,
            price,
          };
          if (existingIdx >= 0) {
            nextCat[existingIdx] = entry;
          } else {
            nextCat.push(entry);
            added++;
          }
        });
        try {
          localStorage.setItem('trimflow_sample_catalog_v4', JSON.stringify(nextCat));
        } catch {}
        if (!silent) {
          showToast(`Saved SampleNos & Prices to Catalog (${added} new).`, 'success');
        }
        return nextCat;
      });
    },
    [showToast]
  );

  // Ingestion Handler
  const ingestParsedDataset = useCallback(
    (parsedList, shouldAppend) => {
      pushHistory();
      let newRecords = [];
      const detectedColsSet = new Set(shouldAppend ? detectedColumns : []);
      const combinedMetadata = shouldAppend
        ? { ...metadata }
        : {
            bookingNo: '',
            bookingDate: '',
            deliveryDate: '',
            customer: '',
            buyer: '',
            merchant: '',
            remarks: '',
            bookingType: '',
            currency: 'USD',
            buyerTotalAmount: null,
          };
      let totalOcrFixes = shouldAppend ? ocrFixes : 0;
      const loadedFileNames = shouldAppend ? [...sourceFiles] : [];

      for (const parsed of parsedList) {
        if (parsed && parsed.records.length > 0) {
          const tagged = parsed.records.map((r) => ({
            ...r,
            _sourceFile: parsed.sourceFile,
          }));
          newRecords.push(...tagged);
          parsed.detectedColumns.forEach((c) => detectedColsSet.add(c));
          if (!loadedFileNames.includes(parsed.sourceFile)) {
            loadedFileNames.push(parsed.sourceFile);
          }
          totalOcrFixes += parsed.ocrFixes || 0;

          if (parsed.metadata) {
            Object.keys(parsed.metadata).forEach((mk) => {
              if (parsed.metadata[mk] !== null && parsed.metadata[mk] !== '') {
                if (mk === 'buyerTotalAmount' && shouldAppend && combinedMetadata.buyerTotalAmount) {
                  combinedMetadata.buyerTotalAmount = Number(
                    (combinedMetadata.buyerTotalAmount + parsed.metadata.buyerTotalAmount).toFixed(2)
                  );
                } else {
                  combinedMetadata[mk] = parsed.metadata[mk];
                }
              }
            });
          }
        }
      }

      if (newRecords.length === 0) return false;

      const mergedRecords = shouldAppend ? [...rawRecords, ...newRecords] : newRecords;
      const { records: polished, specSuggest: nextSpecSuggest } = polishRecordsPipeline(
        mergedRecords,
        standardizeDesc,
        specSuggest
      );
      const mergedCols = Array.from(detectedColsSet);
      const smartRules = buildSmartMappingRules(mergedCols, polished);

      setRawRecords(polished);
      setDetectedColumns(mergedCols);
      setMetadata(combinedMetadata);
      setOcrFixes(totalOcrFixes);
      setSourceFiles(loadedFileNames);
      setSelectedRowIndices(new Set());
      setSpecSuggest(nextSpecSuggest);
      setMappingRules(smartRules);
      setActivePreset('auto-dynamic');

      const { sheet1Rows: previewS1 } = transformRawToSheets(
        polished,
        smartRules,
        sampleConfig,
        catalog,
        combinedMetadata
      );
      syncSamplesToCatalog(previewS1, polished, true);
      return true;
    },
    [
      pushHistory,
      detectedColumns,
      metadata,
      ocrFixes,
      sourceFiles,
      rawRecords,
      standardizeDesc,
      specSuggest,
      sampleConfig,
      catalog,
      syncSamplesToCatalog,
    ]
  );

  const handleFileUpload = async (fileList) => {
    const files = Array.from(fileList || []);
    if (!files.length) return;
    const parsedBatch = [];

    for (const file of files) {
      const ext = file.name.split('.').pop().toLowerCase();
      try {
        let parsed;
        if (ext === 'pdf') {
          parsed = await parsePDFFile(file);
        } else if (['xlsx', 'xls', 'csv'].includes(ext)) {
          parsed = await parseSpreadsheetFile(file);
        } else {
          const txt = await file.text();
          parsed = parseBookingText(txt, file.name);
        }

        if (parsed && parsed.records.length > 0) {
          parsedBatch.push(parsed);
        } else {
          showToast(`No line items detected in "${file.name}". Try Paste Text if scanned.`, 'warning');
        }
      } catch (err) {
        showToast(`Error parsing ${file.name}: ${err.message}`, 'error');
      }
    }

    if (parsedBatch.length > 0) {
      const totalLines = parsedBatch.reduce((acc, p) => acc + p.records.length, 0);
      ingestParsedDataset(parsedBatch, appendMode);
      showToast(`Parsed ${totalLines} lines across ${parsedBatch.length} file(s).`, 'success');
    }
  };

  const handleGTemplateUpload = async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const s1 = wb.Sheets[wb.SheetNames[0]];
      const s1Rows = XLSX.utils.sheet_to_json(s1, { header: 1 });
      if (s1Rows[0] && s1Rows[0].length >= 10) {
        setSheet1Headers(s1Rows[0].map((h) => String(h || '').trim()));
      }
      if (wb.SheetNames[1]) {
        const s2 = wb.Sheets[wb.SheetNames[1]];
        const s2Rows = XLSX.utils.sheet_to_json(s2, { header: 1 });
        if (s2Rows[0] && s2Rows[0].length >= 10) {
          setSheet2Headers(s2Rows[0].map((h) => String(h || '').trim()));
        }
      }
      showToast(`Loaded custom G-Format template from "${file.name}".`, 'success');
    } catch (err) {
      showToast(`Failed to read template: ${err.message}`, 'error');
    }
    e.target.value = '';
  };

  // Demo Datasets
  const loadBarakahSample = () => {
    const rawText = `
Crosswear Industries Ltd.
260/1, Baupara, Holding-Ashulia-1341, Savar, Dhaka, Bangladesh
Multiple Job Wise Trim Booking
Booking No: CIL-TB-26-00926
Booking Date: 21-03-2026
Buyer: Barakah Sourcing Ltd
Delivery Date: 25-04-2026
Dealing Merchant: Mr. Tanvir
Remarks: H200315211-002
Currency: USD

Contrast Color ( Job NO : CIL-26-00321 ) Style NO : 271KMB620S802 Int Ref : Po Qty. : 7,260
Po No : 271KMB620S-02 LC/SC :
1 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | Black | 3,157.00 | Yds | 0.026 | 82.08
2 | Elastic | Soft Elastic 0.8cm 450 DNR | WHITE | Black | 1,683.00 | Yds | 0.008 | 13.46
3 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | Grey | 1,355.00 | Yds | 0.026 | 35.23
4 | Elastic | Soft Elastic 0.8cm 450 DNR | WHITE | Grey | 723.00 | Yds | 0.008 | 5.78
5 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | Light Pink | 1,355.00 | Yds | 0.026 | 35.23
6 | Elastic | Soft Elastic 0.8cm 450 DNR | WHITE | Light Pink | 723.00 | Yds | 0.008 | 5.78
7 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | Red | 1,355.00 | Yds | 0.026 | 35.23
8 | Elastic | Soft Elastic 0.8cm 450 DNR | WHITE | Red | 723.00 | Yds | 0.008 | 5.78
9 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | Navy | 3,157.00 | Yds | 0.026 | 82.08
10 | Elastic | Soft Elastic 0.8cm 450 DNR | WHITE | Navy | 1,683.00 | Yds | 0.008 | 13.46

Contrast Color ( Job NO : CIL-26-00322 ) Style NO : 271KMB620S-03 Int Ref : Po Qty. : 3,420
Po No : 271KMB620S-03 LC/SC :
11 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | White | 2,000.00 | Yds | 0.026 | 52.00
12 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | Black | 2,000.00 | Yds | 0.026 | 52.00
13 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | Navy | 1,383.00 | Yds | 0.026 | 35.96

Contrast Color ( Job NO : CIL-26-00323 ) Style NO : 271KMB620S-04 Int Ref : Po Qty. : 2,020
Po No : 271KMB620S-04 LC/SC :
14 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | White | 2,367.00 | Yds | 0.026 | 61.54
15 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | Black | 817.00 | Yds | 0.026 | 21.24

Contrast Color ( Job NO : CIL-26-00324 ) Style NO : 271KMB620S-01 Int Ref : Po Qty. : 3,300
Po No : 271KMB620S-01 LC/SC :
16 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | White | 2,000.00 | Yds | 0.026 | 52.00
17 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | Navy | 3,195.00 | Yds | 0.026 | 83.07

Total Booking Amount 671.92
***CIL-26-00321_271KMB620S-02,271KMB620S-03,271KMB620S-04,271KMB620S-01***
    `;
    const parsed = parseBookingText(rawText, '26-00926_Barakah_Sourcing.pdf');
    ingestParsedDataset([parsed], false);
    showToast('Loaded Barakah Contrast PDF (17 rows, 2 unique items).', 'success');
  };

  const loadOVSSample = () => {
    const rawText = `
Crosswear Industries Ltd.
Multiple Job Wise Trim Booking
Booking No: CIL-TB-26-01028
Booking Date: 31-03-2026
Buyer: OVS S.p.A.
Delivery Date: 12-05-2026
Dealing Merchant: Mr. Rafiq
Remarks: OVS-SS26-884
Currency: USD

NO sensitive ( Job NO : CIL-26-00349 ) Style NO : 3013711 Int Ref : Po Qty. : 2,520
Po No : 3013711 LC/SC :
1 | Elastic | Soft Elastic 1.6cm 450 DNR | WHITE | | 2,067.00 | Yds | 0.016 | 33.07

NO sensitive ( Job NO : CIL-26-00350 ) Style NO : 3013726 Int Ref : Po Qty. : 1,800
Po No : 3013726 LC/SC :
2 | Elastic | Soft Elastic 1.6cm 450 DNR | WHITE | | 1,477.00 | Yds | 0.016 | 23.63

NO sensitive ( Job NO : CIL-26-00352 ) Style NO : 3013825 Int Ref : Po Qty. : 1,260
Po No : 3013825 LC/SC :
3 | Elastic | Soft Elastic 2.6cm 450 DNR | WHITE | | 1,034.00 | Yds | 0.026 | 26.88

NO sensitive ( Job NO : CIL-26-00353 ) Style NO : 3013831 Int Ref : Po Qty. : 1,440
Po No : 3013831 LC/SC :
4 | Elastic | Soft Elastic 1.6cm 450 DNR | WHITE | | 1,181.00 | Yds | 0.016 | 18.90

NO sensitive ( Job NO : CIL-26-00354 ) Style NO : 3013845 Int Ref : Po Qty. : 1,620
Po No : 3013845 LC/SC :
5 | Elastic | Soft Elastic 3.5cm 450 DNR | WHITE | | 1,329.00 | Yds | 0.035 | 46.52

NO sensitive ( Job NO : CIL-26-00355 ) Style NO : 3013850 Int Ref : Po Qty. : 900
Po No : 3013850 LC/SC :
6 | Elastic | Soft Elastic 3.5cm 450 DNR | WHITE | | 739.00 | Yds | 0.035 | 25.87

NO sensitive ( Job NO : CIL-26-00356 ) Style NO : 3013862 Int Ref : Po Qty. : 2,160
Po No : 3013862 LC/SC :
7 | Elastic | Soft Elastic 3.5cm 450 DNR | WHITE | | 1,772.00 | Yds | 0.035 | 62.02

NO sensitive ( Job NO : CIL-26-00357 ) Style NO : 3013865 Int Ref : Po Qty. : 1,080
Po No : 3013865 LC/SC :
8 | Elastic | Soft Elastic 1.6cm 450 DNR | WHITE | | 886.00 | Yds | 0.016 | 14.18

Total Booking Amount 251.07
    `;
    const parsed = parseBookingText(rawText, '26-01028_OVS_Elastic.pdf');
    ingestParsedDataset([parsed], false);
    showToast('Loaded OVS Elastic PDF (8 rows, 3 unique items).', 'success');
  };

  const loadMultiTrimSample = () => {
    const sampleRecords = [
      { 'Job NO': 'CIL-26-00410', 'Style NO': 'HM-99201', 'PO No': 'PO-77410', 'Item Group': 'Elastic', 'Raw Description': 'Elastic 5mm 600 DNR - WHITE', 'Item Color': 'WHITE', 'Gmts Color': 'BLACK', 'Qnty': 5400, 'UOM': 'Yds', 'Rate': 0.012, 'Amount': 64.8, 'Remarks': 'HM-AW26' },
      { 'Job NO': 'CIL-26-00410', 'Style NO': 'HM-99201', 'PO No': 'PO-77410', 'Item Group': 'Elastic', 'Raw Description': 'Elastic 5mm 600 DNR - BLACK', 'Item Color': 'BLACK', 'Gmts Color': 'NAVY', 'Qnty': 4200, 'UOM': 'Yds', 'Rate': 0.012, 'Amount': 50.4, 'Remarks': 'HM-AW26' },
      { 'Job NO': 'CIL-26-00411', 'Style NO': 'HM-99205', 'PO No': 'PO-77415', 'Item Group': 'Drawcord', 'Raw Description': 'Cotton Drawcord 8mm Tipped - NAVY', 'Item Color': 'NAVY', 'Gmts Color': 'GREY', 'Qnty': 3100, 'UOM': 'Pcs', 'Rate': 0.045, 'Amount': 139.5, 'Remarks': 'HM-AW26' },
      { 'Job NO': 'CIL-26-00411', 'Style NO': 'HM-99205', 'PO No': 'PO-77415', 'Item Group': 'Woven Label', 'Raw Description': 'Main Woven Label 2x5cm Damask - BLACK', 'Item Color': 'BLACK', 'Gmts Color': 'ALL', 'Qnty': 6500, 'UOM': 'Pcs', 'Rate': 0.018, 'Amount': 117.0, 'Remarks': 'HM-AW26' },
    ];
    ingestParsedDataset(
      [
        {
          sourceFile: 'HM_MultiTrim_Booking.xlsx',
          detectedColumns: ['Job NO', 'Style NO', 'PO No', 'Item Group', 'Item Description', 'Raw Description', 'Item Color', 'Gmts Color', 'Qnty', 'UOM', 'Rate', 'Remarks'],
          records: sampleRecords,
          metadata: {
            bookingNo: 'CIL-TB-26-01150',
            bookingDate: '02-04-2026',
            deliveryDate: '20-05-2026',
            customer: 'Crosswear Industries Ltd.',
            buyer: 'H&M Hennes & Mauritz',
            merchant: 'Ms. Nadia',
            remarks: 'HM-AW26',
            bookingType: 'Multi-Trim Excel',
            currency: 'USD',
            buyerTotalAmount: 371.7,
          },
          ocrFixes: 0,
        },
      ],
      false
    );
    showToast('Loaded Multi-Trim Excel sample (4 lines, 4 unique items).', 'success');
  };

  const handleProcessPastedText = () => {
    const txt = pasteText.trim();
    if (!txt) {
      showToast('Paste some booking text first.', 'warning');
      return;
    }
    const parsed = parseBookingText(txt, 'Pasted_Booking.txt');
    if (parsed.records.length === 0) {
      showToast('Could not detect tabular lines in pasted text.', 'warning');
      return;
    }
    ingestParsedDataset([parsed], appendMode);
    setPasteModalOpen(false);
    setPasteText('');
    showToast(`Parsed ${parsed.records.length} lines from pasted text.`, 'success');
  };

  const handleClearWorkspace = () => {
    pushHistory();
    setRawRecords([]);
    setDetectedColumns([]);
    setSourceFiles([]);
    setSheet2Edits({});
    setSelectedRowIndices(new Set());
    setOcrFixes(0);
    setMetadata({
      bookingNo: '',
      bookingDate: '',
      deliveryDate: '',
      customer: '',
      buyer: '',
      merchant: '',
      remarks: '',
      bookingType: '',
      currency: 'USD',
      buyerTotalAmount: null,
    });
    showToast('Workspace cleared.', 'info');
  };

  // Spec Suggestion Handlers
  const applySpecSuggestionUpdate = (nextSuggest) => {
    setSpecSuggest(nextSuggest);
    const { records: polished } = polishRecordsPipeline(rawRecords, standardizeDesc, nextSuggest);
    setRawRecords(polished);
  };

  // Unique Master Items List
  const uniqueMasterItems = useMemo(() => {
    const groups = new Map();
    rawRecords.forEach((rec, rawIdx) => {
      const s1Row = sheet1Rows[rawIdx] || {};
      const desc = rec['Item Description'] || '';
      const color = String(rec['Item Color'] || '').toUpperCase().trim();
      const meas = rec._meas || extractMeasurements(desc);
      const key = getUniqueItemGroupKey(rec);

      if (!groups.has(key)) {
        groups.set(key, {
          key,
          measSummary: meas.summary,
          color: color || 'DEFAULT',
          desc,
          sampleNo: s1Row['SampleNo'] || '',
          price: Number(s1Row['Price'] ?? rec['Rate']) || 0,
          rawIndices: [],
          totalQty: 0,
          totalAmt: 0,
        });
      }
      const g = groups.get(key);
      g.rawIndices.push(rawIdx);
      const q = Number(s1Row['BreakDownQTY'] ?? rec['Qnty']) || 0;
      const p = Number(s1Row['Price'] ?? rec['Rate']) || 0;
      g.totalQty += q;
      g.totalAmt += q * p;
    });
    return Array.from(groups.values());
  }, [rawRecords, sheet1Rows]);

  // Input Summary Groups
  const inputSummaryData = useMemo(() => {
    const recs = rawRecords;
    const jobs = new Set(recs.map((r) => r['Job NO']).filter(Boolean));
    const styles = new Set(recs.map((r) => r['Style NO']).filter(Boolean));
    const pos = new Set(recs.map((r) => r['PO No']).filter(Boolean));
    const itemColors = new Set(recs.map((r) => r['Item Color']).filter(Boolean));
    const gmtsColors = new Set(recs.map((r) => r['Gmts Color']).filter(Boolean));
    const totalAmt = recs.reduce((s, r) => s + (Number(r['Qnty']) || 0) * (Number(r['Rate']) || 0), 0);

    let groups = [];
    if (inputSummaryView === 'job') {
      const byJob = new Map();
      recs.forEach((r, idx) => {
        const jKey = `${r['Job NO'] || 'N/A'}||${r['Style NO'] || ''}`;
        if (!byJob.has(jKey)) {
          byJob.set(jKey, {
            job: r['Job NO'] || '',
            style: r['Style NO'] || '',
            po: r['PO No'] || '',
            descs: new Set(),
            colors: new Set(),
            indices: [],
            qty: 0,
            rate: Number(r['Rate']) || 0,
            amt: 0,
          });
        }
        const g = byJob.get(jKey);
        g.indices.push(idx);
        if (r['Item Description']) g.descs.add(r['Item Description']);
        if (r['Item Color']) g.colors.add(r['Item Color']);
        g.qty += Number(r['Qnty']) || 0;
        g.amt += (Number(r['Qnty']) || 0) * (Number(r['Rate']) || 0);
      });
      groups = Array.from(byJob.values());
    } else if (inputSummaryView === 'item') {
      const byItem = new Map();
      recs.forEach((r, idx) => {
        const iKey = `${r['Item Description'] || ''}||${r['Item Color'] || ''}`;
        if (!byItem.has(iKey)) {
          const m = r._meas || extractMeasurements(r['Raw Description'] || r['Item Description']);
          byItem.set(iKey, {
            desc: r['Item Description'] || '',
            color: r['Item Color'] || '',
            meas: m.summary,
            indices: [],
            qty: 0,
            rate: Number(r['Rate']) || 0,
            amt: 0,
          });
        }
        const g = byItem.get(iKey);
        g.indices.push(idx);
        g.qty += Number(r['Qnty']) || 0;
        g.amt += (Number(r['Qnty']) || 0) * (Number(r['Rate']) || 0);
      });
      groups = Array.from(byItem.values());
    } else {
      const byFile = new Map();
      recs.forEach((r, idx) => {
        const fn = r._sourceFile || 'Uploaded File';
        if (!byFile.has(fn)) {
          byFile.set(fn, { file: fn, indices: [], jobs: new Set(), qty: 0, amt: 0 });
        }
        const g = byFile.get(fn);
        g.indices.push(idx);
        if (r['Job NO']) g.jobs.add(r['Job NO']);
        g.qty += Number(r['Qnty']) || 0;
        g.amt += (Number(r['Qnty']) || 0) * (Number(r['Rate']) || 0);
      });
      groups = Array.from(byFile.values());
    }

    return {
      lines: recs.length,
      jobsCount: jobs.size,
      stylesCount: styles.size,
      posCount: pos.size,
      colorsCount: itemColors.size,
      gmtsColorsCount: gmtsColors.size,
      totalAmt,
      groups,
    };
  }, [rawRecords, inputSummaryView]);

  // Visible Sheet1 Columns
  const visibleSheet1Columns = useMemo(() => {
    if (columnView === 'full') {
      return SHEET1_FIELD_KEYS.map((key, i) => {
        const mapped = key.startsWith('KeyEntry') ? getMappedFieldLabel(key, mappingRules) : '';
        const headerTitle = mapped ? `${sheet1Headers[i] || key} (${mapped})` : sheet1Headers[i] || key;
        return {
          key,
          label: headerTitle,
          numeric: key === 'BreakDownQTY' || key === 'Price',
        };
      });
    }

    const activeKeyEntries = [];
    for (let i = 1; i <= 9; i++) {
      const k = `KeyEntry${i}`;
      const rule = mappingRules[k];
      if (rule && rule.mode !== 'empty') {
        const mappedLabel = getMappedFieldLabel(k, mappingRules);
        activeKeyEntries.push({
          key: k,
          label: mappedLabel ? `${k} · ${mappedLabel}` : k,
          numeric: false,
        });
      }
    }
    if (activeKeyEntries.length === 0) {
      activeKeyEntries.push(
        { key: 'KeyEntry1', label: 'KeyEntry1 · Style NO', numeric: false },
        { key: 'KeyEntry2', label: 'KeyEntry2 · My Color', numeric: false },
        { key: 'KeyEntry3', label: 'KeyEntry3 · PO No', numeric: false },
        { key: 'KeyEntry5', label: 'KeyEntry5 · Job NO', numeric: false },
        { key: 'KeyEntry9', label: 'KeyEntry9 · My Description', numeric: false }
      );
    }

    return [
      { key: 'SampleNo', label: 'SampleNo', numeric: false },
      ...activeKeyEntries,
      { key: 'BreakDownQTY', label: 'BreakDownQTY', numeric: true },
      { key: 'Base', label: 'Base', numeric: false },
      { key: 'Price', label: 'Price', numeric: true },
      { key: 'PriceUnit', label: 'Unit', numeric: false },
    ];
  }, [columnView, mappingRules, sheet1Headers]);

  // Filtered & Sorted Sheet1 Rows
  const displayedSheet1List = useMemo(() => {
    const query = gridSearch.toLowerCase().trim();
    let list = sheet1Rows.map((row, idx) => ({ row, idx }));

    if (filterSample) {
      list = list.filter((item) => item.row['SampleNo'] === filterSample);
    }
    if (filterColor) {
      list = list.filter((item) => (rawRecords[item.row._rawIdx]?.['Item Color'] || '') === filterColor);
    }
    if (query) {
      list = list.filter((item) =>
        Object.values(item.row).some((v) => String(v).toLowerCase().includes(query))
      );
    }

    if (sortCol) {
      const dir = sortAsc ? 1 : -1;
      list.sort((a, b) => {
        const va = a.row[sortCol] ?? '';
        const vb = b.row[sortCol] ?? '';
        if (typeof va === 'number' && typeof vb === 'number') return (va - vb) * dir;
        return String(va).localeCompare(String(vb), undefined, { numeric: true }) * dir;
      });
    }

    return list;
  }, [sheet1Rows, rawRecords, gridSearch, filterSample, filterColor, sortCol, sortAsc]);

  // KPI Metrics
  const kpiMetrics = useMemo(() => {
    const uniqueJobs = new Set(rawRecords.map((r) => r['Job NO']).filter(Boolean));
    const uniqueColors = new Set(rawRecords.map((r) => r['Item Color']).filter(Boolean));
    const uniqueSamples = new Set(sheet1Rows.map((r) => r['SampleNo']).filter(Boolean));
    const totalQty = sheet1Rows.reduce((s, r) => s + (Number(r['BreakDownQTY']) || 0), 0);
    const totalAmt = sheet1Rows.reduce(
      (s, r) => s + (Number(r['BreakDownQTY']) || 0) * (Number(r['Price']) || 0),
      0
    );
    const bases = Array.from(new Set(sheet1Rows.map((r) => r['Base']).filter(Boolean)));
    return {
      uniqueJobsCount: uniqueJobs.size,
      uniqueColorsCount: uniqueColors.size,
      uniqueSamplesCount: uniqueSamples.size,
      totalQty,
      totalAmt,
      basesLabel: bases.join(', ') || 'yard',
    };
  }, [rawRecords, sheet1Rows]);

  // Analytics Breakdown
  const analyticsData = useMemo(() => {
    const bySample = new Map();
    sheet1Rows.forEach((r) => {
      const raw = rawRecords[r._rawIdx] || {};
      const sNo = r['SampleNo'] || 'UNASSIGNED';
      if (!bySample.has(sNo)) {
        bySample.set(sNo, {
          sampleNo: sNo,
          color: raw['Item Color'] || '—',
          desc: r['KeyEntry9'] || raw['Item Description'] || '—',
          rows: 0,
          qty: 0,
          rate: Number(r['Price']) || 0,
          amt: 0,
        });
      }
      const g = bySample.get(sNo);
      g.rows++;
      g.qty += Number(r['BreakDownQTY']) || 0;
      g.amt += (Number(r['BreakDownQTY']) || 0) * (Number(r['Price']) || 0);
    });

    const byColor = new Map();
    rawRecords.forEach((r) => {
      const c = r['Item Color'] || 'UNSPECIFIED';
      if (!byColor.has(c)) byColor.set(c, { qty: 0, amt: 0 });
      const item = byColor.get(c);
      item.qty += Number(r['Qnty']) || 0;
      item.amt += (Number(r['Qnty']) || 0) * (Number(r['Rate']) || 0);
    });

    const byJob = new Map();
    rawRecords.forEach((r) => {
      const j = r['Job NO'] || 'UNSPECIFIED';
      if (!byJob.has(j)) byJob.set(j, { qty: 0, amt: 0 });
      const item = byJob.get(j);
      item.qty += Number(r['Qnty']) || 0;
      item.amt += (Number(r['Qnty']) || 0) * (Number(r['Rate']) || 0);
    });

    return {
      sampleRows: Array.from(bySample.values()),
      colorList: Array.from(byColor.entries()),
      jobList: Array.from(byJob.entries()),
    };
  }, [sheet1Rows, rawRecords]);

  // =========================================================================
  // 4. MUTATION HANDLERS (INLINE EDITS, BATCH, MAPPING, EXPORTS)
  // =========================================================================
  const handleMetadataEdit = (field, val) => {
    pushHistory();
    setMetadata((prev) => {
      if (field === 'buyerTotalAmount') {
        const num = parseFloat(val);
        return { ...prev, buyerTotalAmount: Number.isNaN(num) ? null : num };
      }
      return { ...prev, [field]: val };
    });
  };

  const handleSummaryJobGroupEdit = (indices, field, rawVal) => {
    const val = String(rawVal || '').trim();
    if (!val || val === '—' || !indices.length) return;
    pushHistory();

    setRawRecords((prev) => {
      const next = prev.map((r) => ({ ...r }));
      if (field === 'Qnty' || field === 'Amount') {
        const num = parseFloat(val.replace(/[^0-9.-]/g, ''));
        if (!Number.isNaN(num) && num >= 0) {
          const curSumQty = indices.reduce((s, i) => s + (Number(next[i]?.['Qnty']) || 0), 0);
          const curSumAmt = indices.reduce(
            (s, i) => s + (Number(next[i]?.['Qnty']) || 0) * (Number(next[i]?.['Rate']) || 0),
            0
          );
          indices.forEach((idx) => {
            const rec = next[idx];
            if (!rec) return;
            if (field === 'Qnty') {
              const ratio = curSumQty > 0 ? (Number(rec['Qnty']) || 0) / curSumQty : 1 / indices.length;
              rec['Qnty'] = Number((num * ratio).toFixed(2));
              rec['Amount'] = Number((rec['Qnty'] * (Number(rec['Rate']) || 0)).toFixed(4));
            } else if (field === 'Amount') {
              const q = Number(rec['Qnty']) || 0;
              const share = curSumAmt > 0 ? (q * (Number(rec['Rate']) || 0)) / curSumAmt : 1 / indices.length;
              const targetLineAmt = num * share;
              if (q > 0) rec['Rate'] = Number((targetLineAmt / q).toFixed(6));
              rec['Amount'] = Number(targetLineAmt.toFixed(4));
            }
          });
        }
      } else {
        indices.forEach((idx) => {
          const rec = next[idx];
          if (!rec) return;
          if (field === 'Item Color') {
            rec['Item Color'] = val.toUpperCase();
          } else if (field === 'Item Description') {
            rec['Item Description'] = val;
            rec['Raw Description'] = val;
            rec._meas = extractMeasurements(val);
          } else if (field === 'Measurement') {
            const parsed = extractMeasurements(val);
            rec._meas = { ...parsed, summary: val || parsed.summary };
          } else if (field === 'Rate') {
            const num = parseFloat(val.replace(/[^0-9.-]/g, ''));
            if (!Number.isNaN(num)) {
              rec['Rate'] = num;
              rec['Amount'] = Number(((Number(rec['Qnty']) || 0) * num).toFixed(4));
            }
          } else {
            rec[field] = val;
          }
        });
      }
      if (field === '_sourceFile') {
        setSourceFiles(Array.from(new Set(next.map((r) => r._sourceFile).filter(Boolean))));
      }
      return next;
    });
    showToast(`Updated ${field} across ${indices.length} line(s).`, 'success');
  };

  const handleUniqueGroupField = (targetKey, field, rawVal) => {
    const val = String(rawVal || '').trim();
    if (!val) return;
    pushHistory();
    setRawRecords((prev) =>
      prev.map((rec) => {
        if (getUniqueItemGroupKey(rec) !== targetKey) return rec;
        const copy = { ...rec };
        if (field === 'color') {
          copy['Item Color'] = val.toUpperCase();
        } else if (field === 'desc') {
          copy['Item Description'] = val;
          copy['Raw Description'] = val;
          copy._meas = extractMeasurements(val);
        } else if (field === 'meas') {
          const parsed = extractMeasurements(val);
          copy._meas = { ...parsed, summary: val || parsed.summary };
        }
        return copy;
      })
    );
  };

  const handleUniqueGroupSampleNo = (targetKey, newSampleNo) => {
    const cleanSample = String(newSampleNo || '').trim();
    if (!cleanSample) return;
    pushHistory();
    setRawRecords((prev) =>
      prev.map((rec) =>
        getUniqueItemGroupKey(rec) === targetKey ? { ...rec, _manualSampleNo: cleanSample } : rec
      )
    );
    showToast(`Assigned ${cleanSample} across matching rows.`, 'success');
  };

  const handleUniqueGroupPrice = (targetKey, newPriceVal) => {
    const price = parseFloat(newPriceVal);
    if (Number.isNaN(price)) return;
    pushHistory();
    setRawRecords((prev) =>
      prev.map((rec) => {
        if (getUniqueItemGroupKey(rec) !== targetKey) return rec;
        return {
          ...rec,
          Rate: price,
          Amount: Number(((Number(rec['Qnty']) || 0) * price).toFixed(4)),
        };
      })
    );
    showToast(`Updated rate to $${price.toFixed(4)} across matching rows.`, 'success');
  };

  const handleRePolishAllDescriptions = () => {
    pushHistory();
    const { records: polished, specSuggest: nextSpecSuggest } = polishRecordsPipeline(
      rawRecords,
      true,
      specSuggest
    );
    setSpecSuggest(nextSpecSuggest);
    setRawRecords(polished);
    showToast('Re-polished all My Descriptions cleanly.', 'success');
  };

  const handleReAutoAssignSampleNos = () => {
    pushHistory();
    setRawRecords((prev) =>
      prev.map((rec) => {
        const copy = { ...rec };
        delete copy._manualSampleNo;
        return copy;
      })
    );
    showToast('Re-assigned SampleNos automatically by My Description + My Color.', 'info');
  };

  const handleAddEmptyRow = () => {
    pushHistory();
    const newRec = {
      'Job NO': rawRecords[0]?.['Job NO'] || '',
      'Style NO': rawRecords[0]?.['Style NO'] || '',
      'PO No': rawRecords[0]?.['PO No'] || '',
      'Item Group': 'Elastic',
      'Raw Description': 'Elastic - 4 CM 600 Dnr',
      'Item Description': 'Elastic - 4 CM 600 Dnr',
      'Item Color': 'WHITE',
      'Gmts Color': '',
      'Qnty': 0,
      'UOM': 'Yds',
      'Rate': 0,
      'Amount': 0,
      'Remarks': '',
      _sourceFile: sourceFiles[0] || 'Manual Entry',
      _meas: extractMeasurements('Elastic - 4 CM 600 Dnr'),
    };
    setRawRecords((prev) => [...prev, newRec]);
    if (!detectedColumns.length) {
      setDetectedColumns([
        'Job NO', 'Style NO', 'PO No', 'Item Group', 'Item Description',
        'Raw Description', 'Item Color', 'Gmts Color', 'Qnty', 'UOM', 'Rate', 'Remarks',
      ]);
    }
    if (!sourceFiles.length) setSourceFiles(['Manual Entry']);
  };

  const handleSheet1CellEdit = (rowIdx, field, rawText) => {
    const row = sheet1Rows[rowIdx];
    if (!row) return;
    const trimmed = rawText.trim();
    pushHistory();

    setRawRecords((prev) => {
      const next = prev.map((r) => ({ ...r }));
      const raw = next[row._rawIdx];
      if (!raw) return prev;

      if (field === 'BreakDownQTY' || field === 'Price') {
        const num = parseFloat(trimmed.replace(/,/g, ''));
        const val = Number.isNaN(num) ? 0 : num;
        if (field === 'BreakDownQTY') raw['Qnty'] = val;
        if (field === 'Price') raw['Rate'] = val;
      } else {
        if (field === 'SampleNo') raw._manualSampleNo = trimmed;
        const rule = mappingRules[field];
        if (rule && rule.mode === 'col' && rule.value) {
          if (rule.value === 'Item Color') {
            raw['Item Color'] = trimmed.toUpperCase();
          } else if (rule.value === 'Item Description') {
            raw['Item Description'] = trimmed;
            raw['Raw Description'] = trimmed;
            raw._meas = extractMeasurements(trimmed);
          } else {
            raw[rule.value] = trimmed;
          }
        }
      }
      raw['Amount'] = Number(((Number(raw['Qnty']) || 0) * (Number(raw['Rate']) || 0)).toFixed(4));
      return next;
    });
  };

  const handleSheet1AmountEdit = (rowIdx, rawText) => {
    const row = sheet1Rows[rowIdx];
    if (!row) return;
    const amt = parseFloat(rawText.replace(/[^0-9.-]/g, ''));
    if (Number.isNaN(amt)) return;
    pushHistory();
    const qty = Number(row['BreakDownQTY']) || 0;
    if (qty > 0) {
      const newRate = Number((amt / qty).toFixed(6));
      setRawRecords((prev) =>
        prev.map((r, i) => (i === row._rawIdx ? { ...r, Rate: newRate, Amount: amt } : r))
      );
    }
  };

  const handleDuplicateSheet1Row = (idx) => {
    const srcRow = sheet1Rows[idx];
    if (!srcRow) return;
    pushHistory();
    setRawRecords((prev) => {
      const srcRaw = prev[srcRow._rawIdx];
      if (!srcRaw) return prev;
      const copy = [...prev];
      copy.splice(srcRow._rawIdx + 1, 0, JSON.parse(JSON.stringify(srcRaw)));
      return copy;
    });
  };

  const handleDeleteSheet1Row = (idx) => {
    const srcRow = sheet1Rows[idx];
    if (!srcRow) return;
    pushHistory();
    setRawRecords((prev) => prev.filter((_, i) => i !== srcRow._rawIdx));
    setSelectedRowIndices(new Set());
  };

  const handleClearSheet1Column = (colKey, label) => {
    if (sheet1Rows.length === 0) return;
    pushHistory();
    const rule = mappingRules[colKey];
    const isNumeric = colKey === 'BreakDownQTY' || colKey === 'Price';

    if (colKey === 'SampleNo') {
      setRawRecords((prev) => prev.map((rec) => ({ ...rec, _manualSampleNo: '' })));
      setMappingRules((prev) => ({ ...prev, SampleNo: { mode: 'empty', value: '' } }));
    } else if (rule && rule.mode === 'col' && rule.value) {
      const rawField = rule.value;
      setRawRecords((prev) =>
        prev.map((rec) => {
          const copy = { ...rec, [rawField]: isNumeric ? 0 : '' };
          if (rawField === 'Item Description') {
            copy['Raw Description'] = '';
            copy._meas = extractMeasurements('');
          }
          if (rawField === 'Qnty' || rawField === 'Rate') {
            copy['Amount'] = Number(((Number(copy['Qnty']) || 0) * (Number(copy['Rate']) || 0)).toFixed(4));
          }
          return copy;
        })
      );
    } else {
      setMappingRules((prev) => ({ ...prev, [colKey]: { mode: 'empty', value: '' } }));
    }
    showToast(`Cleared column "${label || colKey}" (Ctrl+Z to undo).`, 'info');
  };

  const handleExecuteBatchUpdate = () => {
    if (batchSelectedOnly && selectedRowIndices.size === 0) {
      showToast('Select at least one row in Sheet1 first.', 'warning');
      return;
    }
    pushHistory();
    let updated = 0;
    setRawRecords((prev) =>
      prev.map((rec, idx) => {
        if (batchSelectedOnly && !selectedRowIndices.has(idx)) return rec;
        const copy = { ...rec };
        const cur = String(copy[batchTargetField] ?? '');
        if (!batchFindVal || cur.toLowerCase().includes(batchFindVal.toLowerCase())) {
          if (batchTargetField === 'Rate') {
            const num = parseFloat(batchReplaceVal);
            if (!Number.isNaN(num)) {
              copy['Rate'] = num;
              copy['Amount'] = Number(((Number(copy['Qnty']) || 0) * num).toFixed(4));
              updated++;
            }
          } else {
            const nextVal = batchFindVal
              ? cur.replace(
                  new RegExp(batchFindVal.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'gi'),
                  batchReplaceVal
                )
              : batchReplaceVal;
            copy[batchTargetField] = batchTargetField === 'Item Color' ? nextVal.toUpperCase() : nextVal;
            if (batchTargetField === 'Item Description') {
              copy['Raw Description'] = nextVal;
              copy._meas = extractMeasurements(nextVal);
            }
            updated++;
          }
        }
        return copy;
      })
    );
    showToast(`Batch updated ${updated} row(s).`, 'success');
  };

  const handleClearBatchColumn = () => {
    if (batchSelectedOnly && selectedRowIndices.size === 0) {
      showToast('Select at least one row in Sheet1 first.', 'warning');
      return;
    }
    pushHistory();
    let cleared = 0;
    setRawRecords((prev) =>
      prev.map((rec, idx) => {
        if (batchSelectedOnly && !selectedRowIndices.has(idx)) return rec;
        const copy = { ...rec };
        if (batchTargetField === 'Rate') {
          copy['Rate'] = 0;
          copy['Amount'] = 0;
        } else {
          copy[batchTargetField] = '';
          if (batchTargetField === 'Item Description') {
            copy['Raw Description'] = '';
            copy._meas = extractMeasurements('');
          }
        }
        cleared++;
        return copy;
      })
    );
    showToast(`Cleared "${batchTargetField}" across ${cleared} row(s).`, 'info');
  };

  const handleApplyBulkSampleNo = () => {
    const val = bulkSampleNoInput.trim();
    if (!val) {
      showToast('Enter a SampleNo first.', 'warning');
      return;
    }
    pushHistory();
    const rawTargets = new Set();
    selectedRowIndices.forEach((idx) => {
      if (sheet1Rows[idx]) rawTargets.add(sheet1Rows[idx]._rawIdx);
    });
    setRawRecords((prev) =>
      prev.map((rec, idx) => (rawTargets.has(idx) ? { ...rec, _manualSampleNo: val } : rec))
    );
    showToast(`Assigned ${val} to ${selectedRowIndices.size} selected row(s).`, 'success');
  };

  const handleDeleteSelectedRows = () => {
    if (!selectedRowIndices.size) return;
    pushHistory();
    const rawToDelete = new Set();
    selectedRowIndices.forEach((idx) => {
      if (sheet1Rows[idx]) rawToDelete.add(sheet1Rows[idx]._rawIdx);
    });
    setRawRecords((prev) => prev.filter((_, idx) => !rawToDelete.has(idx)));
    setSelectedRowIndices(new Set());
    showToast(`Deleted ${rawToDelete.size} selected row(s).`, 'info');
  };

  // Mapping Presets
  const handleApplyPreset = (presetKey) => {
    pushHistory();
    setActivePreset(presetKey);
    if (customPresets[presetKey]) {
      setMappingRules(JSON.parse(JSON.stringify(customPresets[presetKey].rules)));
      return;
    }
    if (presetKey === 'auto-dynamic') {
      setMappingRules(buildSmartMappingRules(detectedColumns, rawRecords));
      return;
    }

    const nextRules = {};
    SHEET1_FIELD_KEYS.forEach((k) => {
      nextRules[k] = { mode: 'empty', value: '' };
    });
    nextRules['SampleNo'] = { mode: 'auto_sample', value: '' };
    nextRules['BreakDownQTY'] = { mode: 'col', value: 'Qnty' };
    nextRules['Base'] = { mode: 'col', value: 'UOM' };
    nextRules['Price'] = { mode: 'col', value: 'Rate' };
    nextRules['PriceUnit'] = { mode: 'col', value: 'UOM' };

    if (presetKey === 'barakah-contrast' || presetKey === 'ovs-standard') {
      nextRules['KeyEntry1'] = { mode: 'col', value: 'Style NO' };
      nextRules['KeyEntry2'] = { mode: 'col', value: 'Item Color' };
      nextRules['KeyEntry3'] = { mode: 'col', value: 'PO No' };
      nextRules['KeyEntry5'] = { mode: 'col', value: 'Job NO' };
      nextRules['KeyEntry9'] = { mode: 'col', value: 'Item Description' };
    } else if (presetKey === 'full-enriched') {
      nextRules['CompanyName'] = { mode: 'meta', value: 'customer' };
      nextRules['BuyerName'] = { mode: 'meta', value: 'buyer' };
      nextRules['KeyEntry1'] = { mode: 'col', value: 'Style NO' };
      nextRules['KeyEntry2'] = { mode: 'col', value: 'Item Color' };
      nextRules['KeyEntry3'] = { mode: 'col', value: 'PO No' };
      nextRules['KeyEntry5'] = { mode: 'col', value: 'Job NO' };
      nextRules['KeyEntry6'] = { mode: 'meas', value: 'width' };
      nextRules['KeyEntry7'] = { mode: 'meas', value: 'unit' };
      nextRules['KeyEntry8'] = { mode: 'meta', value: 'merchant' };
      nextRules['KeyEntry9'] = { mode: 'col', value: 'Item Description' };
    }
    setMappingRules(nextRules);
  };

  const handleSaveCustomPreset = () => {
    const name = newPresetName.trim();
    if (!name) {
      showToast('Enter a preset name first.', 'warning');
      return;
    }
    const key = 'custom_' + Date.now();
    const updated = {
      ...customPresets,
      [key]: { name, rules: JSON.parse(JSON.stringify(mappingRules)) },
    };
    setCustomPresets(updated);
    setActivePreset(key);
    try {
      localStorage.setItem('trimflow_custom_presets_v1', JSON.stringify(updated));
    } catch {}
    setNewPresetName('');
    showToast(`Saved mapping preset "${name}".`, 'success');
  };

  // =========================================================================
  // 5. EXCEL (.XLSX) & CLIPBOARD EXPORTS
  // =========================================================================
  const buildSheet1AOA = () => {
    const sheet1AOA = [sheet1Headers];
    if (includeBlankRow2) {
      sheet1AOA.push(new Array(23).fill(null));
    }
    sheet1Rows.forEach((r) => {
      sheet1AOA.push(
        SHEET1_FIELD_KEYS.map((k) => {
          const v = r[k];
          return v === '' || v === undefined ? null : v;
        })
      );
    });
    const ws1 = XLSX.utils.aoa_to_sheet(sheet1AOA);
    ws1['!cols'] = [
      { wch: 16 }, { wch: 16 }, { wch: 12 }, { wch: 14 }, { wch: 12 },
      { wch: 18 }, { wch: 20 }, { wch: 18 }, { wch: 26 }, { wch: 14 },
      { wch: 16 }, { wch: 14 }, { wch: 16 }, { wch: 12 }, { wch: 14 },
      { wch: 12 }, { wch: 12 }, { wch: 12 }, { wch: 30 },
      { wch: 14 }, { wch: 10 }, { wch: 12 }, { wch: 10 },
    ];
    return ws1;
  };

  const buildSheet2AOA = () => {
    const sheet2AOA = [sheet2Headers];
    if (populateSheet2 && sheet2Rows.length > 0) {
      sheet2Rows.forEach((r) => {
        sheet2AOA.push(
          DEFAULT_SHEET2_HEADERS.map((k) => {
            const v = r[k];
            return v === '' || v === undefined ? null : v;
          })
        );
      });
    }
    const ws2 = XLSX.utils.aoa_to_sheet(sheet2AOA);
    ws2['!cols'] = DEFAULT_SHEET2_HEADERS.map(() => ({ wch: 18 }));
    return ws2;
  };

  const getDynamicSectionFileName = (suffix = '') => {
    const counts = new Map();
    rawRecords.forEach((r) => {
      const grp = String(r['Item Group'] || '').trim();
      if (grp) {
        const titleGrp = toTitleCase(grp);
        counts.set(titleGrp, (counts.get(titleGrp) || 0) + 1);
      }
    });

    let sectionName = 'Elastic';
    if (counts.size > 0) {
      sectionName = Array.from(counts.entries()).sort((a, b) => b[1] - a[1])[0][0];
    } else {
      const firstDesc = String(rawRecords[0]?.['Item Description'] || '').trim();
      if (firstDesc) {
        sectionName = toTitleCase(firstDesc.split(/[-–—]/)[0].trim().split(/\s+/)[0] || 'Elastic');
      }
    }

    const cleanSection = sectionName.replace(/[^A-Za-z0-9_-]+/g, '_').replace(/^_+|_+$/g, '') || 'Elastic';
    return suffix ? `G-${cleanSection}_${suffix}.xlsx` : `G-${cleanSection}.xlsx`;
  };

  const exportGFormatXLSX = () => {
    if (sheet1Rows.length === 0) {
      showToast('No rows available to export. Load a booking file first.', 'warning');
      return;
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, buildSheet1AOA(), 'Sheet1');
    XLSX.utils.book_append_sheet(wb, buildSheet2AOA(), 'Sheet2');
    const fileName = getDynamicSectionFileName();
    XLSX.writeFile(wb, fileName);
    showToast(`Exported ${fileName} (2 sheets, ${sheet1Rows.length} rows).`, 'success');
  };

  const exportSheet1OnlyXLSX = () => {
    if (sheet1Rows.length === 0) {
      showToast('No Sheet1 rows available to download.', 'warning');
      return;
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, buildSheet1AOA(), 'Sheet1');
    const fileName = getDynamicSectionFileName('Sheet1');
    XLSX.writeFile(wb, fileName);
    showToast(`Downloaded ${fileName} (${sheet1Rows.length} rows).`, 'success');
  };

  const exportSheet2OnlyXLSX = () => {
    if (sheet2Rows.length === 0) {
      showToast('No Sheet2 Sample Master rows available to download.', 'warning');
      return;
    }
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, buildSheet2AOA(), 'Sheet2');
    const fileName = getDynamicSectionFileName('Sheet2');
    XLSX.writeFile(wb, fileName);
    showToast(`Downloaded ${fileName} (${sheet2Rows.length} samples).`, 'success');
  };

  const exportRawDataXLSX = () => {
    if (rawRecords.length === 0) {
      showToast('No raw data available to export.', 'warning');
      return;
    }
    const wb = XLSX.utils.book_new();
    const cols = ['Job NO', 'Style NO', 'PO No', 'Item Group', 'Item Description', 'Item Color', 'Gmts Color', 'Qnty', 'UOM', 'Rate', 'Amount', 'Remarks'];
    const rows = [cols, ...rawRecords.map((r) => cols.map((c) => r[c] ?? ''))];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = cols.map(() => ({ wch: 18 }));
    XLSX.utils.book_append_sheet(wb, ws, 'RawData');
    const fileName = getDynamicSectionFileName('RawData');
    XLSX.writeFile(wb, fileName);
    showToast(`Exported ${fileName} (${rawRecords.length} lines).`, 'success');
  };

  const copySheet1ToClipboard = () => {
    if (sheet1Rows.length === 0) {
      showToast('Nothing to copy yet.', 'warning');
      return;
    }
    const tsv = sheet1Rows.map((r) => SHEET1_FIELD_KEYS.map((k) => r[k] ?? '').join('\t')).join('\n');
    navigator.clipboard?.writeText(tsv);
    showToast(`Copied ${sheet1Rows.length} rows (23 cols) to clipboard.`, 'success');
  };

  const exportCatalogXLSX = () => {
    if (!catalog.length) return;
    const wb = XLSX.utils.book_new();
    const rows = [
      ['SampleNo', 'My Description', 'My Color', 'Measurement', 'Price'],
      ...catalog.map((c) => [c.sampleNo, c.desc, c.color || '', c.meas || '', Number(c.price || 0)]),
    ];
    const ws = XLSX.utils.aoa_to_sheet(rows);
    ws['!cols'] = [{ wch: 16 }, { wch: 30 }, { wch: 14 }, { wch: 18 }, { wch: 12 }];
    XLSX.utils.book_append_sheet(wb, ws, 'SampleCatalog');
    XLSX.writeFile(wb, 'TrimFlow_Sample_Catalog.xlsx');
    showToast('Exported TrimFlow_Sample_Catalog.xlsx.', 'success');
  };

  const exportCatalogJSON = () => {
    const blob = new Blob([JSON.stringify(catalog, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'TrimFlow_Sample_Catalog.json';
    a.click();
    URL.revokeObjectURL(url);
  };

  const importCatalogJSON = (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const parsed = JSON.parse(reader.result);
        if (Array.isArray(parsed)) {
          setCatalog(parsed);
          try {
            localStorage.setItem('trimflow_sample_catalog_v4', JSON.stringify(parsed));
          } catch {}
          showToast(`Imported ${parsed.length} samples into Catalog.`, 'success');
        }
      } catch {
        showToast('Invalid JSON catalog file.', 'error');
      }
    };
    reader.readAsText(file);
    e.target.value = '';
  };

  const hasData = rawRecords.length > 0;
  const uniqueSamplesList = useMemo(
    () => Array.from(new Set(sheet1Rows.map((r) => r['SampleNo']).filter(Boolean))).sort(),
    [sheet1Rows]
  );
  const uniqueColorsList = useMemo(
    () => Array.from(new Set(rawRecords.map((r) => r['Item Color']).filter(Boolean))).sort(),
    [rawRecords]
  );

  const activePresetLabel = useMemo(() => {
    if (customPresets[activePreset]) return customPresets[activePreset].name;
    if (activePreset === 'barakah-contrast') return 'Barakah Contrast';
    if (activePreset === 'ovs-standard') return 'OVS Standard';
    if (activePreset === 'full-enriched') return 'Full Enriched';
    return 'Auto-Dynamic';
  }, [activePreset, customPresets]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased">
      {/* Toast Stack */}
      <div className="fixed bottom-6 right-6 z-50 flex flex-col gap-2 max-w-sm w-full pointer-events-none px-4 sm:px-0">
        {toasts.map((t) => {
          const badgeClass =
            t.type === 'success'
              ? 'bg-emerald-600 text-white border-emerald-500'
              : t.type === 'warning'
              ? 'bg-amber-500 text-white border-amber-400'
              : t.type === 'error'
              ? 'bg-rose-600 text-white border-rose-500'
              : 'bg-slate-900 text-white border-slate-700';
          return (
            <div
              key={t.id}
              className={`pointer-events-auto px-4 py-3 rounded-2xl border shadow-xl text-xs font-medium ${badgeClass}`}
            >
              {t.message}
            </div>
          );
        })}
      </div>

      <div className="max-w-[1800px] mx-auto px-4 sm:px-6 py-6 space-y-6">
        {/* Hero Header Card */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/crosswear"
                className="inline-flex items-center gap-1.5 text-xs font-medium text-indigo-200 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Crosswear Automations
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-11 h-11 rounded-2xl bg-white/10 border border-white/15 flex items-center justify-center">
                  <Layers className="w-6 h-6 text-indigo-300" />
                </div>
                <div>
                  <div className="flex items-center gap-2.5">
                    <h1 className="text-xl sm:text-2xl font-extrabold tracking-tight">
                      TrimFlow ERP — G-Format Studio
                    </h1>
                    <span className="hidden sm:inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-indigo-500/20 text-indigo-200 border border-indigo-400/30">
                      <span className="w-1.5 h-1.5 rounded-full bg-emerald-400" />
                      2-Sheet ERP Automation
                    </span>
                  </div>
                  <p className="text-xs sm:text-sm text-slate-300 mt-0.5">
                    Universal Buyer Booking (PDF / Excel / CSV) &rarr; Polished 23-Column Sheet1 &amp; 21-Column Sample Master
                  </p>
                </div>
              </div>
            </div>

            {/* Action Controls */}
            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center rounded-xl bg-white/10 border border-white/15 p-1">
                <button
                  type="button"
                  onClick={handleUndo}
                  disabled={pastHistory.length === 0}
                  title="Undo (Ctrl+Z)"
                  className="p-1.5 rounded-lg text-white hover:bg-white/15 disabled:opacity-35 disabled:pointer-events-none transition cursor-pointer"
                >
                  <Undo2 className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  onClick={handleRedo}
                  disabled={futureHistory.length === 0}
                  title="Redo (Ctrl+Y)"
                  className="p-1.5 rounded-lg text-white hover:bg-white/15 disabled:opacity-35 disabled:pointer-events-none transition cursor-pointer"
                >
                  <Redo2 className="w-4 h-4" />
                </button>
              </div>

              <button
                type="button"
                onClick={() => setMappingDrawerOpen(true)}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-white/10 hover:bg-white/20 text-white border border-white/15 transition cursor-pointer"
              >
                <SlidersHorizontal className="w-3.5 h-3.5 text-indigo-300" />
                <span>Mapping Studio</span>
                <span className="hidden md:inline-flex px-2 py-0.5 rounded-full text-[10px] font-mono bg-indigo-500/30 text-indigo-200">
                  {activePresetLabel}
                </span>
              </button>

              {hasData && (
                <button
                  type="button"
                  onClick={() => outputSectionRef.current?.scrollIntoView({ behavior: 'smooth' })}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white transition cursor-pointer"
                >
                  <ArrowDownCircle className="w-3.5 h-3.5" />
                  <span>View Output</span>
                </button>
              )}

              <button
                type="button"
                onClick={exportGFormatXLSX}
                className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-sm transition cursor-pointer"
              >
                <FileSpreadsheet className="w-4 h-4" />
                <span>Export G-Format .xlsx</span>
              </button>
            </div>
          </div>
        </div>

        {/* 1. TOP INGESTION & METADATA ROW */}
        <section className="grid grid-cols-1 lg:grid-cols-12 gap-6">
          <div
            className={`${
              hasData ? 'lg:col-span-5' : 'lg:col-span-8 lg:col-start-3'
            } bg-white rounded-2xl border border-slate-200/90 border-t-4 border-t-indigo-600 p-5 sm:p-6 shadow-xs flex flex-col justify-between gap-5`}
          >
            <div>
              <div className="flex items-center justify-between gap-2 mb-4">
                <div className="flex items-center gap-2.5">
                  <span className="w-8 h-8 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center">
                    <UploadCloud className="w-4 h-4" />
                  </span>
                  <div>
                    <h2 className="text-sm font-bold text-slate-900">Buyer File Ingestion</h2>
                    <p className="text-[11px] text-slate-500">PDF, Excel (.xlsx/.xls), or CSV</p>
                  </div>
                </div>
                <label className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 cursor-pointer select-none px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200/70 transition">
                  <input
                    type="checkbox"
                    checked={appendMode}
                    onChange={(e) => setAppendMode(e.target.checked)}
                    className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                  />
                  <span>Append batch</span>
                </label>
              </div>

              <div
                onClick={() => buyerFileInputRef.current?.click()}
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
                  if (e.dataTransfer?.files?.length) {
                    handleFileUpload(e.dataTransfer.files);
                  }
                }}
                className={`border-2 border-dashed rounded-2xl p-7 text-center cursor-pointer transition-all ${
                  dragOver
                    ? 'border-indigo-500 bg-indigo-50/70'
                    : 'border-indigo-200 hover:border-indigo-500 bg-slate-50/60'
                }`}
              >
                <input
                  ref={buyerFileInputRef}
                  type="file"
                  multiple
                  accept=".pdf,.xlsx,.xls,.csv,.txt"
                  className="hidden"
                  onChange={(e) => {
                    handleFileUpload(e.target.files);
                    e.target.value = '';
                  }}
                />
                <div className="w-12 h-12 rounded-2xl bg-white border border-indigo-100 shadow-xs mx-auto mb-3 flex items-center justify-center text-indigo-600">
                  <FileUp className="w-5 h-5" />
                </div>
                <p className="text-sm font-semibold text-slate-800">
                  Drop buyer <span className="text-indigo-600">PDF, Excel, or CSV</span> here
                </p>
                <p className="text-xs text-slate-500 mt-1">
                  Auto-maps <strong>Item Color &rarr; My Color</strong> &amp; polishes <strong>My Description</strong>
                </p>
              </div>
            </div>

            <div className="space-y-3 pt-1">
              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={() => setPasteModalOpen(true)}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl text-xs font-medium bg-slate-100 hover:bg-slate-200/80 text-slate-700 transition cursor-pointer"
                >
                  <ClipboardPaste className="w-3.5 h-3.5 text-indigo-600" />
                  <span>Paste Text</span>
                </button>
                <label
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl text-xs font-medium bg-slate-100 hover:bg-slate-200/80 text-slate-700 cursor-pointer transition"
                  title="Upload custom G-Format .xlsx template"
                >
                  <FileCog className="w-3.5 h-3.5 text-emerald-600" />
                  <span>Custom Template</span>
                  <input type="file" accept=".xlsx,.xls" className="hidden" onChange={handleGTemplateUpload} />
                </label>
                <button
                  type="button"
                  onClick={handleClearWorkspace}
                  className="ml-auto inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-medium text-rose-600 hover:bg-rose-50 transition cursor-pointer"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  <span>Clear</span>
                </button>
              </div>

              <div className="flex flex-wrap items-center gap-2 pt-2 border-t border-slate-100">
                <span className="text-[11px] font-semibold text-slate-400">Demos:</span>
                <button
                  type="button"
                  onClick={loadBarakahSample}
                  className="inline-flex items-center gap-1 px-3 py-1 rounded-full text-[11px] font-semibold bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200/60 transition cursor-pointer"
                >
                  <Sparkles className="w-3 h-3" />
                  <span>Barakah 17</span>
                </button>
                <button
                  type="button"
                  onClick={loadOVSSample}
                  className="inline-flex items-center gap-1 px-3 py-1 rounded-full text-[11px] font-semibold bg-sky-50 hover:bg-sky-100 text-sky-700 border border-sky-200/60 transition cursor-pointer"
                >
                  <span>OVS 8</span>
                </button>
                <button
                  type="button"
                  onClick={loadMultiTrimSample}
                  className="inline-flex items-center gap-1 px-3 py-1 rounded-full text-[11px] font-semibold bg-violet-50 hover:bg-violet-100 text-violet-700 border border-violet-200/60 transition cursor-pointer"
                >
                  <span>Multi-Trim</span>
                </button>
              </div>
            </div>
          </div>

          {hasData && (
            <div className="lg:col-span-7 bg-white rounded-2xl border border-slate-200/90 border-t-4 border-t-emerald-500 p-5 sm:p-6 shadow-xs flex flex-col justify-between gap-5">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2.5">
                  <span className="w-8 h-8 rounded-xl bg-emerald-50 text-emerald-600 flex items-center justify-center">
                    <FileCheck2 className="w-4 h-4" />
                  </span>
                  <div>
                    <h2 className="text-sm font-bold text-slate-900">Detected Document Metadata</h2>
                    <p className="text-[11px] text-slate-500">Click any mini-tile below to edit inline</p>
                  </div>
                </div>
                <div className="flex items-center gap-2">
                  <span className="inline-flex items-center px-3 py-1 rounded-full text-[11px] font-semibold bg-slate-100 text-slate-700">
                    {metadata.bookingType || 'Detected'}
                  </span>
                  {ocrFixes > 0 && (
                    <span className="inline-flex items-center gap-1 px-3 py-1 rounded-full text-[11px] font-semibold bg-amber-50 text-amber-700 border border-amber-200/80">
                      <Wand2 className="w-3 h-3" />
                      <span>{ocrFixes} OCR Fix{ocrFixes > 1 ? 'es' : ''}</span>
                    </span>
                  )}
                </div>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-3 text-xs">
                {[
                  { label: 'Booking No', key: 'bookingNo', mono: true, bold: true },
                  { label: 'Booking Date', key: 'bookingDate', mono: true },
                  { label: 'Delivery Date', key: 'deliveryDate', mono: true },
                  { label: 'Buyer', key: 'buyer' },
                  { label: 'Merchant', key: 'merchant' },
                  { label: 'Remarks', key: 'remarks', mono: true },
                  { label: 'Customer', key: 'customer' },
                ].map((tile) => (
                  <div
                    key={tile.key}
                    className="p-3 rounded-xl bg-slate-50 border border-slate-200 focus-within:bg-white focus-within:ring-2 focus-within:ring-indigo-500/30 transition"
                  >
                    <span className="block text-slate-400 text-[10px] font-bold uppercase tracking-wider">
                      {tile.label}
                    </span>
                    <input
                      type="text"
                      value={metadata[tile.key] || ''}
                      placeholder="—"
                      onChange={(e) => handleMetadataEdit(tile.key, e.target.value)}
                      className={`w-full bg-transparent text-slate-800 focus:outline-none mt-1 ${
                        tile.mono ? 'font-mono' : ''
                      } ${tile.bold ? 'font-bold' : 'font-semibold'}`}
                    />
                  </div>
                ))}

                <div className="p-3 rounded-xl bg-slate-50 border border-slate-200 focus-within:bg-white focus-within:ring-2 focus-within:ring-indigo-500/30 transition">
                  <span className="block text-slate-400 text-[10px] font-bold uppercase tracking-wider">
                    Doc Total &amp; Currency
                  </span>
                  <div className="flex items-center gap-1 mt-1">
                    <input
                      type="number"
                      step="0.01"
                      value={metadata.buyerTotalAmount ?? ''}
                      placeholder="0.00"
                      onChange={(e) => handleMetadataEdit('buyerTotalAmount', e.target.value)}
                      className="w-2/3 bg-transparent font-mono font-bold text-slate-800 focus:outline-none"
                    />
                    <input
                      type="text"
                      value={metadata.currency || 'USD'}
                      onChange={(e) => handleMetadataEdit('currency', e.target.value)}
                      className="w-1/3 bg-transparent font-mono text-[11px] uppercase text-slate-500 text-right focus:outline-none"
                    />
                  </div>
                </div>
              </div>
            </div>
          )}
        </section>

        {/* 2. KPI SUMMARY CARDS */}
        {hasData && (
          <section className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-5">
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-bold uppercase tracking-wider text-slate-400">Booking Rows</span>
                <span className="w-9 h-9 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center">
                  <ListOrdered className="w-5 h-5" />
                </span>
              </div>
              <p className="text-3xl font-extrabold font-mono text-slate-900">
                {sheet1Rows.length.toLocaleString()}
              </p>
              <p className="text-xs font-medium text-indigo-600 mt-1">
                {kpiMetrics.uniqueJobsCount} Jobs / {kpiMetrics.uniqueColorsCount} My Colors
              </p>
            </div>

            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-bold uppercase tracking-wider text-slate-400">Unique Samples</span>
                <span className="w-9 h-9 rounded-xl bg-violet-50 text-violet-600 flex items-center justify-center">
                  <Tags className="w-5 h-5" />
                </span>
              </div>
              <p className="text-3xl font-extrabold font-mono text-slate-900">
                {kpiMetrics.uniqueSamplesCount.toLocaleString()}
              </p>
              <p className="text-xs text-slate-500 mt-1">Grouped by Desc + Color</p>
            </div>

            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-bold uppercase tracking-wider text-slate-400">Total Quantity</span>
                <span className="w-9 h-9 rounded-xl bg-sky-50 text-sky-600 flex items-center justify-center">
                  <Ruler className="w-5 h-5" />
                </span>
              </div>
              <p className="text-3xl font-extrabold font-mono text-slate-900">
                {formatNumber(kpiMetrics.totalQty)}
              </p>
              <p className="text-xs font-medium text-sky-600 mt-1">Base: {kpiMetrics.basesLabel}</p>
            </div>

            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
              <div className="flex items-center justify-between mb-2">
                <span className="text-xs font-bold uppercase tracking-wider text-slate-400">Total Amount</span>
                <span className="w-9 h-9 rounded-xl bg-emerald-50 text-emerald-600 flex items-center justify-center">
                  <BadgeDollarSign className="w-5 h-5" />
                </span>
              </div>
              <p className="text-3xl font-extrabold font-mono text-emerald-600">
                ${kpiMetrics.totalAmt.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
              </p>
              {metadata.buyerTotalAmount !== null && !Number.isNaN(metadata.buyerTotalAmount) ? (
                <p
                  className={`text-xs font-semibold mt-1 ${
                    Math.abs(kpiMetrics.totalAmt - metadata.buyerTotalAmount) < 0.05
                      ? 'text-emerald-600'
                      : 'text-amber-600'
                  }`}
                >
                  {Math.abs(kpiMetrics.totalAmt - metadata.buyerTotalAmount) < 0.05
                    ? `Reconciled ($${metadata.buyerTotalAmount.toFixed(2)})`
                    : `Doc Total: $${metadata.buyerTotalAmount.toFixed(2)} (Diff $${Math.abs(
                        kpiMetrics.totalAmt - metadata.buyerTotalAmount
                      ).toFixed(2)})`}
                </p>
              ) : (
                <p className="text-xs text-slate-500 mt-1">Calc from {sheet1Rows.length} lines</p>
              )}
            </div>
          </section>
        )}

        {/* DNR Spec Suggestion Banner */}
        {hasData && specSuggest.missing > 0 && specSuggest.top && (
          <div className="flex flex-wrap items-center gap-3 rounded-2xl border border-amber-300 bg-amber-50 px-5 py-3.5 text-xs">
            <span className="font-bold text-amber-800">
              {specSuggest.missing} elastic line(s) have no DNR in the buyer file.
            </span>
            <span className="text-slate-600">
              Most used: <b>{specSuggest.top}</b> ({specSuggest.topCount} lines). Suggested spec:
            </span>
            <input
              value={specSuggest.value}
              onChange={(e) => {
                const m = String(e.target.value).match(/(\d+(?:\.\d+)?)\s*(dnr|denier|gsm)?/i);
                const formatted = m ? `${m[1]} ${normalizeSpecUnit(m[2] || 'Dnr')}` : e.target.value;
                applySpecSuggestionUpdate({ ...specSuggest, value: formatted, userEdited: true });
              }}
              className="w-28 px-2.5 py-1 rounded-xl border border-amber-300 bg-white font-mono text-xs"
            />
            <label className="flex items-center gap-1.5 text-xs font-semibold cursor-pointer">
              <input
                type="checkbox"
                checked={specSuggest.on}
                onChange={(e) => applySpecSuggestionUpdate({ ...specSuggest, on: e.target.checked })}
              />
              Apply to lines without DNR
            </label>
          </div>
        )}

        {/* 3. INPUT DATA SUMMARY SECTION */}
        {hasData && (
          <section className="bg-white rounded-2xl border border-slate-200/90 border-t-4 border-t-sky-500 p-5 sm:p-6 shadow-xs space-y-5">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center gap-3">
                <span className="w-9 h-9 rounded-xl bg-sky-50 text-sky-600 flex items-center justify-center">
                  <LayoutGrid className="w-4 h-4" />
                </span>
                <div>
                  <div className="flex items-center gap-2">
                    <h2 className="text-sm sm:text-base font-bold text-slate-900">Input Data Summary</h2>
                    <span className="px-2.5 py-0.5 rounded-full text-[11px] font-mono font-semibold bg-sky-50 text-sky-700 border border-sky-200/70">
                      {sourceFiles.length} File{sourceFiles.length === 1 ? '' : 's'}: {sourceFiles.join(', ')}
                    </span>
                  </div>
                  <p className="text-xs text-slate-500">
                    Click any value on a card to edit inline across all linked lines
                  </p>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <div className="inline-flex rounded-xl bg-slate-100 p-1 text-xs font-semibold border border-slate-200/70">
                  {[
                    { id: 'job', label: 'By Job / Style' },
                    { id: 'item', label: 'By My Item' },
                    { id: 'file', label: 'By File' },
                  ].map((v) => (
                    <button
                      key={v.id}
                      type="button"
                      onClick={() => setInputSummaryView(v.id)}
                      className={`px-3 py-1 rounded-lg transition cursor-pointer ${
                        inputSummaryView === v.id
                          ? 'bg-white text-sky-700 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {v.label}
                    </button>
                  ))}
                </div>

                <div className="inline-flex rounded-xl bg-slate-100 p-1 text-xs font-semibold border border-slate-200/70">
                  <button
                    type="button"
                    onClick={() => setInputSummaryLayout('cards')}
                    className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg transition cursor-pointer ${
                      inputSummaryLayout === 'cards'
                        ? 'bg-white text-indigo-600 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    <Grid className="w-3.5 h-3.5" />
                    <span>Cards</span>
                  </button>
                  <button
                    type="button"
                    onClick={() => setInputSummaryLayout('table')}
                    className={`inline-flex items-center gap-1 px-2.5 py-1 rounded-lg transition cursor-pointer ${
                      inputSummaryLayout === 'table'
                        ? 'bg-white text-indigo-600 shadow-xs'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    <List className="w-3.5 h-3.5" />
                    <span>Table</span>
                  </button>
                </div>
              </div>
            </div>

            {/* Stat Chips */}
            <div className="grid grid-cols-2 sm:grid-cols-4 lg:grid-cols-7 gap-2.5 text-xs">
              <div className="px-3.5 py-2.5 rounded-xl bg-slate-50 border border-slate-200/70 flex items-center justify-between">
                <span className="text-slate-400 font-semibold">Lines</span>
                <span className="font-mono font-bold text-slate-800">{inputSummaryData.lines}</span>
              </div>
              <div className="px-3.5 py-2.5 rounded-xl bg-slate-50 border border-slate-200/70 flex items-center justify-between">
                <span className="text-slate-400 font-semibold">Jobs</span>
                <span className="font-mono font-bold text-sky-600">{inputSummaryData.jobsCount}</span>
              </div>
              <div className="px-3.5 py-2.5 rounded-xl bg-slate-50 border border-slate-200/70 flex items-center justify-between">
                <span className="text-slate-400 font-semibold">Styles</span>
                <span className="font-mono font-bold text-slate-800">{inputSummaryData.stylesCount}</span>
              </div>
              <div className="px-3.5 py-2.5 rounded-xl bg-slate-50 border border-slate-200/70 flex items-center justify-between">
                <span className="text-slate-400 font-semibold">POs</span>
                <span className="font-mono font-bold text-slate-800">{inputSummaryData.posCount}</span>
              </div>
              <div className="px-3.5 py-2.5 rounded-xl bg-slate-50 border border-slate-200/70 flex items-center justify-between">
                <span className="text-slate-400 font-semibold">My Colors</span>
                <span className="font-mono font-bold text-indigo-600">{inputSummaryData.colorsCount}</span>
              </div>
              <div className="px-3.5 py-2.5 rounded-xl bg-slate-50 border border-slate-200/70 flex items-center justify-between">
                <span className="text-slate-400 font-semibold">Gmts Colors</span>
                <span className="font-mono font-bold text-slate-600">{inputSummaryData.gmtsColorsCount}</span>
              </div>
              <div className="px-3.5 py-2.5 rounded-xl bg-emerald-50/70 border border-emerald-200/70 flex items-center justify-between">
                <span className="text-emerald-700 font-semibold">Input Total</span>
                <span className="font-mono font-extrabold text-emerald-600">
                  ${inputSummaryData.totalAmt.toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 })}
                </span>
              </div>
            </div>

            {/* Cards Layout */}
            {inputSummaryLayout === 'cards' ? (
              <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-4 xl:grid-cols-6 2xl:grid-cols-8 gap-3">
                {inputSummaryView === 'job' &&
                  inputSummaryData.groups.map((g, idx) => {
                    const descStr = Array.from(g.descs).join(' + ');
                    const colorStr = Array.from(g.colors).join(', ');
                    const avgRate = g.qty > 0 ? g.amt / g.qty : g.rate;
                    return (
                      <div
                        key={idx}
                        className="rounded-2xl bg-slate-50/85 border border-slate-200/90 border-t-4 border-t-sky-500 p-3 flex flex-col justify-between gap-2.5 min-w-0"
                      >
                        <div className="space-y-2">
                          <div className="flex items-center justify-between gap-1">
                            <div
                              contentEditable
                              suppressContentEditableWarning
                              onBlur={(e) =>
                                handleSummaryJobGroupEdit(g.indices, 'Job NO', e.currentTarget.innerText)
                              }
                              className="px-1 py-0.5 font-mono font-bold text-xs text-sky-700 truncate rounded hover:bg-indigo-50 focus:outline-none"
                            >
                              {g.job || '—'}
                            </div>
                            <span className="px-1.5 py-0.5 rounded-full text-[10px] font-semibold bg-white text-slate-600 border border-slate-200 shrink-0">
                              {g.indices.length}L
                            </span>
                          </div>

                          <div className="grid grid-cols-2 gap-1.5 text-[11px]">
                            <div className="p-1.5 rounded-lg bg-white border border-slate-200/80 min-w-0">
                              <span className="text-[9px] font-bold uppercase text-slate-400 block">Style</span>
                              <div
                                contentEditable
                                suppressContentEditableWarning
                                onBlur={(e) =>
                                  handleSummaryJobGroupEdit(g.indices, 'Style NO', e.currentTarget.innerText)
                                }
                                className="px-0.5 font-mono font-semibold text-slate-800 truncate rounded hover:bg-indigo-50 focus:outline-none"
                              >
                                {g.style || '—'}
                              </div>
                            </div>
                            <div className="p-1.5 rounded-lg bg-white border border-slate-200/80 min-w-0">
                              <span className="text-[9px] font-bold uppercase text-slate-400 block">PO</span>
                              <div
                                contentEditable
                                suppressContentEditableWarning
                                onBlur={(e) =>
                                  handleSummaryJobGroupEdit(g.indices, 'PO No', e.currentTarget.innerText)
                                }
                                className="px-0.5 font-mono font-medium text-slate-700 truncate rounded hover:bg-indigo-50 focus:outline-none"
                              >
                                {g.po || '—'}
                              </div>
                            </div>
                          </div>

                          <div className="p-2 rounded-lg bg-white border border-slate-200/80 space-y-1">
                            <div
                              contentEditable
                              suppressContentEditableWarning
                              onBlur={(e) =>
                                handleSummaryJobGroupEdit(
                                  g.indices,
                                  'Item Description',
                                  e.currentTarget.innerText
                                )
                              }
                              title={descStr}
                              className="px-0.5 text-[11px] font-semibold text-slate-800 line-clamp-2 leading-snug rounded hover:bg-indigo-50 focus:outline-none"
                            >
                              {descStr || '—'}
                            </div>
                            <div className="pt-1 border-t border-slate-100 flex items-center justify-between gap-1">
                              <span className="text-[9px] font-bold uppercase text-slate-400">Color</span>
                              <span
                                contentEditable
                                suppressContentEditableWarning
                                onBlur={(e) =>
                                  handleSummaryJobGroupEdit(g.indices, 'Item Color', e.currentTarget.innerText)
                                }
                                className="px-1 text-[10px] font-bold text-indigo-600 truncate rounded hover:bg-indigo-50 focus:outline-none"
                              >
                                {colorStr || '—'}
                              </span>
                            </div>
                          </div>
                        </div>

                        <div className="pt-2 border-t border-slate-200 flex items-end justify-between gap-1 text-[11px]">
                          <div>
                            <span className="text-[9px] font-bold uppercase text-slate-400 block">Qty</span>
                            <div
                              contentEditable
                              suppressContentEditableWarning
                              onBlur={(e) =>
                                handleSummaryJobGroupEdit(g.indices, 'Qnty', e.currentTarget.innerText)
                              }
                              className="px-0.5 font-mono font-bold text-slate-800 rounded hover:bg-indigo-50 focus:outline-none"
                            >
                              {formatNumber(g.qty)}
                            </div>
                          </div>
                          <div className="text-right">
                            <span className="text-[9px] font-bold uppercase text-slate-400 block">
                              @{avgRate.toFixed(3)}
                            </span>
                            <div
                              contentEditable
                              suppressContentEditableWarning
                              onBlur={(e) =>
                                handleSummaryJobGroupEdit(g.indices, 'Amount', e.currentTarget.innerText)
                              }
                              className="px-0.5 font-mono font-extrabold text-emerald-600 rounded hover:bg-indigo-50 focus:outline-none"
                            >
                              ${g.amt.toFixed(2)}
                            </div>
                          </div>
                        </div>
                      </div>
                    );
                  })}

                {inputSummaryView === 'item' &&
                  inputSummaryData.groups.map((g, idx) => (
                    <div
                      key={idx}
                      className="rounded-2xl bg-slate-50/85 border border-slate-200/90 border-t-4 border-t-indigo-500 p-3 flex flex-col justify-between gap-2.5 min-w-0"
                    >
                      <div className="space-y-2">
                        <div className="flex items-center justify-between gap-1">
                          <span
                            contentEditable
                            suppressContentEditableWarning
                            onBlur={(e) =>
                              handleSummaryJobGroupEdit(g.indices, 'Measurement', e.currentTarget.innerText)
                            }
                            className="px-2 py-0.5 rounded-full font-mono font-semibold text-[10px] bg-sky-50 text-sky-700 border border-sky-200/70 truncate focus:outline-none"
                          >
                            {g.meas}
                          </span>
                          <span className="px-1.5 py-0.5 rounded-full text-[10px] font-semibold bg-white text-slate-500 border border-slate-200 shrink-0">
                            {g.indices.length}L
                          </span>
                        </div>
                        <div className="p-2 rounded-lg bg-white border border-slate-200/80 space-y-1">
                          <div
                            contentEditable
                            suppressContentEditableWarning
                            onBlur={(e) =>
                              handleSummaryJobGroupEdit(
                                g.indices,
                                'Item Description',
                                e.currentTarget.innerText
                              )
                            }
                            title={g.desc}
                            className="px-0.5 text-xs font-bold text-slate-800 line-clamp-2 leading-snug focus:outline-none"
                          >
                            {g.desc || '—'}
                          </div>
                          <div className="pt-1 border-t border-slate-100 flex items-center justify-between gap-1">
                            <span className="text-[9px] font-bold uppercase text-slate-400">Color</span>
                            <span
                              contentEditable
                              suppressContentEditableWarning
                              onBlur={(e) =>
                                handleSummaryJobGroupEdit(g.indices, 'Item Color', e.currentTarget.innerText)
                              }
                              className="px-1 text-[10px] font-bold text-indigo-600 truncate focus:outline-none"
                            >
                              {g.color || '—'}
                            </span>
                          </div>
                        </div>
                      </div>
                      <div className="pt-2 border-t border-slate-200 flex items-end justify-between gap-1 text-[11px]">
                        <div>
                          <span className="text-[9px] font-bold uppercase text-slate-400 block">Qty</span>
                          <div
                            contentEditable
                            suppressContentEditableWarning
                            onBlur={(e) =>
                              handleSummaryJobGroupEdit(g.indices, 'Qnty', e.currentTarget.innerText)
                            }
                            className="px-0.5 font-mono font-bold text-slate-800 focus:outline-none"
                          >
                            {formatNumber(g.qty)}
                          </div>
                        </div>
                        <div className="text-right">
                          <span className="text-[9px] font-bold uppercase text-slate-400 block">
                            @{g.rate.toFixed(3)}
                          </span>
                          <div
                            contentEditable
                            suppressContentEditableWarning
                            onBlur={(e) =>
                              handleSummaryJobGroupEdit(g.indices, 'Amount', e.currentTarget.innerText)
                            }
                            className="px-0.5 font-mono font-extrabold text-emerald-600 focus:outline-none"
                          >
                            ${g.amt.toFixed(2)}
                          </div>
                        </div>
                      </div>
                    </div>
                  ))}

                {inputSummaryView === 'file' &&
                  inputSummaryData.groups.map((g, idx) => (
                    <div
                      key={idx}
                      className="rounded-2xl bg-slate-50/85 border border-slate-200/90 border-t-4 border-t-violet-500 p-3 flex flex-col justify-between gap-2.5 min-w-0"
                    >
                      <div>
                        <span className="text-[9px] font-bold uppercase tracking-wider text-slate-400 block">
                          File
                        </span>
                        <div
                          contentEditable
                          suppressContentEditableWarning
                          onBlur={(e) =>
                            handleSummaryJobGroupEdit(g.indices, '_sourceFile', e.currentTarget.innerText)
                          }
                          title={g.file}
                          className="px-1 py-0.5 font-mono font-bold text-xs text-slate-800 mt-0.5 line-clamp-2 break-all focus:outline-none"
                        >
                          {g.file}
                        </div>
                      </div>
                      <div className="pt-2 border-t border-slate-200 flex items-end justify-between gap-1 text-[11px]">
                        <div>
                          <span className="text-[9px] font-bold uppercase text-slate-400 block">
                            {g.jobs.size}J / {g.indices.length}L
                          </span>
                          <span className="font-mono font-bold text-slate-800">{formatNumber(g.qty)}</span>
                        </div>
                        <div className="text-right">
                          <span className="text-[9px] font-bold uppercase text-slate-400 block">Total</span>
                          <span className="font-mono font-extrabold text-emerald-600">
                            ${g.amt.toFixed(2)}
                          </span>
                        </div>
                      </div>
                    </div>
                  ))}
              </div>
            ) : (
              /* Table Layout */
              <div className="overflow-x-auto rounded-xl border border-slate-200">
                <table className="w-full text-left border-collapse text-xs">
                  <thead className="bg-slate-50/90 text-slate-600 uppercase text-[10px] font-bold tracking-wider border-b border-slate-200">
                    {inputSummaryView === 'job' && (
                      <tr>
                        <th className="py-2.5 px-3">Job NO</th>
                        <th className="py-2.5 px-3">Style NO</th>
                        <th className="py-2.5 px-3">PO No</th>
                        <th className="py-2.5 px-3">My Descriptions &amp; My Colors</th>
                        <th className="py-2.5 px-3 text-right">Lines</th>
                        <th className="py-2.5 px-3 text-right">Total Qty</th>
                        <th className="py-2.5 px-3 text-right">Total Amount</th>
                      </tr>
                    )}
                    {inputSummaryView === 'item' && (
                      <tr>
                        <th className="py-2.5 px-3">My Description</th>
                        <th className="py-2.5 px-3">My Color</th>
                        <th className="py-2.5 px-3">Measurement / Spec</th>
                        <th className="py-2.5 px-3 text-right">Lines</th>
                        <th className="py-2.5 px-3 text-right">Total Qty</th>
                        <th className="py-2.5 px-3 text-right">Input Rate</th>
                        <th className="py-2.5 px-3 text-right">Total Amount</th>
                      </tr>
                    )}
                    {inputSummaryView === 'file' && (
                      <tr>
                        <th className="py-2.5 px-3">Source File Name</th>
                        <th className="py-2.5 px-3 text-right">Lines</th>
                        <th className="py-2.5 px-3 text-right">Jobs</th>
                        <th className="py-2.5 px-3 text-right">Total Qty</th>
                        <th className="py-2.5 px-3 text-right">Total Amount</th>
                      </tr>
                    )}
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {inputSummaryView === 'job' &&
                      inputSummaryData.groups.map((g, idx) => (
                        <tr key={idx} className="hover:bg-slate-50/70">
                          <td className="py-2 px-3 font-mono font-bold text-sky-700">{g.job || '—'}</td>
                          <td className="py-2 px-3 font-mono font-semibold">{g.style || '—'}</td>
                          <td className="py-2 px-3 font-mono text-slate-600">{g.po || '—'}</td>
                          <td className="py-2 px-3">
                            <div className="font-medium text-slate-800">{Array.from(g.descs).join(' + ')}</div>
                            <div className="text-[11px] text-indigo-600 font-bold">
                              My Color: {Array.from(g.colors).join(', ')}
                            </div>
                          </td>
                          <td className="py-2 px-3 text-right font-mono text-slate-500">{g.indices.length}</td>
                          <td className="py-2 px-3 text-right font-mono">{formatNumber(g.qty)}</td>
                          <td className="py-2 px-3 text-right font-mono font-bold text-emerald-600">
                            ${g.amt.toFixed(2)}
                          </td>
                        </tr>
                      ))}
                    {inputSummaryView === 'item' &&
                      inputSummaryData.groups.map((g, idx) => (
                        <tr key={idx} className="hover:bg-slate-50/70">
                          <td className="py-2 px-3 font-semibold text-slate-800">{g.desc || '—'}</td>
                          <td className="py-2 px-3 font-bold text-indigo-600">{g.color || '—'}</td>
                          <td className="py-2 px-3 font-mono text-sky-600">{g.meas}</td>
                          <td className="py-2 px-3 text-right font-mono text-slate-500">{g.indices.length}</td>
                          <td className="py-2 px-3 text-right font-mono">{formatNumber(g.qty)}</td>
                          <td className="py-2 px-3 text-right font-mono font-semibold text-emerald-700">
                            {g.rate.toFixed(4)}
                          </td>
                          <td className="py-2 px-3 text-right font-mono font-bold text-emerald-600">
                            ${g.amt.toFixed(2)}
                          </td>
                        </tr>
                      ))}
                    {inputSummaryView === 'file' &&
                      inputSummaryData.groups.map((g, idx) => (
                        <tr key={idx} className="hover:bg-slate-50/70">
                          <td className="py-2 px-3 font-mono font-semibold text-slate-800">{g.file}</td>
                          <td className="py-2 px-3 text-right font-mono text-slate-500">{g.indices.length}</td>
                          <td className="py-2 px-3 text-right font-mono">{g.jobs.size}</td>
                          <td className="py-2 px-3 text-right font-mono">{formatNumber(g.qty)}</td>
                          <td className="py-2 px-3 text-right font-mono font-bold text-emerald-600">
                            ${g.amt.toFixed(2)}
                          </td>
                        </tr>
                      ))}
                  </tbody>
                </table>
              </div>
            )}
          </section>
        )}

        {/* 4. UNIQUE MY DESCRIPTION & MY COLOR MASTER CARDS */}
        {hasData && (
          <section className="bg-white rounded-2xl border border-slate-200/90 border-t-4 border-t-indigo-600 p-5 sm:p-6 shadow-xs space-y-5">
            <div className="flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center gap-3">
                <span className="w-9 h-9 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center">
                  <Sparkles className="w-4 h-4" />
                </span>
                <div>
                  <div className="flex items-center gap-2">
                    <h2 className="text-sm sm:text-base font-bold text-slate-900">
                      Unique My Description &amp; My Color Master
                    </h2>
                    <span className="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-indigo-50 text-indigo-700 border border-indigo-200/70">
                      {uniqueMasterItems.length} Unique Item{uniqueMasterItems.length === 1 ? '' : 's'}
                    </span>
                  </div>
                  <p className="text-xs text-slate-500">
                    Grouped by polished My Description + My Color &bull; Edit SampleNo or Rate once to update all matching rows
                  </p>
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <button
                  type="button"
                  onClick={handleRePolishAllDescriptions}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-slate-100 hover:bg-slate-200/80 text-slate-700 transition cursor-pointer"
                >
                  <Wand2 className="w-3.5 h-3.5 text-indigo-600" />
                  <span>Re-Polish Descriptions</span>
                </button>
                <button
                  type="button"
                  onClick={handleReAutoAssignSampleNos}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-slate-100 hover:bg-slate-200/80 text-slate-700 transition cursor-pointer"
                >
                  <RefreshCw className="w-3.5 h-3.5 text-sky-600" />
                  <span>Auto SampleNos</span>
                </button>
                <button
                  type="button"
                  onClick={() => syncSamplesToCatalog(sheet1Rows, rawRecords, false)}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-emerald-50 hover:bg-emerald-100 text-emerald-700 border border-emerald-200/80 transition cursor-pointer"
                >
                  <BookmarkPlus className="w-3.5 h-3.5" />
                  <span>Save to Catalog</span>
                </button>
                <button
                  type="button"
                  onClick={handleAddEmptyRow}
                  className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white transition cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  <span>Add Item</span>
                </button>
              </div>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-4 xl:grid-cols-6 2xl:grid-cols-8 gap-3">
              {uniqueMasterItems.map((g, i) => {
                const dotClass = COLOR_DOT_MAP[g.color] || 'bg-indigo-500';
                return (
                  <div
                    key={g.key}
                    className="rounded-2xl bg-slate-50/85 border border-slate-200/90 border-t-4 border-t-indigo-500 p-3 flex flex-col justify-between gap-2.5 min-w-0"
                  >
                    <div className="space-y-2">
                      <div className="flex items-center justify-between gap-1">
                        <div className="flex items-center gap-1 min-w-0">
                          <span className="w-5 h-5 rounded-full bg-indigo-100 text-indigo-700 font-mono text-[10px] font-bold flex items-center justify-center shrink-0">
                            {i + 1}
                          </span>
                          <span
                            contentEditable
                            suppressContentEditableWarning
                            onBlur={(e) =>
                              handleUniqueGroupField(g.key, 'meas', e.currentTarget.innerText)
                            }
                            className="px-1.5 py-0.5 rounded-full font-mono font-semibold text-[10px] bg-sky-50 text-sky-700 border border-sky-200/80 truncate focus:outline-none"
                          >
                            {g.measSummary}
                          </span>
                        </div>
                        <span className="inline-flex items-center gap-1 px-1.5 py-0.5 rounded-full bg-white border border-slate-200 text-[10px] font-bold text-slate-800 shrink-0">
                          <span className={`w-2 h-2 rounded-full shrink-0 ${dotClass}`} />
                          <span
                            contentEditable
                            suppressContentEditableWarning
                            onBlur={(e) =>
                              handleUniqueGroupField(g.key, 'color', e.currentTarget.innerText)
                            }
                            className="px-0.5 focus:outline-none"
                          >
                            {g.color}
                          </span>
                        </span>
                      </div>

                      <div className="p-2 rounded-lg bg-white border border-slate-200/80">
                        <span className="text-[9px] font-bold uppercase tracking-wider text-slate-400 block">
                          My Description
                        </span>
                        <div
                          contentEditable
                          suppressContentEditableWarning
                          onBlur={(e) =>
                            handleUniqueGroupField(g.key, 'desc', e.currentTarget.innerText)
                          }
                          title={g.desc}
                          className="px-0.5 py-0.5 text-xs font-bold text-slate-900 line-clamp-2 leading-snug focus:outline-none"
                        >
                          {g.desc}
                        </div>
                      </div>

                      <div className="grid grid-cols-2 gap-1.5">
                        <div>
                          <label className="block text-[9px] font-bold uppercase tracking-wider text-slate-400 mb-0.5">
                            SampleNo
                          </label>
                          <input
                            type="text"
                            value={g.sampleNo}
                            onChange={(e) => handleUniqueGroupSampleNo(g.key, e.target.value)}
                            className="w-full px-2 py-1 rounded-lg font-mono font-bold text-[11px] bg-indigo-50/70 text-indigo-700 border border-indigo-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </div>
                        <div>
                          <label className="block text-[9px] font-bold uppercase tracking-wider text-slate-400 mb-0.5">
                            Rate
                          </label>
                          <input
                            type="number"
                            step="0.0001"
                            value={g.price}
                            onChange={(e) => handleUniqueGroupPrice(g.key, e.target.value)}
                            className="w-full px-2 py-1 rounded-lg font-mono font-bold text-[11px] text-right bg-emerald-50/70 text-emerald-700 border border-emerald-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </div>
                      </div>
                    </div>

                    <div className="pt-2 border-t border-slate-200 flex items-center justify-between text-[11px]">
                      <span className="text-slate-500 font-medium">
                        {g.rawIndices.length}L &bull;{' '}
                        <strong className="font-mono text-slate-800">{formatNumber(g.totalQty)}</strong>
                      </span>
                      <span className="font-mono font-extrabold text-xs text-emerald-600">
                        ${g.totalAmt.toFixed(2)}
                      </span>
                    </div>
                  </div>
                );
              })}
            </div>
          </section>
        )}

        {/* 5. OUTPUT DATA WORKSPACE */}
        {hasData && (
          <section
            ref={outputSectionRef}
            className="bg-white rounded-2xl border border-slate-200/90 border-t-4 border-t-emerald-600 shadow-xs overflow-hidden"
          >
            {/* Output Banner */}
            <div className="px-6 pt-5 pb-4 bg-slate-50/70 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-3">
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-emerald-600 text-white flex items-center justify-center shadow-xs">
                  <FileOutput className="w-5 h-5" />
                </div>
                <div>
                  <div className="flex items-center gap-2">
                    <h2 className="text-base font-bold text-slate-900">G-Format Output Data</h2>
                    <span className="px-2.5 py-0.5 rounded-full text-[11px] font-semibold bg-emerald-100 text-emerald-800">
                      Ready for ERP Upload
                    </span>
                  </div>
                  <p className="text-xs text-slate-500">
                    Live converted 23-column <strong>Sheet1</strong> breakdown &amp; 21-column <strong>Sheet2</strong> Sample Master output
                  </p>
                </div>
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={exportSheet1OnlyXLSX}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-white hover:bg-slate-50 text-emerald-700 border border-emerald-200 transition cursor-pointer"
                >
                  <FileDown className="w-3.5 h-3.5" />
                  <span>Sheet1 .xlsx</span>
                </button>
                <button
                  type="button"
                  onClick={exportGFormatXLSX}
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs transition cursor-pointer"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>Download Full G-Format .xlsx</span>
                </button>
              </div>
            </div>

            {/* Navigation Tabs + Sheet1 Controls */}
            <div className="border-b border-slate-200/80 px-6 py-3.5 flex flex-wrap items-center justify-between gap-4 bg-slate-50/40">
              <div className="flex items-center gap-2 overflow-x-auto">
                <button
                  type="button"
                  onClick={() => setActiveTab('sheet1')}
                  className={`px-4 py-2 rounded-xl text-xs font-semibold flex items-center gap-2 whitespace-nowrap transition cursor-pointer ${
                    activeTab === 'sheet1'
                      ? 'bg-indigo-600 text-white shadow-xs'
                      : 'text-slate-600 hover:bg-slate-100'
                  }`}
                >
                  <TableIcon className="w-4 h-4" />
                  <span>Output Sheet1 (23 Cols)</span>
                  <span
                    className={`px-2 py-0.5 rounded-full text-[11px] font-mono ${
                      activeTab === 'sheet1' ? 'bg-white/20 text-white' : 'bg-slate-200 text-slate-700'
                    }`}
                  >
                    {sheet1Rows.length}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => setActiveTab('sheet2')}
                  className={`px-4 py-2 rounded-xl text-xs font-semibold flex items-center gap-2 whitespace-nowrap transition cursor-pointer ${
                    activeTab === 'sheet2'
                      ? 'bg-indigo-600 text-white shadow-xs'
                      : 'text-slate-600 hover:bg-slate-100'
                  }`}
                >
                  <Database className="w-4 h-4" />
                  <span>Output Sheet2 (Samples)</span>
                  <span
                    className={`px-2 py-0.5 rounded-full text-[11px] font-mono ${
                      activeTab === 'sheet2' ? 'bg-white/20 text-white' : 'bg-slate-200 text-slate-700'
                    }`}
                  >
                    {sheet2Rows.length}
                  </span>
                </button>

                <button
                  type="button"
                  onClick={() => setActiveTab('raw')}
                  className={`px-4 py-2 rounded-xl text-xs font-semibold flex items-center gap-2 whitespace-nowrap transition cursor-pointer ${
                    activeTab === 'raw'
                      ? 'bg-indigo-600 text-white shadow-xs'
                      : 'text-slate-600 hover:bg-slate-100'
                  }`}
                >
                  <ScanSearch className="w-4 h-4" />
                  <span>Raw Data &amp; Measurements</span>
                </button>

                <button
                  type="button"
                  onClick={() => setActiveTab('analytics')}
                  className={`px-4 py-2 rounded-xl text-xs font-semibold flex items-center gap-2 whitespace-nowrap transition cursor-pointer ${
                    activeTab === 'analytics'
                      ? 'bg-indigo-600 text-white shadow-xs'
                      : 'text-slate-600 hover:bg-slate-100'
                  }`}
                >
                  <BarChart3 className="w-4 h-4" />
                  <span>Analytics &amp; Catalog</span>
                </button>
              </div>

              {activeTab === 'sheet1' && (
                <div className="flex flex-wrap items-center gap-2">
                  <button
                    type="button"
                    onClick={() => setBatchBarOpen((o) => !o)}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-amber-50 hover:bg-amber-100 text-amber-700 border border-amber-200/80 transition cursor-pointer"
                  >
                    <WandSparkles className="w-3.5 h-3.5" />
                    <span>Batch Find &amp; Replace</span>
                  </button>

                  <div className="relative">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={gridSearch}
                      onChange={(e) => setGridSearch(e.target.value)}
                      placeholder="Filter style, job, color..."
                      className="pl-8 pr-3.5 py-1.5 rounded-xl text-xs bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 w-44"
                    />
                  </div>

                  <select
                    value={filterSample}
                    onChange={(e) => setFilterSample(e.target.value)}
                    className="px-3 py-1.5 rounded-xl text-xs bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  >
                    <option value="">All Samples ({uniqueSamplesList.length})</option>
                    {uniqueSamplesList.map((s) => (
                      <option key={s} value={s}>
                        {s}
                      </option>
                    ))}
                  </select>

                  <select
                    value={filterColor}
                    onChange={(e) => setFilterColor(e.target.value)}
                    className="px-3 py-1.5 rounded-xl text-xs bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  >
                    <option value="">All My Colors ({uniqueColorsList.length})</option>
                    {uniqueColorsList.map((c) => (
                      <option key={c} value={c}>
                        {c}
                      </option>
                    ))}
                  </select>

                  <div className="inline-flex rounded-xl bg-slate-100 p-0.5 text-xs font-semibold border border-slate-200/70">
                    <button
                      type="button"
                      onClick={() => setColumnView('compact')}
                      className={`px-3 py-1 rounded-lg transition cursor-pointer ${
                        columnView === 'compact'
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      Compact
                    </button>
                    <button
                      type="button"
                      onClick={() => setColumnView('full')}
                      className={`px-3 py-1 rounded-lg transition cursor-pointer ${
                        columnView === 'full'
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      All 23 Cols
                    </button>
                  </div>

                  <button
                    type="button"
                    onClick={handleAddEmptyRow}
                    className="inline-flex items-center gap-1 px-3 py-1.5 rounded-xl text-xs font-semibold bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200/70 transition cursor-pointer"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    <span>Add Row</span>
                  </button>
                </div>
              )}
            </div>

            {/* Batch Find & Replace Bar */}
            {batchBarOpen && activeTab === 'sheet1' && (
              <div className="px-6 py-3.5 bg-amber-50 border-b border-amber-200 flex flex-wrap items-center justify-between gap-3 text-xs">
                <div className="flex items-center gap-2 font-bold text-amber-900">
                  <WandSparkles className="w-4 h-4 text-amber-600" />
                  <span>Batch Find &amp; Replace:</span>
                </div>
                <div className="flex flex-wrap items-center gap-2">
                  <select
                    value={batchTargetField}
                    onChange={(e) => setBatchTargetField(e.target.value)}
                    className="px-3 py-1.5 rounded-xl bg-white border border-amber-200 font-medium focus:outline-none"
                  >
                    <option value="Item Color">My Color (Item Color)</option>
                    <option value="Item Description">My Description</option>
                    <option value="Style NO">Style NO</option>
                    <option value="PO No">PO No</option>
                    <option value="Job NO">Job NO</option>
                    <option value="Rate">Rate / Price (Set Value)</option>
                    <option value="Remarks">Remarks</option>
                  </select>
                  <input
                    type="text"
                    value={batchFindVal}
                    onChange={(e) => setBatchFindVal(e.target.value)}
                    placeholder="Find text (blank = all)..."
                    className="px-3 py-1.5 rounded-xl bg-white border border-amber-200 w-44 focus:outline-none"
                  />
                  <input
                    type="text"
                    value={batchReplaceVal}
                    onChange={(e) => setBatchReplaceVal(e.target.value)}
                    placeholder="Replace / New value..."
                    className="px-3 py-1.5 rounded-xl bg-white border border-amber-200 w-44 focus:outline-none"
                  />
                  <label className="inline-flex items-center gap-1.5 font-medium text-amber-900 cursor-pointer select-none px-1">
                    <input
                      type="checkbox"
                      checked={batchSelectedOnly}
                      onChange={(e) => setBatchSelectedOnly(e.target.checked)}
                      className="rounded border-amber-300 text-amber-600"
                    />
                    <span>Selected rows only</span>
                  </label>
                  <button
                    type="button"
                    onClick={handleExecuteBatchUpdate}
                    className="px-3.5 py-1.5 rounded-xl font-semibold bg-amber-600 hover:bg-amber-700 text-white transition cursor-pointer"
                  >
                    Apply
                  </button>
                  <button
                    type="button"
                    onClick={handleClearBatchColumn}
                    className="px-3 py-1.5 rounded-xl font-semibold bg-rose-600 hover:bg-rose-700 text-white transition cursor-pointer"
                  >
                    Clear Column
                  </button>
                  <button
                    type="button"
                    onClick={() => setBatchBarOpen(false)}
                    className="p-1.5 rounded-lg text-amber-700 hover:bg-amber-200/60 cursor-pointer"
                  >
                    <X className="w-4 h-4" />
                  </button>
                </div>
              </div>
            )}

            {/* Bulk Selection Bar */}
            {selectedRowIndices.size > 0 && activeTab === 'sheet1' && (
              <div className="px-6 py-2.5 bg-indigo-600 text-white flex flex-wrap items-center justify-between gap-2 text-xs">
                <div className="flex items-center gap-2 font-semibold">
                  <CheckSquare className="w-4 h-4" />
                  <span>{selectedRowIndices.size} row(s) selected</span>
                </div>
                <div className="flex items-center gap-2">
                  <input
                    type="text"
                    value={bulkSampleNoInput}
                    onChange={(e) => setBulkSampleNoInput(e.target.value)}
                    placeholder="Set SampleNo (e.g. ELA001400)"
                    className="px-3 py-1 rounded-lg bg-white text-slate-900 text-xs font-mono w-48 focus:outline-none"
                  />
                  <button
                    type="button"
                    onClick={handleApplyBulkSampleNo}
                    className="px-3 py-1 rounded-lg bg-white text-indigo-700 font-semibold hover:bg-indigo-50 transition cursor-pointer"
                  >
                    Assign SampleNo
                  </button>
                  <button
                    type="button"
                    onClick={handleDeleteSelectedRows}
                    className="px-3 py-1 rounded-lg bg-rose-500 hover:bg-rose-600 text-white font-semibold transition cursor-pointer"
                  >
                    Delete Selected
                  </button>
                  <button
                    type="button"
                    onClick={() => setSelectedRowIndices(new Set())}
                    className="px-2.5 py-1 rounded-lg hover:bg-indigo-500 transition cursor-pointer"
                  >
                    Clear
                  </button>
                </div>
              </div>
            )}

            {/* TAB 1: SHEET1 */}
            {activeTab === 'sheet1' && (
              <div>
                <div className="px-6 py-3 bg-slate-50/60 border-b border-slate-200/70 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-500">
                  <div className="flex flex-wrap items-center gap-3">
                    <label className="inline-flex items-center gap-1.5 cursor-pointer font-medium text-slate-700">
                      <input
                        type="checkbox"
                        checked={includeBlankRow2}
                        onChange={(e) => setIncludeBlankRow2(e.target.checked)}
                        className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                      />
                      <span>Export Blank Row 2 (G-Format Standard)</span>
                    </label>
                    <span className="hidden sm:inline text-slate-300">|</span>
                    <span>Click header to sort &bull; Click any cell to edit inline</span>
                  </div>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={copySheet1ToClipboard}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl font-semibold bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 transition cursor-pointer"
                    >
                      <ClipboardCopy className="w-3.5 h-3.5 text-sky-600" />
                      <span>Copy Table</span>
                    </button>
                    <button
                      type="button"
                      onClick={exportSheet1OnlyXLSX}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl font-semibold bg-emerald-50 hover:bg-emerald-100 text-emerald-700 border border-emerald-200/80 transition cursor-pointer"
                    >
                      <FileDown className="w-3.5 h-3.5" />
                      <span>Download Sheet1 .xlsx</span>
                    </button>
                  </div>
                </div>

                <div className="overflow-x-auto max-h-[560px]">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="sticky top-0 z-10 bg-slate-50/90 text-slate-600 uppercase text-[10px] font-bold tracking-wider border-b border-slate-200">
                      <tr>
                        <th className="py-3 px-3 w-8">
                          <input
                            type="checkbox"
                            checked={
                              sheet1Rows.length > 0 && selectedRowIndices.size === sheet1Rows.length
                            }
                            onChange={(e) => {
                              if (e.target.checked) {
                                setSelectedRowIndices(new Set(sheet1Rows.map((_, i) => i)));
                              } else {
                                setSelectedRowIndices(new Set());
                              }
                            }}
                            className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                          />
                        </th>
                        <th className="py-3 px-2 w-10 text-slate-400">#</th>
                        {visibleSheet1Columns.map((c) => (
                          <th
                            key={c.key}
                            className={`group py-3 px-3 select-none whitespace-nowrap ${
                              c.numeric ? 'text-right' : ''
                            }`}
                          >
                            <div className="inline-flex items-center gap-1.5">
                              <span
                                onClick={() => {
                                  if (sortCol === c.key) setSortAsc((a) => !a);
                                  else {
                                    setSortCol(c.key);
                                    setSortAsc(true);
                                  }
                                }}
                                className="cursor-pointer hover:text-indigo-600 inline-flex items-center gap-1"
                              >
                                <span>{c.label}</span>
                                {sortCol === c.key && (
                                  <span className="text-indigo-600">{sortAsc ? '↑' : '↓'}</span>
                                )}
                              </span>
                              <button
                                type="button"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  handleClearSheet1Column(c.key, c.label);
                                }}
                                title={`Clear column ${c.label}`}
                                className="opacity-45 group-hover:opacity-100 p-0.5 rounded hover:bg-rose-100 text-slate-400 hover:text-rose-600 transition cursor-pointer"
                              >
                                <Eraser className="w-3 h-3" />
                              </button>
                            </div>
                          </th>
                        ))}
                        <th className="py-3 px-3 text-right whitespace-nowrap">Amount</th>
                        <th className="py-3 px-3 text-right w-16">Actions</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {displayedSheet1List.map(({ row, idx }, displayIdx) => {
                        const amt = (Number(row['BreakDownQTY']) || 0) * (Number(row['Price']) || 0);
                        const isChecked = selectedRowIndices.has(idx);
                        return (
                          <tr
                            key={idx}
                            className={
                              isChecked ? 'bg-indigo-50/60' : 'hover:bg-slate-50/90 transition-colors'
                            }
                          >
                            <td className="py-2.5 px-3">
                              <input
                                type="checkbox"
                                checked={isChecked}
                                onChange={(e) => {
                                  setSelectedRowIndices((prev) => {
                                    const next = new Set(prev);
                                    if (e.target.checked) next.add(idx);
                                    else next.delete(idx);
                                    return next;
                                  });
                                }}
                                className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                              />
                            </td>
                            <td className="py-2.5 px-2 font-mono text-slate-400">{displayIdx + 1}</td>
                            {visibleSheet1Columns.map((c) => {
                              const val = row[c.key] ?? '';
                              const isSample = c.key === 'SampleNo';
                              const isMyColor = c.key === 'KeyEntry2';
                              const isDesc = c.key === 'KeyEntry9';
                              return (
                                <td
                                  key={c.key}
                                  contentEditable
                                  suppressContentEditableWarning
                                  onBlur={(e) =>
                                    handleSheet1CellEdit(idx, c.key, e.currentTarget.innerText)
                                  }
                                  className={`py-2.5 px-3 rounded focus:bg-indigo-50 focus:outline-none ${
                                    c.numeric ? 'text-right font-mono' : ''
                                  } ${isSample ? 'font-mono font-bold text-indigo-600' : ''} ${
                                    isMyColor ? 'font-semibold text-slate-800' : ''
                                  } ${isDesc ? 'min-w-[200px] font-medium' : 'whitespace-nowrap'}`}
                                >
                                  {val}
                                </td>
                              );
                            })}
                            <td
                              contentEditable
                              suppressContentEditableWarning
                              onBlur={(e) =>
                                handleSheet1AmountEdit(idx, e.currentTarget.innerText)
                              }
                              className="py-2.5 px-3 text-right font-mono font-bold text-emerald-600 focus:bg-indigo-50 focus:outline-none"
                            >
                              {amt.toFixed(2)}
                            </td>
                            <td className="py-2.5 px-3 text-right whitespace-nowrap">
                              <button
                                type="button"
                                onClick={() => handleDuplicateSheet1Row(idx)}
                                className="p-1 text-slate-400 hover:text-indigo-600 cursor-pointer"
                                title="Duplicate row"
                              >
                                <Copy className="w-3.5 h-3.5" />
                              </button>
                              <button
                                type="button"
                                onClick={() => handleDeleteSheet1Row(idx)}
                                className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                                title="Delete row"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {/* TAB 2: SHEET2 */}
            {activeTab === 'sheet2' && (
              <div>
                <div className="px-6 py-3 bg-slate-50/60 border-b border-slate-200/70 flex flex-wrap items-center justify-between gap-2 text-xs">
                  <label className="inline-flex items-center gap-1.5 cursor-pointer font-medium text-slate-700">
                    <input
                      type="checkbox"
                      checked={populateSheet2}
                      onChange={(e) => setPopulateSheet2(e.target.checked)}
                      className="rounded border-slate-300 text-indigo-600 focus:ring-indigo-500"
                    />
                    <span>
                      Auto-populate Sheet2 rows on export (21 G-Format Master columns with polished SampleName)
                    </span>
                  </label>
                  <div className="flex items-center gap-2">
                    <button
                      type="button"
                      onClick={exportSheet2OnlyXLSX}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-emerald-50 hover:bg-emerald-100 text-emerald-700 border border-emerald-200/80 transition cursor-pointer"
                    >
                      <FileDown className="w-3.5 h-3.5" />
                      <span>Download Sheet2 .xlsx</span>
                    </button>
                    <button
                      type="button"
                      onClick={() => syncSamplesToCatalog(sheet1Rows, rawRecords, false)}
                      className="inline-flex items-center gap-1.5 px-3.5 py-1.5 rounded-xl text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white transition cursor-pointer"
                    >
                      <BookmarkPlus className="w-3.5 h-3.5" />
                      <span>Save All to Catalog</span>
                    </button>
                  </div>
                </div>

                <div className="overflow-x-auto max-h-[560px]">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="sticky top-0 z-10 bg-slate-50/90 text-slate-600 uppercase text-[10px] font-bold tracking-wider border-b border-slate-200">
                      <tr>
                        <th className="py-3 px-3 w-12">SampleNo</th>
                        <th className="py-3 px-3">My Color</th>
                        {sheet2Headers.map((h, i) => (
                          <th key={i} className="py-3 px-3 whitespace-nowrap">
                            {h}
                          </th>
                        ))}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {sheet2Rows.map((row) => (
                        <tr key={row._sampleNo} className="hover:bg-slate-50/80">
                          <td className="py-2.5 px-3 font-mono font-bold text-indigo-600 whitespace-nowrap">
                            {row._sampleNo}
                          </td>
                          <td className="py-2.5 px-3 font-semibold whitespace-nowrap">
                            {row._myColor || ''}
                          </td>
                          {DEFAULT_SHEET2_HEADERS.map((key) => (
                            <td
                              key={key}
                              contentEditable
                              suppressContentEditableWarning
                              onBlur={(e) => {
                                const val = e.currentTarget.innerText.trim();
                                setSheet2Edits((prev) => ({
                                  ...prev,
                                  [row._sampleNo]: {
                                    ...(prev[row._sampleNo] || {}),
                                    [key]: val,
                                  },
                                }));
                              }}
                              className={`py-2.5 px-3 whitespace-nowrap focus:bg-indigo-50 focus:outline-none ${
                                key === 'SampleName' ? 'font-semibold text-slate-900' : ''
                              }`}
                            >
                              {row[key] ?? ''}
                            </td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {/* TAB 3: RAW DATA & MEASUREMENTS */}
            {activeTab === 'raw' && (
              <div>
                <div className="px-6 py-3 bg-slate-50/60 border-b border-slate-200/70 flex flex-wrap items-center justify-between gap-2 text-xs">
                  <span className="text-slate-600">
                    Parsed buyer columns + extracted <strong>Width</strong>, <strong>Length</strong>,{' '}
                    <strong>Height</strong>, <strong>Unit</strong> &amp; <strong>Spec</strong> (all cells inline-editable).
                  </span>
                  <div className="flex items-center gap-2">
                    <span className="font-mono text-[11px] px-3 py-1 rounded-full bg-indigo-50 text-indigo-700 border border-indigo-200/70">
                      {detectedColumns.length} Columns Detected
                    </span>
                    <button
                      type="button"
                      onClick={exportRawDataXLSX}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-sky-50 hover:bg-sky-100 text-sky-700 border border-sky-200/80 transition cursor-pointer"
                    >
                      <FileDown className="w-3.5 h-3.5" />
                      <span>Export Raw .xlsx</span>
                    </button>
                    <button
                      type="button"
                      onClick={handleAddEmptyRow}
                      className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white transition cursor-pointer"
                    >
                      <Plus className="w-3.5 h-3.5" />
                      <span>Add Raw Line</span>
                    </button>
                  </div>
                </div>

                <div className="overflow-x-auto max-h-[560px]">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead className="sticky top-0 z-10 bg-slate-50/90 text-slate-600 uppercase text-[10px] font-bold tracking-wider border-b border-slate-200">
                      <tr>
                        <th className="py-3 px-3">#</th>
                        <th className="py-3 px-3 bg-sky-50/80 text-sky-700">W</th>
                        <th className="py-3 px-3 bg-sky-50/80 text-sky-700">L</th>
                        <th className="py-3 px-3 bg-sky-50/80 text-sky-700">H</th>
                        <th className="py-3 px-3 bg-sky-50/80 text-sky-700">Unit</th>
                        <th className="py-3 px-3 bg-sky-50/80 text-sky-700">Spec</th>
                        {detectedColumns.map((c) => (
                          <th key={c} className="py-3 px-3 whitespace-nowrap">
                            {c === 'Item Color'
                              ? 'Item Color (My Color)'
                              : c === 'Item Description'
                              ? 'Item Description (My Desc)'
                              : c}
                          </th>
                        ))}
                        <th className="py-3 px-3 text-right">Del</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {rawRecords.map((rec, i) => {
                        const m = rec._meas || {};
                        return (
                          <tr key={i} className="hover:bg-slate-50/80">
                            <td className="py-2.5 px-3 font-mono text-slate-400">{i + 1}</td>
                            {['width', 'length', 'height', 'unit', 'spec'].map((mk) => (
                              <td
                                key={mk}
                                contentEditable
                                suppressContentEditableWarning
                                onBlur={(e) => {
                                  const val = e.currentTarget.innerText.trim();
                                  pushHistory();
                                  setRawRecords((prev) =>
                                    prev.map((r, rIdx) => {
                                      if (rIdx !== i) return r;
                                      const nextM = { ...(r._meas || {}), [mk]: val };
                                      const parts = [];
                                      if (nextM.width) parts.push(`${nextM.width} ${nextM.unit}`.trim());
                                      if (nextM.spec) parts.push(nextM.spec);
                                      nextM.summary = parts.join(' | ') || 'Standard';
                                      return { ...r, _meas: nextM };
                                    })
                                  );
                                }}
                                className="py-2.5 px-3 font-mono text-sky-700 focus:bg-indigo-50 focus:outline-none"
                              >
                                {m[mk] || ''}
                              </td>
                            ))}
                            {detectedColumns.map((c) => (
                              <td
                                key={c}
                                contentEditable
                                suppressContentEditableWarning
                                onBlur={(e) => {
                                  const trimmed = e.currentTarget.innerText.trim();
                                  pushHistory();
                                  setRawRecords((prev) =>
                                    prev.map((r, rIdx) => {
                                      if (rIdx !== i) return r;
                                      const copy = { ...r };
                                      if (c === 'Qnty' || c === 'Rate' || c === 'Amount') {
                                        const num = parseFloat(trimmed.replace(/,/g, ''));
                                        copy[c] = Number.isNaN(num) ? 0 : num;
                                      } else if (c === 'Item Color') {
                                        copy['Item Color'] = trimmed.toUpperCase();
                                      } else if (c === 'Item Description') {
                                        copy['Item Description'] = trimmed;
                                        copy['Raw Description'] = trimmed;
                                        copy._meas = extractMeasurements(trimmed);
                                      } else {
                                        copy[c] = trimmed;
                                      }
                                      return copy;
                                    })
                                  );
                                }}
                                className={`py-2.5 px-3 whitespace-nowrap focus:bg-indigo-50 focus:outline-none ${
                                  c === 'Item Color' ? 'font-semibold text-indigo-600' : ''
                                } ${c === 'Item Description' ? 'font-medium' : ''}`}
                              >
                                {rec[c] ?? ''}
                              </td>
                            ))}
                            <td className="py-2.5 px-3 text-right">
                              <button
                                type="button"
                                onClick={() => {
                                  pushHistory();
                                  setRawRecords((prev) => prev.filter((_, rIdx) => rIdx !== i));
                                }}
                                className="p-1 text-slate-400 hover:text-rose-600 cursor-pointer"
                                title="Delete raw line"
                              >
                                <Trash2 className="w-3.5 h-3.5" />
                              </button>
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            )}

            {/* TAB 4: ANALYTICS & CATALOG */}
            {activeTab === 'analytics' && (
              <div className="p-6 space-y-6">
                <div className="p-5 rounded-2xl border border-emerald-200 bg-emerald-50/60 flex flex-wrap items-center justify-between gap-4">
                  <div className="flex items-center gap-3.5">
                    <div className="w-11 h-11 rounded-xl bg-emerald-600 text-white flex items-center justify-center">
                      <CheckCircle2 className="w-5 h-5" />
                    </div>
                    <div>
                      <h3 className="text-sm font-bold text-slate-900">
                        Amount Reconciliation &amp; Multi-Dimensional Breakdown
                      </h3>
                      <p className="text-xs text-slate-600 mt-0.5">
                        {metadata.buyerTotalAmount !== null
                          ? `Calculated Total: $${kpiMetrics.totalAmt.toFixed(
                              2
                            )} vs. Document Stated Total: $${metadata.buyerTotalAmount.toFixed(
                              2
                            )} (Variance: $${Math.abs(
                              kpiMetrics.totalAmt - metadata.buyerTotalAmount
                            ).toFixed(2)})`
                          : `Calculated Total across ${sheet1Rows.length} rows: $${kpiMetrics.totalAmt.toFixed(
                              2
                            )}`}
                      </p>
                    </div>
                  </div>
                  <button
                    type="button"
                    onClick={exportGFormatXLSX}
                    className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white transition cursor-pointer"
                  >
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    <span>Export Full Workbook .xlsx</span>
                  </button>
                </div>

                <div className="grid grid-cols-1 lg:grid-cols-12 gap-6">
                  <div className="lg:col-span-7 space-y-6">
                    <div className="bg-slate-50/70 rounded-2xl border border-slate-200 p-5">
                      <h3 className="text-sm font-bold mb-3.5 flex items-center gap-2">
                        <PieChart className="w-4 h-4 text-indigo-600" />
                        <span>Breakdown by SampleNo &amp; My Color</span>
                      </h3>
                      <div className="overflow-x-auto">
                        <table className="w-full text-left border-collapse text-xs">
                          <thead className="border-b border-slate-200 text-[10px] font-bold uppercase text-slate-500">
                            <tr>
                              <th className="py-2 px-2">SampleNo</th>
                              <th className="py-2 px-2">My Color</th>
                              <th className="py-2 px-2">My Description</th>
                              <th className="py-2 px-2 text-right">Rows</th>
                              <th className="py-2 px-2 text-right">Total Qty</th>
                              <th className="py-2 px-2 text-right">Rate</th>
                              <th className="py-2 px-2 text-right">Amount</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200/60">
                            {analyticsData.sampleRows.map((g) => (
                              <tr key={g.sampleNo}>
                                <td className="py-2.5 px-2 font-mono font-bold text-indigo-600">
                                  {g.sampleNo}
                                </td>
                                <td className="py-2.5 px-2 font-semibold">{g.color}</td>
                                <td className="py-2.5 px-2 truncate max-w-[200px]">{g.desc}</td>
                                <td className="py-2.5 px-2 text-right font-mono">{g.rows}</td>
                                <td className="py-2.5 px-2 text-right font-mono">
                                  {formatNumber(g.qty)}
                                </td>
                                <td className="py-2.5 px-2 text-right font-mono">
                                  {g.rate.toFixed(4)}
                                </td>
                                <td className="py-2.5 px-2 text-right font-mono font-bold text-emerald-600">
                                  ${g.amt.toFixed(2)}
                                </td>
                              </tr>
                            ))}
                          </tbody>
                        </table>
                      </div>
                    </div>

                    <div className="grid grid-cols-1 sm:grid-cols-2 gap-5">
                      <div className="bg-slate-50/70 rounded-2xl border border-slate-200 p-5">
                        <h4 className="text-xs font-bold uppercase tracking-wider text-indigo-600 mb-3.5 flex items-center gap-1.5">
                          <Palette className="w-3.5 h-3.5" />
                          <span>Spend Share by My Color</span>
                        </h4>
                        <div className="space-y-3 text-xs">
                          {analyticsData.colorList.map(([c, v]) => {
                            const pct =
                              kpiMetrics.totalAmt > 0
                                ? Math.min(100, (v.amt / kpiMetrics.totalAmt) * 100)
                                : 0;
                            return (
                              <div key={c} className="space-y-1">
                                <div className="flex items-center justify-between">
                                  <span className="font-bold text-slate-800">{c}</span>
                                  <span className="font-mono text-slate-500">
                                    {pct.toFixed(1)}% &bull;{' '}
                                    <strong className="text-emerald-600">${v.amt.toFixed(2)}</strong>
                                  </span>
                                </div>
                                <div className="w-full h-2 rounded-full bg-slate-200 overflow-hidden">
                                  <div
                                    className="h-full rounded-full bg-indigo-600"
                                    style={{ width: `${pct}%` }}
                                  />
                                </div>
                              </div>
                            );
                          })}
                        </div>
                      </div>

                      <div className="bg-slate-50/70 rounded-2xl border border-slate-200 p-5">
                        <h4 className="text-xs font-bold uppercase tracking-wider text-sky-600 mb-3.5 flex items-center gap-1.5">
                          <Briefcase className="w-3.5 h-3.5" />
                          <span>Spend Share by Job NO</span>
                        </h4>
                        <div className="space-y-3 text-xs">
                          {analyticsData.jobList.map(([j, v]) => {
                            const pct =
                              kpiMetrics.totalAmt > 0
                                ? Math.min(100, (v.amt / kpiMetrics.totalAmt) * 100)
                                : 0;
                            return (
                              <div key={j} className="space-y-1">
                                <div className="flex items-center justify-between">
                                  <span className="font-mono font-bold text-slate-800">{j}</span>
                                  <span className="font-mono text-slate-500">
                                    {pct.toFixed(1)}% &bull;{' '}
                                    <strong className="text-emerald-600">${v.amt.toFixed(2)}</strong>
                                  </span>
                                </div>
                                <div className="w-full h-2 rounded-full bg-slate-200 overflow-hidden">
                                  <div
                                    className="h-full rounded-full bg-sky-500"
                                    style={{ width: `${pct}%` }}
                                  />
                                </div>
                              </div>
                            );
                          })}
                        </div>
                      </div>
                    </div>
                  </div>

                  {/* Persistent Catalog */}
                  <div className="lg:col-span-5 bg-slate-50/70 rounded-2xl border border-slate-200 p-5 flex flex-col justify-between">
                    <div>
                      <div className="flex flex-wrap items-center justify-between gap-2 mb-3">
                        <h3 className="text-sm font-bold flex items-center gap-2">
                          <DatabaseZap className="w-4 h-4 text-emerald-600" />
                          <span>Persistent SampleNo Catalog</span>
                        </h3>
                        <div className="flex flex-wrap items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => syncSamplesToCatalog(sheet1Rows, rawRecords, false)}
                            className="text-[11px] font-semibold px-2.5 py-1 rounded-lg bg-indigo-600 hover:bg-indigo-700 text-white transition cursor-pointer"
                          >
                            + Sync Active
                          </button>
                          <button
                            type="button"
                            onClick={exportCatalogXLSX}
                            className="text-[11px] font-semibold px-2.5 py-1 rounded-lg bg-emerald-50 text-emerald-700 border border-emerald-200 hover:bg-emerald-100 transition cursor-pointer"
                          >
                            Export .xlsx
                          </button>
                          <button
                            type="button"
                            onClick={exportCatalogJSON}
                            className="text-[11px] font-medium px-2 py-1 rounded-lg bg-white border border-slate-200 hover:bg-slate-100 transition cursor-pointer"
                          >
                            JSON
                          </button>
                          <label className="text-[11px] font-medium px-2 py-1 rounded-lg bg-white border border-slate-200 hover:bg-slate-100 cursor-pointer transition">
                            Import
                            <input
                              type="file"
                              accept=".json"
                              className="hidden"
                              onChange={importCatalogJSON}
                            />
                          </label>
                        </div>
                      </div>
                      <p className="text-xs text-slate-500 mb-3">
                        Remembers SampleNos &amp; Prices in local storage for future buyer uploads.
                      </p>
                      <div className="overflow-x-auto max-h-[340px]">
                        <table className="w-full text-left border-collapse text-xs">
                          <thead className="border-b border-slate-200 text-[10px] font-bold uppercase text-slate-500">
                            <tr>
                              <th className="py-2 px-2">SampleNo</th>
                              <th className="py-2 px-2">My Description</th>
                              <th className="py-2 px-2">My Color</th>
                              <th className="py-2 px-2 text-right">Price</th>
                              <th className="py-2 px-2 text-right">Del</th>
                            </tr>
                          </thead>
                          <tbody className="divide-y divide-slate-200/60">
                            {catalog.length === 0 ? (
                              <tr>
                                <td colSpan={5} className="py-8 text-center text-slate-400">
                                  No samples in catalog yet.
                                </td>
                              </tr>
                            ) : (
                              catalog.map((c, idx) => (
                                <tr key={idx}>
                                  <td className="py-2 px-2 font-mono font-bold text-indigo-600">
                                    {c.sampleNo}
                                  </td>
                                  <td className="py-2 px-2 max-w-[160px] truncate">{c.desc}</td>
                                  <td className="py-2 px-2 font-semibold">{c.color || ''}</td>
                                  <td className="py-2 px-2 text-right font-mono">
                                    {Number(c.price || 0).toFixed(4)}
                                  </td>
                                  <td className="py-2 px-2 text-right">
                                    <button
                                      type="button"
                                      onClick={() => {
                                        const next = catalog.filter((_, i) => i !== idx);
                                        setCatalog(next);
                                        try {
                                          localStorage.setItem(
                                            'trimflow_sample_catalog_v4',
                                            JSON.stringify(next)
                                          );
                                        } catch {}
                                      }}
                                      className="text-slate-400 hover:text-rose-600 cursor-pointer"
                                    >
                                      <X className="w-3.5 h-3.5" />
                                    </button>
                                  </td>
                                </tr>
                              ))
                            )}
                          </tbody>
                        </table>
                      </div>
                    </div>
                    <div className="mt-4 pt-3 border-t border-slate-200 flex justify-between items-center text-xs">
                      <span className="text-slate-500 font-medium">{catalog.length} saved samples</span>
                      <button
                        type="button"
                        onClick={() => {
                          setCatalog([]);
                          try {
                            localStorage.setItem('trimflow_sample_catalog_v4', '[]');
                          } catch {}
                          showToast('Sample Catalog cleared.', 'info');
                        }}
                        className="text-rose-600 font-medium hover:underline cursor-pointer"
                      >
                        Reset Defaults
                      </button>
                    </div>
                  </div>
                </div>
              </div>
            )}
          </section>
        )}
      </div>

      {/* MAPPING STUDIO DRAWER */}
      {mappingDrawerOpen && (
        <>
          <div
            onClick={() => setMappingDrawerOpen(false)}
            className="fixed inset-0 bg-slate-950/50 backdrop-blur-xs z-40"
          />
          <aside className="fixed top-0 right-0 h-full w-full max-w-2xl bg-white border-l border-slate-200 z-50 flex flex-col shadow-2xl">
            <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h2 className="text-base font-bold flex items-center gap-2 text-slate-900">
                  <SlidersHorizontal className="w-4 h-4 text-indigo-600" />
                  <span>Dynamic 23-Column G-Format Mapping Studio</span>
                </h2>
                <p className="text-xs text-slate-500">
                  Map any buyer column, extracted measurement, static default, or composite formula
                </p>
              </div>
              <button
                type="button"
                onClick={() => setMappingDrawerOpen(false)}
                className="p-2 rounded-xl hover:bg-slate-100 text-slate-500 cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <div className="px-5 py-3 bg-slate-50 border-b border-slate-200 space-y-3">
              <div className="flex flex-wrap items-center gap-2">
                <select
                  value={activePreset}
                  onChange={(e) => handleApplyPreset(e.target.value)}
                  className="flex-1 min-w-[180px] px-3 py-1.5 rounded-xl text-xs font-medium bg-white border border-slate-200"
                >
                  <option value="auto-dynamic">Auto-Dynamic (Smart Match)</option>
                  <option value="barakah-contrast">
                    Barakah Contrast Color (Style + My Color + PO + Job)
                  </option>
                  <option value="ovs-standard">
                    OVS / Crosswear Standard (Style + My Color + PO + Job + Desc)
                  </option>
                  <option value="full-enriched">
                    Full Enriched ERP (Buyer + Merchant + Measurements)
                  </option>
                  {Object.entries(customPresets).map(([k, v]) => (
                    <option key={k} value={k}>
                      Saved: {v.name}
                    </option>
                  ))}
                </select>
                <button
                  type="button"
                  onClick={() => {
                    setMappingRules(buildSmartMappingRules(detectedColumns, rawRecords));
                    setActivePreset('auto-dynamic');
                    showToast('Smart Auto-Map aligned columns.', 'success');
                  }}
                  className="px-3 py-1.5 rounded-xl text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white transition cursor-pointer"
                >
                  1-Click Smart Auto-Map
                </button>
              </div>

              <div className="flex flex-wrap items-center gap-2">
                <input
                  type="text"
                  value={newPresetName}
                  onChange={(e) => setNewPresetName(e.target.value)}
                  placeholder="Save current rules as buyer preset..."
                  className="flex-1 px-3 py-1.5 rounded-xl text-xs bg-white border border-slate-200"
                />
                <button
                  type="button"
                  onClick={handleSaveCustomPreset}
                  className="px-3 py-1.5 rounded-xl text-xs font-medium bg-slate-200 hover:bg-slate-300 text-slate-800 transition cursor-pointer"
                >
                  Save Preset
                </button>
              </div>

              <div className="grid grid-cols-2 sm:grid-cols-4 gap-2 pt-1 text-xs">
                <div>
                  <label className="block text-[10px] text-slate-400 uppercase font-semibold">
                    SampleNo Mode
                  </label>
                  <select
                    value={sampleConfig.prefixMode}
                    onChange={(e) =>
                      setSampleConfig((prev) => ({ ...prev, prefixMode: e.target.value }))
                    }
                    className="w-full mt-0.5 px-2 py-1 rounded-lg bg-white border border-slate-200"
                  >
                    <option value="fixed">Fixed Prefix (ELA)</option>
                    <option value="group">Auto from Item Group</option>
                  </select>
                </div>
                <div>
                  <label className="block text-[10px] text-slate-400 uppercase font-semibold">
                    Prefix
                  </label>
                  <input
                    type="text"
                    value={sampleConfig.prefix}
                    onChange={(e) =>
                      setSampleConfig((prev) => ({
                        ...prev,
                        prefix: e.target.value.trim() || 'ELA',
                      }))
                    }
                    className="w-full mt-0.5 px-2 py-1 rounded-lg font-mono bg-white border border-slate-200"
                  />
                </div>
                <div>
                  <label className="block text-[10px] text-slate-400 uppercase font-semibold">
                    Start Seq #
                  </label>
                  <input
                    type="number"
                    value={sampleConfig.startNum}
                    onChange={(e) =>
                      setSampleConfig((prev) => ({
                        ...prev,
                        startNum: parseInt(e.target.value, 10) || 1390,
                      }))
                    }
                    className="w-full mt-0.5 px-2 py-1 rounded-lg font-mono bg-white border border-slate-200"
                  />
                </div>
                <div>
                  <label className="block text-[10px] text-slate-400 uppercase font-semibold">
                    Zero Padding
                  </label>
                  <input
                    type="number"
                    min={3}
                    max={10}
                    value={sampleConfig.padLength}
                    onChange={(e) =>
                      setSampleConfig((prev) => ({
                        ...prev,
                        padLength: parseInt(e.target.value, 10) || 6,
                      }))
                    }
                    className="w-full mt-0.5 px-2 py-1 rounded-lg font-mono bg-white border border-slate-200"
                  />
                </div>
              </div>
            </div>

            <div className="flex-1 overflow-y-auto p-5 space-y-2.5">
              {SHEET1_FIELD_KEYS.map((fieldKey, idx) => {
                const headerLabel = sheet1Headers[idx] || fieldKey;
                const rule = mappingRules[fieldKey] || { mode: 'empty', value: '' };
                return (
                  <div
                    key={fieldKey}
                    className="p-3 rounded-xl border border-slate-200 bg-slate-50/70 grid grid-cols-12 gap-2.5 items-center"
                  >
                    <div className="col-span-4">
                      <span className="text-[10px] font-mono text-slate-400 block">
                        Col {idx + 1} ({fieldKey})
                      </span>
                      <span className="text-xs font-semibold text-slate-800">{headerLabel}</span>
                    </div>
                    <div className="col-span-4">
                      <select
                        value={rule.mode}
                        onChange={(e) => {
                          const newMode = e.target.value;
                          const cols = detectedColumns.length ? detectedColumns : ['Style NO'];
                          let defaultVal = '';
                          if (newMode === 'col') defaultVal = cols[0];
                          else if (newMode === 'meas') defaultVal = 'width';
                          else if (newMode === 'meta') defaultVal = 'buyer';
                          else if (newMode === 'formula') defaultVal = '{Item Description}';
                          pushHistory();
                          setMappingRules((prev) => ({
                            ...prev,
                            [fieldKey]: { mode: newMode, value: defaultVal },
                          }));
                        }}
                        className="w-full px-2 py-1.5 rounded-lg text-xs bg-white border border-slate-200"
                      >
                        <option value="empty">Blank (Empty)</option>
                        <option value="col">Buyer Column</option>
                        <option value="meas">Extracted Measurement</option>
                        <option value="meta">Document Metadata</option>
                        <option value="static">Static Value</option>
                        <option value="formula">Composite Formula</option>
                        <option value="auto_sample">Auto SampleNo</option>
                      </select>
                    </div>
                    <div className="col-span-4">
                      {rule.mode === 'empty' && (
                        <span className="text-[11px] text-slate-400 italic">Leave Blank</span>
                      )}
                      {rule.mode === 'auto_sample' && (
                        <span className="text-[11px] font-mono text-indigo-600">
                          Auto-assigned SampleNo
                        </span>
                      )}
                      {rule.mode === 'col' && (
                        <select
                          value={rule.value}
                          onChange={(e) => {
                            pushHistory();
                            setMappingRules((prev) => ({
                              ...prev,
                              [fieldKey]: { mode: 'col', value: e.target.value },
                            }));
                          }}
                          className="w-full px-2.5 py-1.5 rounded-lg text-xs bg-white border border-slate-200"
                        >
                          <option value="">-- Select Buyer Column --</option>
                          {detectedColumns.map((c) => (
                            <option key={c} value={c}>
                              {c === 'Item Color'
                                ? 'Item Color (My Color)'
                                : c === 'Item Description'
                                ? 'Item Description (My Desc)'
                                : c}
                            </option>
                          ))}
                        </select>
                      )}
                      {rule.mode === 'meas' && (
                        <select
                          value={rule.value}
                          onChange={(e) => {
                            pushHistory();
                            setMappingRules((prev) => ({
                              ...prev,
                              [fieldKey]: { mode: 'meas', value: e.target.value },
                            }));
                          }}
                          className="w-full px-2.5 py-1.5 rounded-lg text-xs bg-white border border-slate-200"
                        >
                          <option value="width">Extracted Width</option>
                          <option value="unit">Measurement Unit</option>
                          <option value="spec">Yarn/Trim Spec</option>
                          <option value="length">Extracted Length</option>
                          <option value="height">Extracted Height</option>
                          <option value="summary">Full Measurement Summary</option>
                        </select>
                      )}
                      {rule.mode === 'meta' && (
                        <select
                          value={rule.value}
                          onChange={(e) => {
                            pushHistory();
                            setMappingRules((prev) => ({
                              ...prev,
                              [fieldKey]: { mode: 'meta', value: e.target.value },
                            }));
                          }}
                          className="w-full px-2.5 py-1.5 rounded-lg text-xs bg-white border border-slate-200"
                        >
                          <option value="bookingNo">Booking No</option>
                          <option value="bookingDate">Booking Date</option>
                          <option value="deliveryDate">Delivery Date</option>
                          <option value="customer">Customer / Factory</option>
                          <option value="buyer">Buyer Name</option>
                          <option value="merchant">Dealing Merchant</option>
                          <option value="remarks">Document Remarks</option>
                        </select>
                      )}
                      {(rule.mode === 'static' || rule.mode === 'formula') && (
                        <input
                          type="text"
                          value={rule.value}
                          placeholder={
                            rule.mode === 'formula'
                              ? 'e.g. {Item Description} ({Item Color})'
                              : 'Enter static text...'
                          }
                          onChange={(e) => {
                            pushHistory();
                            setMappingRules((prev) => ({
                              ...prev,
                              [fieldKey]: { mode: rule.mode, value: e.target.value },
                            }));
                          }}
                          className="w-full px-2.5 py-1.5 rounded-lg text-xs font-mono bg-white border border-slate-200"
                        />
                      )}
                    </div>
                  </div>
                );
              })}
            </div>

            <div className="px-5 py-3.5 border-t border-slate-200 bg-slate-50 flex items-center justify-between">
              <span className="text-xs text-slate-500">All 23 G-Format columns mapped &amp; live</span>
              <button
                type="button"
                onClick={() => setMappingDrawerOpen(false)}
                className="px-4 py-2 rounded-xl text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white transition cursor-pointer"
              >
                Done &amp; Apply
              </button>
            </div>
          </aside>
        </>
      )}

      {/* PASTE TEXT MODAL */}
      {pasteModalOpen && (
        <div className="fixed inset-0 bg-slate-950/60 backdrop-blur-xs z-50 flex items-center justify-center p-4">
          <div className="bg-white rounded-2xl border border-slate-200 max-w-2xl w-full p-5 shadow-2xl space-y-4">
            <div className="flex items-center justify-between">
              <h3 className="text-base font-bold flex items-center gap-2 text-slate-900">
                <ClipboardPaste className="w-4 h-4 text-indigo-600" />
                <span>Paste Raw Buyer Booking Text / Table</span>
              </h3>
              <button
                type="button"
                onClick={() => setPasteModalOpen(false)}
                className="p-1.5 rounded-lg hover:bg-slate-100 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <textarea
              rows={10}
              value={pasteText}
              onChange={(e) => setPasteText(e.target.value)}
              placeholder="Paste text from buyer PDF, email, or Excel here..."
              className="w-full rounded-xl p-3 text-xs font-mono bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
            />
            <div className="flex justify-end gap-2">
              <button
                type="button"
                onClick={() => setPasteModalOpen(false)}
                className="px-4 py-2 rounded-xl text-xs font-medium bg-slate-100 hover:bg-slate-200 text-slate-700 cursor-pointer"
              >
                Cancel
              </button>
              <button
                type="button"
                onClick={handleProcessPastedText}
                className="px-4 py-2 rounded-xl text-xs font-semibold bg-indigo-600 hover:bg-indigo-700 text-white cursor-pointer"
              >
                Parse &amp; Map Data
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/crosswear-trimflow-g-format'],
};
