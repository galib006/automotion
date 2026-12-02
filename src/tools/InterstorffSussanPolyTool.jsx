import React, { useState, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  Upload,
  CheckCircle2,
  AlertCircle,
  Download,
  Plus,
  RotateCcw,
  Trash2,
  ShieldCheck,
  FileSpreadsheet,
  LayoutGrid,
} from 'lucide-react';

/* ---------- CONSTANTS & HEADERS ---------- */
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

const SHEET1_COL_WIDTHS = [
  31, 20, 38, 10, 14, 20, 23, 4, 9, 16, 10, 12, 7, 15, 22, 15, 14, 7, 55, 9, 5,
  7, 8,
];

/* ---------- PURE PARSING & CALCULATION HELPERS ---------- */
function txt(v) {
  return v == null ? '' : String(v);
}

function num(v) {
  if (typeof v === 'number' && !isNaN(v)) return v;
  if (typeof v === 'string' && v.trim() !== '') {
    const n = Number(v.replace(/,/g, '').trim());
    if (!isNaN(n)) return n;
  }
  return null;
}

function cleanName(s) {
  return txt(s).replace(/\s+/g, ' ').trim();
}

function slugify(s) {
  return (
    cleanName(s)
      .replace(/[^a-zA-Z0-9_-]+/g, '_')
      .replace(/^_+|_+$/g, '') || 'Sheet'
  );
}

function priceOf(s) {
  const p = txt(s).match(/\$\s*([\d.]+)\s*(?:\/\s*dz)?/i);
  return p ? parseFloat(p[1]) : null;
}

function detectUnit(str) {
  if (/\bmm\b/i.test(str)) return 'mm';
  if (/\bcm\b/i.test(str)) return 'cm';
  if(/["”]|\b(?:in|inch|inches)\b/i.test(str)) return 'inch';
  return '';
}

function normalizeMeas(raw) {
  const s = cleanName(raw);
  if (!s) return 'Standard';

  // 1. Explicit L-48CM X W-38CM (+ G-5CM) format
  const ms = s.match(
    /L\s*-?\s*([\d.]+)\s*(CM|MM|IN|INCH|["”])?\s*[X×]\s*W\s*-?\s*([\d.]+)\s*(CM|MM|IN|INCH|["”])?(?:\s*\+?\s*G\s*-?\s*([\d.+]+)\s*(CM|MM|IN|INCH|["”])?)?/i
  );
  if (ms) {
    const u1 = detectUnit(
      (ms[2] || '') + ' ' + (ms[4] || '') + ' ' + (ms[6] || '') + ' ' + s
    );
    const core1 = ms[1] + ' X ' + ms[3] + (ms[5] ? ' + G-' + ms[5] : '');
    return '(' + core1 + ')' + (u1 ? ' ' + u1 : '');
  }

  // 2. General dimension format inside any text/header
  const mDim = s.match(
    /(\d+(?:\.\d+)?)\s*(CM|MM|IN|INCH|["”])?\s*[X×]\s*(\d+(?:\.\d+)?)\s*(CM|MM|IN|INCH|["”])?(?:\s*[X×]\s*(\d+(?:\.\d+)?)\s*(CM|MM|IN|INCH|["”])?)?(?:[\s\S]*?G\s*-?\s*([\d.+]+)\s*(CM|MM|IN|INCH|["”])?)?/i
  );
  if (mDim) {
    const unitTokens = [mDim[2], mDim[4], mDim[6], mDim[8]]
      .filter(Boolean)
      .join(' ');
    const u2 = detectUnit(unitTokens || s);
    let core2 = mDim[1] + ' X ' + mDim[3];
    if (mDim[5]) core2 += ' + G-' + mDim[5];
    else if (mDim[7]) core2 += ' + G-' + mDim[7];
    return '(' + core2 + ')' + (u2 ? ' ' + u2 : '');
  }

  return s;
}

function formatDesc(prefix, meas) {
  const m = cleanName(meas);
  if (!m) return prefix;
  if (/^\(/.test(m)) return prefix + ' ' + m;
  return prefix + ' (' + m + ')';
}

function makeCode(label) {
  const words = label.trim().split(/\s+/);
  if (words.length >= 2) return (words[0][0] + words[1][0]).toUpperCase();
  return label.slice(0, 2).toUpperCase() || 'SH';
}

function extractSheetMeta(a) {
  const meta = { dept: '', buyer: '', price: null, sampleNo: '', meas: '' };
  if (!a) return meta;
  for (let i = 0; i < a.length; i++) {
    const row = a[i] || [];
    for (let j = 0; j < row.length; j++) {
      const s = txt(row[j]);
      if (!s.trim()) continue;

      const mDept = s.match(/DEPT\s*[-:]\s*([^\n\r]+)/i);
      if (mDept && !meta.dept) meta.dept = mDept[1].trim();
      else if (
        /^dept$/i.test(s.trim()) &&
        !meta.dept &&
        row[j + 1] != null &&
        i < 5
      )
        meta.dept = txt(row[j + 1]).trim();

      const mBuyer = s.match(/BUYER\s*[-:]\s*([^\n\r]+)/i);
      if (mBuyer && !meta.buyer) meta.buyer = mBuyer[1].trim();

      if (meta.price == null) {
        const pr = priceOf(s);
        if (pr != null) meta.price = pr;
      }

      if (!meta.sampleNo) {
        const mSn = s.match(
          /(?:sample\s*no|sampleno|item\s*code|ref\s*no)\s*[-:]\s*([A-Z0-9_-]+)/i
        );
        if (mSn) meta.sampleNo = mSn[1].trim();
        else {
          const mPoly = s.match(/\b(POLY\d{4,})\b/i);
          if (mPoly) meta.sampleNo = mPoly[1].toUpperCase();
        }
      }

      if (/measurement/i.test(s) && !meta.meas) {
        const below = cleanName((a[i + 1] || [])[j]);
        const right = cleanName(row[j + 1]);
        if (below && !/^(buyer|dept|style|ial|po|color|total)/i.test(below))
          meta.meas = below;
        else if (right && !/^(buyer|dept|style|ial|po|color|total)/i.test(right))
          meta.meas = right;
      }
    }
  }
  return meta;
}

function findLocalContext(a, rowIdx, fallbackMeta) {
  let meas = '';
  let price = null;
  let sampleNo = '';
  for (let r = rowIdx; r >= Math.max(0, rowIdx - 12); r--) {
    const row = a[r] || [];
    for (let c = 0; c < row.length; c++) {
      const s = txt(row[c]);
      if (!s.trim()) continue;
      if (price == null) {
        const pr = priceOf(s);
        if (pr != null) price = pr;
      }
      if (!sampleNo) {
        const mPoly = s.match(/\b(POLY\d{4,})\b/i);
        if (mPoly) sampleNo = mPoly[1].toUpperCase();
      }
      if (/measurement/i.test(s) && !meas) {
        const below = cleanName((a[r + 1] || [])[c]);
        const right = cleanName(row[c + 1]);
        if (
          below &&
          r + 1 <= rowIdx &&
          !/^(buyer|dept|style|ial|po|color|total)/i.test(below)
        )
          meas = below;
        else if (right && !/^(buyer|dept|style|ial|po|color|total)/i.test(right))
          meas = right;
      }
    }
  }
  return {
    meas: normalizeMeas(meas || fallbackMeta.meas),
    price: price != null ? price : fallbackMeta.price,
    sampleNo: sampleNo || fallbackMeta.sampleNo,
  };
}

function extractTpoMap(a) {
  const map = {};
  if (!a) return map;
  for (let i = 0; i < a.length; i++) {
    const row = a[i] || [];
    for (let j = 0; j < row.length - 1; j++) {
      const h1 = txt(row[j]).trim().toLowerCase();
      const h2 = txt(row[j + 1]).trim().toLowerCase();
      if (
        (h1 === 'ial' || h1 === 'ial no' || h1 === 'ial no.') &&
        (h2 === 'tpo' || h2 === 'tpo no' || h2 === 'tpo no.')
      ) {
        for (let r = i + 1; r < a.length; r++) {
          const ial = txt((a[r] || [])[j]).trim();
          const tpo = txt((a[r] || [])[j + 1]).trim();
          if (!ial && !tpo) break;
          if (ial && tpo) map[ial] = tpo;
        }
      }
    }
  }
  return map;
}

function tryParseSizeMatrix(sheetName, a, globalTpo) {
  const meta = extractSheetMeta(a);
  const tpoMap = { ...globalTpo, ...extractTpoMap(a) };
  const blocks = [];

  for (let i = 0; i < a.length; i++) {
    const row = a[i] || [];
    let cStyle = -1;
    let cIal = -1;
    let cTpo = -1;
    let cDept = -1;
    let cMeas = -1;
    let cPr = -1;

    for (let c = 0; c < row.length; c++) {
      const h = txt(row[c]).replace(/\s+/g, ' ').trim().toLowerCase();
      if (h === 'style' || h === 'style no' || h === 'style no.') cStyle = c;
      else if (h === 'ial' || h === 'ial no' || h === 'ial no.') cIal = c;
      else if (h === 'tpo' || h === 'tpo no' || h === 'tpo no.') cTpo = c;
      else if (h === 'dept' || h === 'department') cDept = c;
      else if (h === 'measurement' || h === 'poly measurement') cMeas = c;
      else if (h === 'price') cPr = c;
    }
    if (cStyle < 0 || cIal < 0) continue;

    const sizes = [];
    const startCol = Math.max(cStyle, cIal) + 1;
    for (let j = startCol; j < row.length; j++) {
      const sh = txt(row[j]).replace(/\s+/g, ' ').trim();
      if (!sh) continue;
      if (
        /^(po|po no\.?|order|buyer|dept|total|qty|ration|ratio|remarks|measurement|poly measurement|color|pantone|price|tpo)/i.test(
          sh
        )
      )
        break;
      sizes.push({ c: j, n: sh.toUpperCase() });
    }
    if (!sizes.length) continue;

    const localCtx = findLocalContext(a, i, meta);
    const tot = {};
    const tr = {};
    let ial = '';
    let style = null;
    let rowTpo = '';
    let rowDept = '';
    let rowMeas = '';
    let rowPrice = null;

    sizes.forEach((s) => {
      tot[s.n] = 0;
    });

    for (let r = i + 1; r < a.length; r++) {
      const w = a[r] || [];
      const cellStyle = txt(w[cStyle]).trim().toLowerCase();
      const cellIal = txt(w[cIal]).trim();
      if (cellStyle === 'style' || cellIal.toLowerCase() === 'ial') break;

      if (cellIal.toLowerCase() === 'total' || cellStyle === 'total') {
        sizes.forEach((s) => {
          const v = num(w[s.c]);
          if (v != null) tr[s.n] = v;
        });
        break;
      }

      const hasAnySize = sizes.some((s) => num(w[s.c]) != null);
      if (!cellStyle && !cellIal && !hasAnySize) {
        if (style != null) break;
        else continue;
      }

      if (style == null && w[cStyle] != null && txt(w[cStyle]).trim() !== '')
        style = w[cStyle];
      if (!ial && cellIal) ial = txt(w[cIal]);
      if (cTpo >= 0 && !rowTpo && txt(w[cTpo]).trim())
        rowTpo = txt(w[cTpo]).trim();
      if (cDept >= 0 && !rowDept && txt(w[cDept]).trim())
        rowDept = txt(w[cDept]).trim();
      if (cMeas >= 0 && !rowMeas && txt(w[cMeas]).trim())
        rowMeas = normalizeMeas(w[cMeas]);
      if (cPr >= 0 && rowPrice == null) rowPrice = priceOf(w[cPr]);

      sizes.forEach((s) => {
        tot[s.n] += num(w[s.c]) || 0;
      });
    }

    if (ial.trim() || style != null) {
      const finalMeas = rowMeas || localCtx.meas;
      const resolvedTpo = rowTpo || tpoMap[ial.trim()] || '';
      blocks.push({
        style,
        ial,
        tpo: resolvedTpo,
        dept: rowDept || meta.dept,
        meas: finalMeas,
        price: rowPrice != null ? rowPrice : localCtx.price,
        sampleNo: localCtx.sampleNo,
        sizes: sizes.map((s) => s.n),
        tot,
        tr,
      });
    }
  }

  if (!blocks.length) return null;

  const label =
    cleanName(sheetName).replace(/\s*booking$/i, '').trim() ||
    cleanName(sheetName);
  return {
    mode: 'matrix',
    sheetName,
    label,
    code: makeCode(label),
    fileBase: 'G-' + slugify(label),
    dept: meta.dept,
    blocks,
  };
}

function tryParseTabular(sheetName, a, globalTpo, fallbackExtraPct) {
  const meta = extractSheetMeta(a);
  const tpoMap = { ...globalTpo, ...extractTpoMap(a) };

  let hi = -1;
  let bestScore = 0;
  for (let i = 0; i < Math.min(a.length, 25); i++) {
    const row = a[i] || [];
    let score = 0;
    for (let c = 0; c < row.length; c++) {
      const h = txt(row[c]).replace(/\s+/g, ' ').trim().toLowerCase();
      if (/^(ial|ial no\.?)$/.test(h)) score += 4;
      if (/^(buyer|dept|style|po|color|tpo|price|measurement)$/.test(h))
        score += 2;
      if (/(qty|qtys|ration|ratio|blister|poly|pcs|pieces)/.test(h)) score += 2;
    }
    if (score > bestScore && score >= 4) {
      bestScore = score;
      hi = i;
    }
  }
  if (hi < 0) return null;

  const rawH = a[hi];
  const h = rawH.map((x) =>
    txt(x).replace(/\s+/g, ' ').trim().toLowerCase()
  );

  const findCol = (re) => {
    for (let c = 0; c < h.length; c++) if (re.test(h[c])) return c;
    return -1;
  };

  const cIal = findCol(/^ial(\s*no\.?)?$/);
  if (cIal < 0) return null;

  const cDept = findCol(/^dept(artment)?$/);
  const cStyle = findCol(/^style(\s*no\.?)?$/);
  const cPr = findCol(/^price$/);
  const cM = findCol(/^measurement$/);
  const cTpo = findCol(/^tpo(\s*no\.?)?$/);

  let cFinalQty = -1;
  let cBaseQty = -1;
  let cDivisor = -1;
  let qtyHeaderText = '';
  const dimRe =
    /\d+(?:\.\d+)?\s*(?:cm|mm|in|inch|["”])?\s*[x×]\s*\d+(?:\.\d+)?/i;

  for (let c = 0; c < h.length; c++) {
    if (
      c === cIal ||
      c === cDept ||
      c === cStyle ||
      c === cPr ||
      c === cM ||
      c === cTpo
    )
      continue;
    if (
      /(qtys|poly\s*qty|blister\s*poly|ratio\s*poly|total\s*qty|order\s*qty|req.*qty)/i.test(
        h[c]
      ) ||
      dimRe.test(h[c])
    ) {
      cFinalQty = c;
      qtyHeaderText = txt(rawH[c]);
    } else if (/^(ration|ratio|gmt\s*qty|garment\s*qty|qty)$/i.test(h[c])) {
      cBaseQty = c;
    } else if (
      /(qty\s*in\s*a\s*poly|pcs\s*per\s*poly|per\s*poly|pack\s*qty)/i.test(h[c])
    ) {
      cDivisor = c;
    }
  }
  if (cFinalQty < 0 && cBaseQty >= 0) cFinalQty = cBaseQty;

  let headerMeas = '';
  if (qtyHeaderText && dimRe.test(qtyHeaderText)) {
    headerMeas = normalizeMeas(qtyHeaderText);
  }

  const label =
    cleanName(sheetName).replace(/\s*booking$/i, '').trim() ||
    cleanName(sheetName);
  const g = {};
  const order = [];

  for (let r = hi + 1; r < a.length; r++) {
    const w = a[r] || [];
    const firstCell = txt(w[0]).trim().toLowerCase();
    if (firstCell === 'total' || firstCell === 'grand total') break;
    const ial = txt(w[cIal]);
    if (!ial.trim()) continue;
    if (
      ial.trim().toLowerCase() === 'total' ||
      ial.trim().toLowerCase() === 'ial'
    )
      continue;

    const rowPrice = cPr >= 0 ? priceOf(w[cPr]) : null;
    const rowTpo =
      (cTpo >= 0 ? txt(w[cTpo]).trim() : '') || tpoMap[ial.trim()] || '';
    const rowDept = (cDept >= 0 ? txt(w[cDept]).trim() : '') || meta.dept;
    const rowStyle = cStyle >= 0 && w[cStyle] != null ? w[cStyle] : '';

    const mText = cM >= 0 ? txt(w[cM]).trim() : '';
    const meas = normalizeMeas(mText || headerMeas || meta.meas);
    const desc = formatDesc('PE ' + label.toUpperCase(), meas);

    let q = cFinalQty >= 0 ? num(w[cFinalQty]) : null;
    if (q == null) {
      const base = cBaseQty >= 0 ? num(w[cBaseQty]) || 0 : 0;
      const div = cDivisor >= 0 ? num(w[cDivisor]) || 1 : 1;
      if (cDivisor >= 0 && div > 0) q = base / div;
      else q = base * (1 + fallbackExtraPct / 100);
    }

    const key = ial.trim() + '|' + meas;
    if (!g[key]) {
      g[key] = {
        ial,
        tpo: rowTpo,
        dept: rowDept,
        style: rowStyle,
        meas,
        desc,
        price: rowPrice != null ? rowPrice : meta.price,
        sampleNo: meta.sampleNo,
        q: 0,
      };
      order.push(key);
    }
    if (!g[key].tpo && rowTpo) g[key].tpo = rowTpo;
    if (g[key].price == null && rowPrice != null) g[key].price = rowPrice;
    g[key].q += q;
  }

  if (!order.length) return null;

  return {
    mode: 'tabular',
    sheetName,
    label,
    code: makeCode(label),
    fileBase: 'G-' + slugify(label),
    dept: meta.dept,
    items: order.map((k) => g[k]),
  };
}

function buildMasterFromSheets(sheets, globalTpo) {
  const items = {};
  const ials = {};

  sheets.forEach((S) => {
    if (S.mode === 'matrix') {
      S.blocks.forEach((b) => {
        const itemKey = S.key + '|' + b.meas;
        if (!items[itemKey]) {
          items[itemKey] = {
            sheetKey: S.key,
            sheetName: S.sheetName,
            label: S.label,
            code: S.code,
            meas: b.meas,
            sn: b.sampleNo || '',
            price: b.price != null ? b.price : 0,
          };
        } else {
          if (!items[itemKey].sn && b.sampleNo) items[itemKey].sn = b.sampleNo;
          if (!items[itemKey].price && b.price != null)
            items[itemKey].price = b.price;
        }

        const ial = b.ial.trim();
        if (!ial) return;
        if (!ials[ial])
          ials[ial] = { tpo: b.tpo || globalTpo[ial] || '', sheets: [] };
        if (!ials[ial].tpo && b.tpo) ials[ial].tpo = b.tpo;
        if (ials[ial].sheets.indexOf(S.label) < 0)
          ials[ial].sheets.push(S.label);
      });
    } else {
      S.items.forEach((i) => {
        const itemKey = S.key + '|' + i.meas;
        if (!items[itemKey]) {
          items[itemKey] = {
            sheetKey: S.key,
            sheetName: S.sheetName,
            label: S.label,
            code: S.code,
            meas: i.meas,
            sn: i.sampleNo || '',
            price: i.price != null ? i.price : 0,
          };
        } else {
          if (!items[itemKey].sn && i.sampleNo) items[itemKey].sn = i.sampleNo;
          if (!items[itemKey].price && i.price != null)
            items[itemKey].price = i.price;
        }

        const ial = i.ial.trim();
        if (!ial) return;
        if (!ials[ial])
          ials[ial] = { tpo: i.tpo || globalTpo[ial] || '', sheets: [] };
        if (!ials[ial].tpo && i.tpo) ials[ial].tpo = i.tpo;
        if (ials[ial].sheets.indexOf(S.label) < 0)
          ials[ial].sheets.push(S.label);
      });
    }
  });

  return { items, ials };
}

function generateRowsForSheet(S, masterState, params) {
  const { roundingMode, baseUnit, extraPct, skipZero } = params;
  const ex = parseFloat(extraPct) || 0;
  const rnd = (x) => {
    const clean = Math.round(x * 1e6) / 1e6;
    return roundingMode === 'up' ? Math.ceil(clean) : Math.round(clean);
  };

  const mkRow = (sn, pr, o) => {
    const r = new Array(23).fill('');
    r[9] = sn;
    r[10] = o.style == null ? '' : o.style;
    r[13] = o.tpo || '';
    r[14] = o.ial;
    r[15] = o.size || '';
    r[16] = o.dept || '';
    r[18] = o.desc || '';
    r[19] = o.qty;
    r[20] = baseUnit || 'PC';
    r[21] = pr;
    r[22] = '/DZ';
    return {
      id: 'row_' + Math.random().toString(36).slice(2, 10),
      cells: r,
      editedCols: {},
    };
  };

  const out = [];
  if (S.mode === 'matrix') {
    S.blocks.forEach((b) => {
      const itemKey = S.key + '|' + b.meas;
      const itemCfg = masterState.items[itemKey] || {
        sn: '',
        price: 0,
        meas: b.meas,
      };
      const sn = (itemCfg.sn || '').trim();
      const pr = parseFloat(itemCfg.price) || 0;
      const activeMeas = (itemCfg.meas || b.meas).trim();
      const ialKey = b.ial.trim();
      const liveTpo =
        masterState.ials[ialKey] && masterState.ials[ialKey].tpo !== undefined
          ? masterState.ials[ialKey].tpo.trim()
          : b.tpo;
      const desc = formatDesc('PE ' + S.label, activeMeas);

      b.sizes.forEach((s) => {
        const raw = b.tot[s];
        if (skipZero && !raw) return;
        const x = b.tr[s] != null ? b.tr[s] : raw * (1 + ex / 100);
        out.push(
          mkRow(sn, pr, {
            style: b.style,
            tpo: liveTpo,
            ial: b.ial,
            size: s,
            dept: b.dept || S.dept,
            desc,
            qty: rnd(x),
          })
        );
      });
    });
  } else {
    S.items.forEach((i) => {
      const itemKey = S.key + '|' + i.meas;
      const itemCfg = masterState.items[itemKey] || {
        sn: '',
        price: 0,
        meas: i.meas,
      };
      const sn = (itemCfg.sn || '').trim();
      const pr = parseFloat(itemCfg.price) || 0;
      const activeMeas = (itemCfg.meas || i.meas).trim();
      const ialKey = i.ial.trim();
      const liveTpo =
        masterState.ials[ialKey] && masterState.ials[ialKey].tpo !== undefined
          ? masterState.ials[ialKey].tpo.trim()
          : i.tpo;
      const desc = formatDesc('PE ' + S.label.toUpperCase(), activeMeas);

      out.push(
        mkRow(sn, pr, {
          style: i.style,
          tpo: liveTpo,
          ial: i.ial,
          dept: i.dept || S.dept,
          desc,
          qty: rnd(i.q),
        })
      );
    });
  }
  return out;
}

function buildAllRows(sheets, masterState, params) {
  const map = {};
  sheets.forEach((S) => {
    map[S.key] = generateRowsForSheet(S, masterState, params);
  });
  return map;
}

/* ---------- COMPONENT ---------- */
export default function InterstorffSussanPolyTool() {
  const [roundingMode, setRoundingMode] = useState('up');
  const [baseUnit, setBaseUnit] = useState('PC');
  const [extraPct, setExtraPct] = useState('3');
  const [skipZero, setSkipZero] = useState(true);

  const [detectedSheets, setDetectedSheets] = useState([]);
  const [masterState, setMasterState] = useState({ items: {}, ials: {} });
  const [rowsByKey, setRowsByKey] = useState({});
  const [status, setStatus] = useState(null);
  const [isDragging, setIsDragging] = useState(false);

  const fileInputRef = useRef(null);

  const currentParams = useMemo(
    () => ({ roundingMode, baseUnit, extraPct, skipZero }),
    [roundingMode, baseUnit, extraPct, skipZero]
  );

  /* ---------- FILE UPLOAD & PARSING ---------- */
  const handleFile = (file) => {
    if (!file) return;
    setStatus({ type: 'loading', text: `Reading ${file.name}...`, chips: [] });

    const reader = new FileReader();
    reader.onerror = () => {
      setStatus({
        type: 'error',
        text: 'Browser could not read the file. Make sure it is not open/locked in Excel.',
        chips: [],
      });
    };
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(new Uint8Array(e.target.result), {
          type: 'array',
        });

        const rawSheets = [];
        const globalTpo = {};
        wb.SheetNames.forEach((name) => {
          const arr = XLSX.utils.sheet_to_json(wb.Sheets[name], {
            header: 1,
            raw: true,
            defval: null,
          });
          rawSheets.push({ name, arr });
          Object.assign(globalTpo, extractTpoMap(arr));
        });

        const parsedList = [];
        const fallbackEx = parseFloat(extraPct) || 0;
        rawSheets.forEach((item, idx) => {
          const parsed =
            tryParseSizeMatrix(item.name, item.arr, globalTpo) ||
            tryParseTabular(item.name, item.arr, globalTpo, fallbackEx);
          if (parsed) {
            parsed.key = 'sheet_' + idx;
            parsedList.push(parsed);
          }
        });

        if (!parsedList.length) {
          throw new Error(
            'No valid booking tables (IAL / Qty columns) detected in any sheet.'
          );
        }

        const nextMaster = buildMasterFromSheets(parsedList, globalTpo);
        const nextRows = buildAllRows(parsedList, nextMaster, currentParams);

        setDetectedSheets(parsedList);
        setMasterState(nextMaster);
        setRowsByKey(nextRows);
        setStatus({
          type: 'ok',
          text: file.name,
          chips: parsedList.map((s) => s.label),
        });
      } catch (err) {
        setDetectedSheets([]);
        setMasterState({ items: {}, ials: {} });
        setRowsByKey({});
        setStatus({
          type: 'error',
          text: err.message || 'Failed to parse workbook.',
          chips: [],
        });
      }
    };
    reader.readAsArrayBuffer(file);
  };

  /* ---------- PARAMETER CHANGE HANDLERS ---------- */
  const handleParamChange = (patch) => {
    const nextParams = { ...currentParams, ...patch };
    if ('roundingMode' in patch) setRoundingMode(patch.roundingMode);
    if ('baseUnit' in patch) setBaseUnit(patch.baseUnit);
    if ('extraPct' in patch) setExtraPct(patch.extraPct);
    if ('skipZero' in patch) setSkipZero(patch.skipZero);

    if (detectedSheets.length) {
      setRowsByKey(buildAllRows(detectedSheets, masterState, nextParams));
    }
  };

  /* ---------- STEP 3A & 3B LIVE MASTER OVERRIDES ---------- */
  const updateMasterItem = (itemKey, field, val) => {
    const nextMaster = {
      ...masterState,
      items: {
        ...masterState.items,
        [itemKey]: {
          ...masterState.items[itemKey],
          [field]: val,
        },
      },
    };
    setMasterState(nextMaster);
    setRowsByKey(buildAllRows(detectedSheets, nextMaster, currentParams));
  };

  const updateMasterIal = (ialKey, val) => {
    const nextMaster = {
      ...masterState,
      ials: {
        ...masterState.ials,
        [ialKey]: {
          ...masterState.ials[ialKey],
          tpo: val,
        },
      },
    };
    setMasterState(nextMaster);
    setRowsByKey(buildAllRows(detectedSheets, nextMaster, currentParams));
  };

  /* ---------- STEP 4 INLINE TABLE MUTATIONS ---------- */
  const updateCell = (sheetKey, rowId, colIdx, rawVal) => {
    setRowsByKey((prev) => ({
      ...prev,
      [sheetKey]: (prev[sheetKey] || []).map((row) => {
        if (row.id !== rowId) return row;
        const nextCells = row.cells.slice();
        nextCells[colIdx] =
          colIdx === 19 || colIdx === 21 ? parseFloat(rawVal) || 0 : rawVal;
        return {
          ...row,
          cells: nextCells,
          editedCols: { ...row.editedCols, [colIdx]: true },
        };
      }),
    }));
  };

  const addTableRow = (S) => {
    setRowsByKey((prev) => {
      const existing = prev[S.key] || [];
      const last = existing[existing.length - 1];
      let nextCells;
      if (last) {
        nextCells = last.cells.slice();
        nextCells[19] = 0;
      } else {
        nextCells = new Array(23).fill('');
        nextCells[16] = S.dept || '';
        nextCells[18] = 'PE ' + S.label;
        nextCells[19] = 0;
        nextCells[20] = baseUnit || 'PC';
        nextCells[21] = 0;
        nextCells[22] = '/DZ';
      }
      return {
        ...prev,
        [S.key]: [
          ...existing,
          {
            id: 'row_' + Math.random().toString(36).slice(2, 10),
            cells: nextCells,
            editedCols: {},
          },
        ],
      };
    });
  };

  const deleteTableRow = (sheetKey, rowId) => {
    setRowsByKey((prev) => ({
      ...prev,
      [sheetKey]: (prev[sheetKey] || []).filter((r) => r.id !== rowId),
    }));
  };

  const resetTableRows = (S) => {
    setRowsByKey((prev) => ({
      ...prev,
      [S.key]: generateRowsForSheet(S, masterState, currentParams),
    }));
  };

  /* ---------- XLSX EXPORT (ROW 2 BLANK + RED FILL) ---------- */
  const exportSheetXlsx = (S) => {
    const outRowObjs = rowsByKey[S.key] || [];
    if (!outRowObjs.length) return;
    const outRows = outRowObjs.map((r) => r.cells);

    const wb = XLSX.utils.book_new();
    const blankRedRow = new Array(H1.length).fill('');
    const aoa = [H1, blankRedRow, ...outRows];
    const s1 = XLSX.utils.aoa_to_sheet(aoa);

    for (let c = 0; c < H1.length; c++) {
      const addr = XLSX.utils.encode_cell({ r: 1, c });
      s1[addr] = {
        t: 's',
        v: '',
        s: { fill: { patternType: 'solid', fgColor: { rgb: 'FF0000' } } },
      };
    }

    s1['!cols'] = SHEET1_COL_WIDTHS.map((wch) => ({ wch }));
    XLSX.utils.book_append_sheet(wb, s1, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([H2]), 'Sheet2');

    const sns = [];
    outRows.forEach((r) => {
      if (r[9] && sns.indexOf(r[9]) < 0) sns.push(r[9]);
    });
    const suffix = sns.length === 1 ? '-' + sns[0] : '';
    XLSX.writeFile(wb, `${S.fileBase}${suffix}.xlsx`);
  };

  /* ---------- KPI SUMMARY METRICS ---------- */
  const kpis = useMemo(() => {
    let grandRows = 0;
    let grandPcs = 0;
    let mappedTpoCount = 0;
    const totalUniqueIals = Object.keys(masterState.ials).length;

    Object.keys(masterState.ials).forEach((ial) => {
      if ((masterState.ials[ial].tpo || '').trim()) mappedTpoCount++;
    });

    detectedSheets.forEach((S) => {
      const rows = rowsByKey[S.key] || [];
      grandRows += rows.length;
      rows.forEach((r) => {
        grandPcs += Number(r.cells[19]) || 0;
      });
    });

    return {
      itemGroups: Object.keys(masterState.items).length,
      sheetCount: detectedSheets.length,
      grandRows,
      grandPcs,
      mappedTpoCount,
      totalUniqueIals,
    };
  }, [detectedSheets, masterState, rowsByKey]);

  const itemKeys = Object.keys(masterState.items);
  const ialKeys = Object.keys(masterState.ials);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased pb-16">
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
                Back to Interstorff Workspace
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center text-indigo-200">
                  <FileSpreadsheet className="w-5 h-5" />
                </div>
                <div>
                  <h1 className="text-xl sm:text-2xl font-bold tracking-tight">
                    G-Poly Automation Studio
                  </h1>
                  <p className="text-xs sm:text-sm text-slate-300">
                    Dynamic Booking Engine &bull; 100% Editable Tables &bull; Measurement-Aware Item Grouping &amp; Row 2 Red Format
                  </p>
                </div>
              </div>
            </div>

            <div className="inline-flex items-center gap-2 px-3.5 py-1.5 rounded-full text-xs font-medium bg-emerald-500/15 text-emerald-300 border border-emerald-400/30">
              <ShieldCheck className="w-4 h-4" />
              100% Local Browser Processing
            </div>
          </div>
        </div>

        {/* STEP 1 & STEP 2 WORKSPACE GRID */}
        <div className="grid grid-cols-1 lg:grid-cols-[1.2fr_1fr] gap-6">
          {/* STEP 1: IMPORT BUYER BOOKING */}
          <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs flex flex-col justify-between">
            <div>
              <div className="flex items-center gap-2.5 mb-4">
                <span className="inline-flex items-center justify-center w-6 h-6 rounded-lg bg-indigo-50 text-indigo-600 text-xs font-bold">
                  1
                </span>
                <h2 className="text-xs font-semibold uppercase tracking-wider text-slate-500">
                  Import Buyer Booking
                </h2>
              </div>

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
                className={`rounded-xl border-2 border-dashed p-7 text-center transition cursor-pointer flex flex-col items-center justify-center min-h-[164px] ${
                  isDragging
                    ? 'border-indigo-500 bg-indigo-50/70'
                    : 'border-slate-300 bg-slate-50/80 hover:border-indigo-400 hover:bg-indigo-50/40'
                }`}
              >
                <input
                  ref={fileInputRef}
                  type="file"
                  accept=".xlsx,.xls"
                  className="hidden"
                  onChange={(e) => {
                    if (e.target.files?.[0]) handleFile(e.target.files[0]);
                    e.target.value = '';
                  }}
                />
                <div className="w-11 h-11 rounded-xl bg-white border border-slate-200 text-indigo-600 flex items-center justify-center mb-3 shadow-2xs">
                  <Upload className="w-5 h-5" />
                </div>
                <div className="text-sm font-semibold text-slate-900">
                  Drop any buyer booking spreadsheet here
                </div>
                <div className="text-xs text-slate-500 mt-1">
                  or <span className="text-indigo-600 font-semibold">click here to browse files</span> (.xlsx, .xls)
                </div>
              </div>
            </div>

            {status && (
              <div
                className={`mt-4 px-3.5 py-2.5 rounded-xl text-xs font-medium flex flex-wrap items-center justify-between gap-2 border ${
                  status.type === 'error'
                    ? 'bg-rose-50 border-rose-200 text-rose-700'
                    : 'bg-emerald-50 border-emerald-200 text-emerald-800'
                }`}
              >
                <div className="flex items-center gap-2 min-w-0">
                  {status.type === 'error' ? (
                    <AlertCircle className="w-4 h-4 shrink-0 text-rose-600" />
                  ) : (
                    <CheckCircle2 className="w-4 h-4 shrink-0 text-emerald-600" />
                  )}
                  <span className="truncate">{status.text}</span>
                </div>
                {status.chips.length > 0 && (
                  <div className="flex flex-wrap gap-1.5">
                    {status.chips.map((chip, i) => (
                      <span
                        key={i}
                        className="px-2 py-0.5 rounded-md text-[11px] font-semibold uppercase bg-white border border-emerald-200 text-emerald-700"
                      >
                        {chip}
                      </span>
                    ))}
                  </div>
                )}
              </div>
            )}
          </section>

          {/* STEP 2: OUTPUT PARAMETERS */}
          <section className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
            <div className="flex items-center gap-2.5">
              <span className="inline-flex items-center justify-center w-6 h-6 rounded-lg bg-indigo-50 text-indigo-600 text-xs font-bold">
                2
              </span>
              <h2 className="text-xs font-semibold uppercase tracking-wider text-slate-500">
                Output Parameters
              </h2>
            </div>

            <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
              <label className="block">
                <span className="block text-xs font-medium text-slate-600 mb-1.5">
                  Quantity Rounding
                </span>
                <select
                  value={roundingMode}
                  onChange={(e) =>
                    handleParamChange({ roundingMode: e.target.value })
                  }
                  className="w-full h-9 rounded-xl bg-slate-50 border border-slate-200 px-3 text-xs font-medium text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                >
                  <option value="up">Round Up (Ceil)</option>
                  <option value="near">Nearest Integer</option>
                </select>
              </label>

              <label className="block">
                <span className="block text-xs font-medium text-slate-600 mb-1.5">
                  Base Unit
                </span>
                <input
                  type="text"
                  value={baseUnit}
                  onChange={(e) =>
                    handleParamChange({ baseUnit: e.target.value })
                  }
                  className="w-full h-9 rounded-xl bg-slate-50 border border-slate-200 px-3 text-xs font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                />
              </label>

              <label className="block">
                <span className="block text-xs font-medium text-slate-600 mb-1.5">
                  Fallback Extra %
                </span>
                <input
                  type="number"
                  step="0.5"
                  value={extraPct}
                  onChange={(e) =>
                    handleParamChange({ extraPct: e.target.value })
                  }
                  className="w-full h-9 rounded-xl bg-slate-50 border border-slate-200 px-3 text-xs font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                />
              </label>
            </div>

            <div className="pt-3 border-t border-slate-100 flex items-center justify-between gap-4">
              <div>
                <div className="text-sm font-medium text-slate-900">
                  Skip zero-quantity sizes
                </div>
                <div className="text-xs text-slate-500">
                  Omit size rows with 0 pcs in size-matrix sheets
                </div>
              </div>
              <label className="relative inline-flex items-center cursor-pointer shrink-0">
                <input
                  type="checkbox"
                  checked={skipZero}
                  onChange={(e) =>
                    handleParamChange({ skipZero: e.target.checked })
                  }
                  className="sr-only peer"
                />
                <div className="w-10 h-6 bg-slate-300 peer-focus:outline-none peer-focus:ring-2 peer-focus:ring-indigo-500/30 rounded-full peer peer-checked:after:translate-x-4 after:content-[''] after:absolute after:top-1 after:left-1 after:bg-white after:rounded-full after:h-4 after:w-4 after:transition-all peer-checked:bg-indigo-600" />
              </label>
            </div>

            <div className="rounded-xl bg-slate-50 border border-slate-200/80 px-3.5 py-2.5 flex flex-wrap items-center gap-x-4 gap-y-1.5 text-xs text-slate-600">
              <span className="inline-flex items-center gap-1.5">
                <span className="w-2.5 h-2.5 rounded-xs bg-red-600 inline-block" />
                Sheet1 Row 2: Blank + Red Fill
              </span>
              <span>
                <strong className="text-slate-800">Col N:</strong> Auto TPO
              </span>
              <span>
                <strong className="text-slate-800">Col O:</strong> IAL No.
              </span>
            </div>
          </section>
        </div>

        {/* KPI SUMMARY BAR */}
        {detectedSheets.length > 0 && (
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-4">
            <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
              <div className="text-xs font-medium text-slate-500">
                Item + Measurement Groups
              </div>
              <div className="text-xl font-mono font-bold text-slate-900 mt-1">
                {kpis.itemGroups}
              </div>
              <div className="text-[11px] text-slate-400 mt-0.5">
                Across {kpis.sheetCount} sheet(s)
              </div>
            </div>

            <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
              <div className="text-xs font-medium text-slate-500">
                Total Line Items
              </div>
              <div className="text-xl font-mono font-bold text-slate-900 mt-1">
                {kpis.grandRows.toLocaleString()}
              </div>
              <div className="text-[11px] text-slate-400 mt-0.5">
                All cells editable inline
              </div>
            </div>

            <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
              <div className="text-xs font-medium text-slate-500">
                Total Poly Quantity
              </div>
              <div className="text-xl font-mono font-bold text-indigo-600 mt-1">
                {kpis.grandPcs.toLocaleString()}
              </div>
              <div className="text-[11px] text-slate-400 mt-0.5">
                Live sum across all tables
              </div>
            </div>

            <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
              <div className="text-xs font-medium text-slate-500">
                Unique IAL &rarr; TPO
              </div>
              <div className="text-xl font-mono font-bold text-emerald-600 mt-1">
                {kpis.mappedTpoCount} / {kpis.totalUniqueIals}
              </div>
              <div className="text-[11px] text-slate-400 mt-0.5">
                Auto-detected to Col N
              </div>
            </div>
          </div>
        )}

        {/* STEP 3: MASTER TOP BLOCK (3A UNIQUE ITEMS & 3B UNIQUE IAL/TPO) */}
        {detectedSheets.length > 0 && (
          <div className="grid grid-cols-1 lg:grid-cols-[1.45fr_1fr] gap-6 items-start">
            {/* 3A: UNIQUE ITEMS & MEASUREMENTS */}
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
              <div className="px-5 py-3.5 bg-slate-50/90 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <span className="inline-flex items-center justify-center px-2 h-5 rounded-md bg-indigo-50 text-indigo-600 text-[11px] font-bold">
                    3A
                  </span>
                  <h3 className="text-xs font-bold uppercase tracking-wider text-slate-800">
                    Unique Items &amp; Measurements
                  </h3>
                  <span className="px-2 py-0.5 rounded-full text-[11px] font-mono font-semibold bg-indigo-50 text-indigo-600 border border-indigo-200">
                    {itemKeys.length}
                  </span>
                </div>
                <span className="text-xs text-slate-500">
                  Distinct Sample No &amp; Price per Measurement
                </span>
              </div>

              <div className="overflow-x-auto max-h-80">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="bg-slate-50/90 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                      <th className="py-2.5 px-4">Item / Sheet</th>
                      <th className="py-2.5 px-4">Detected Measurement</th>
                      <th className="py-2.5 px-4 w-36">Sample No</th>
                      <th className="py-2.5 px-4 w-28">Price / DZ ($)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {itemKeys.map((ik) => {
                      const it = masterState.items[ik];
                      return (
                        <tr key={ik} className="hover:bg-slate-50/60">
                          <td className="py-2.5 px-4">
                            <div className="flex items-center gap-2.5">
                              <span className="px-1.5 py-0.5 rounded-md text-[11px] font-mono font-bold bg-slate-100 border border-slate-200 text-slate-700">
                                {it.code}
                              </span>
                              <div>
                                <div className="font-semibold text-slate-900">
                                  {it.label}
                                </div>
                                <div className="text-[11px] text-slate-400">
                                  Tab: {it.sheetName}
                                </div>
                              </div>
                            </div>
                          </td>
                          <td className="py-2.5 px-4">
                            <input
                              type="text"
                              value={it.meas}
                              placeholder="Measurement"
                              onChange={(e) =>
                                updateMasterItem(ik, 'meas', e.target.value)
                              }
                              className="w-full h-8 rounded-lg bg-slate-50 border border-slate-200 px-2.5 font-mono text-xs text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                          </td>
                          <td className="py-2.5 px-4">
                            <input
                              type="text"
                              value={it.sn}
                              placeholder="Enter Sample No"
                              onChange={(e) =>
                                updateMasterItem(ik, 'sn', e.target.value)
                              }
                              className="w-full h-8 rounded-lg bg-slate-50 border border-slate-200 px-2.5 font-mono text-xs text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                          </td>
                          <td className="py-2.5 px-4">
                            <input
                              type="number"
                              step="0.01"
                              value={it.price}
                              onChange={(e) =>
                                updateMasterItem(ik, 'price', e.target.value)
                              }
                              className="w-full h-8 rounded-lg bg-slate-50 border border-slate-200 px-2.5 font-mono text-xs text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </section>

            {/* 3B: UNIQUE IAL & TPO MAPPING */}
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
              <div className="px-5 py-3.5 bg-slate-50/90 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-2">
                <div className="flex items-center gap-2">
                  <span className="inline-flex items-center justify-center px-2 h-5 rounded-md bg-indigo-50 text-indigo-600 text-[11px] font-bold">
                    3B
                  </span>
                  <h3 className="text-xs font-bold uppercase tracking-wider text-slate-800">
                    Unique IAL &amp; TPO Mapping
                  </h3>
                  <span className="px-2 py-0.5 rounded-full text-[11px] font-mono font-semibold bg-indigo-50 text-indigo-600 border border-indigo-200">
                    {ialKeys.length}
                  </span>
                </div>
                <span className="text-xs text-slate-500">
                  Auto-detected (Editable)
                </span>
              </div>

              <div className="overflow-x-auto max-h-80">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="bg-slate-50/90 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                      <th className="py-2.5 px-4">IAL No. (Col O)</th>
                      <th className="py-2.5 px-4 w-40">TPO No. (Col N)</th>
                      <th className="py-2.5 px-4">Detected In</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {ialKeys.map((ial) => {
                      const info = masterState.ials[ial];
                      return (
                        <tr key={ial} className="hover:bg-slate-50/60">
                          <td className="py-2.5 px-4 font-mono font-semibold text-slate-900">
                            {ial}
                          </td>
                          <td className="py-2.5 px-4">
                            <input
                              type="text"
                              value={info.tpo}
                              placeholder="Enter TPO No"
                              onChange={(e) =>
                                updateMasterIal(ial, e.target.value)
                              }
                              className="w-full h-8 rounded-lg bg-slate-50 border border-slate-200 px-2.5 font-mono text-xs text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                          </td>
                          <td className="py-2.5 px-4">
                            <div className="flex flex-wrap gap-1">
                              {info.sheets.map((sh) => (
                                <span
                                  key={sh}
                                  className="px-2 py-0.5 rounded-md text-[10px] font-semibold bg-slate-100 border border-slate-200 text-slate-600"
                                >
                                  {sh}
                                </span>
                              ))}
                            </div>
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                </table>
              </div>
            </section>
          </div>
        )}

        {/* STEP 4: OUTPUT CARDS */}
        {detectedSheets.length > 0 ? (
          <div className="space-y-6">
            {detectedSheets.map((S) => {
              const outRows = rowsByKey[S.key] || [];
              let totPcs = 0;
              let missingSnCount = 0;
              outRows.forEach((r) => {
                totPcs += Number(r.cells[19]) || 0;
                if (!txt(r.cells[9]).trim()) missingSnCount++;
              });

              return (
                <article
                  key={S.key}
                  className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden"
                >
                  {/* CARD HEADER */}
                  <div className="px-5 py-4 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-4 bg-slate-50/50">
                    <div className="flex items-center gap-3">
                      <div className="w-10 h-10 rounded-xl bg-indigo-50 border border-indigo-200 text-indigo-600 flex items-center justify-center font-mono font-bold text-xs">
                        {S.code}
                      </div>
                      <div>
                        <div className="flex flex-wrap items-center gap-2">
                          <h3 className="text-base font-bold text-slate-900">
                            {S.label}
                          </h3>
                          <span className="px-2 py-0.5 rounded-md font-mono text-xs bg-slate-100 border border-slate-200 text-slate-600">
                            {S.fileBase}.xlsx
                          </span>
                        </div>
                        <div className="flex flex-wrap items-center gap-2.5 mt-1 text-xs">
                          <span className="font-semibold text-emerald-700">
                            {outRows.length} rows &bull;{' '}
                            {totPcs.toLocaleString()} pcs
                          </span>
                          {missingSnCount === 0 ? (
                            <span className="px-2 py-0.5 rounded-full text-[11px] font-medium bg-slate-100 border border-slate-200 text-slate-600">
                              All Sample Nos Set
                            </span>
                          ) : (
                            <span className="px-2 py-0.5 rounded-full text-[11px] font-semibold bg-amber-50 border border-amber-200 text-amber-700">
                              {missingSnCount} row(s) missing Sample No
                            </span>
                          )}
                        </div>
                      </div>
                    </div>

                    <div className="flex flex-wrap items-center gap-2">
                      <button
                        type="button"
                        onClick={() => addTableRow(S)}
                        className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs font-semibold bg-white border border-slate-200 text-slate-700 hover:border-indigo-400 hover:text-indigo-600 transition cursor-pointer"
                      >
                        <Plus className="w-3.5 h-3.5" />
                        Add Row
                      </button>
                      <button
                        type="button"
                        onClick={() => resetTableRows(S)}
                        title="Reset this table from original Excel data"
                        className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition cursor-pointer"
                      >
                        <RotateCcw className="w-3.5 h-3.5" />
                        Reset
                      </button>
                      <button
                        type="button"
                        onClick={() => exportSheetXlsx(S)}
                        className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-2xs transition cursor-pointer"
                      >
                        <Download className="w-3.5 h-3.5" />
                        Export {S.fileBase}.xlsx
                      </button>
                    </div>
                  </div>

                  {/* EDITABLE DATA TABLE */}
                  <div className="overflow-x-auto max-h-96">
                    <table className="w-full border-collapse text-left text-xs">
                      <thead>
                        <tr className="sticky top-0 z-10 bg-slate-50/95 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                          <th className="py-2.5 px-3 w-10">#</th>
                          <th className="py-2.5 px-3 min-w-[120px]">
                            Sample No
                          </th>
                          <th className="py-2.5 px-3 min-w-[90px]">Style</th>
                          <th className="py-2.5 px-3 min-w-[70px]">Size</th>
                          <th className="py-2.5 px-3 min-w-[130px]">
                            TPO (Col N)
                          </th>
                          <th className="py-2.5 px-3 min-w-[165px]">
                            IAL (Col O)
                          </th>
                          <th className="py-2.5 px-3 min-w-[100px]">Dept</th>
                          <th className="py-2.5 px-3 min-w-[240px]">
                            Description (Measurement)
                          </th>
                          <th className="py-2.5 px-3 text-right min-w-[95px]">
                            Qty (PC)
                          </th>
                          <th className="py-2.5 px-3 text-right min-w-[90px]">
                            Price (/DZ)
                          </th>
                          <th className="py-2.5 px-2 w-10"></th>
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {outRows.map((rowObj, idx) => {
                          const r = rowObj.cells;
                          const ed = rowObj.editedCols;
                          const cellCls = (col, extra = '') =>
                            `w-full h-7 px-2 rounded-lg text-xs border transition outline-none ${extra} ${
                              ed[col]
                                ? 'bg-amber-50 border-amber-300 text-slate-900'
                                : 'bg-transparent border-transparent hover:border-slate-200 hover:bg-slate-50 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20'
                            }`;

                          return (
                            <tr
                              key={rowObj.id}
                              className="hover:bg-indigo-50/30 transition-colors"
                            >
                              <td className="py-1.5 px-3 font-mono text-slate-400">
                                {idx + 1}
                              </td>
                              <td className="p-1">
                                <input
                                  type="text"
                                  value={r[9]}
                                  placeholder="Sample No"
                                  onChange={(e) =>
                                    updateCell(
                                      S.key,
                                      rowObj.id,
                                      9,
                                      e.target.value
                                    )
                                  }
                                  className={cellCls(9, 'font-mono')}
                                />
                              </td>
                              <td className="p-1">
                                <input
                                  type="text"
                                  value={r[10]}
                                  placeholder="Style"
                                  onChange={(e) =>
                                    updateCell(
                                      S.key,
                                      rowObj.id,
                                      10,
                                      e.target.value
                                    )
                                  }
                                  className={cellCls(10, 'font-mono')}
                                />
                              </td>
                              <td className="p-1">
                                <input
                                  type="text"
                                  value={r[15]}
                                  placeholder="Size"
                                  onChange={(e) =>
                                    updateCell(
                                      S.key,
                                      rowObj.id,
                                      15,
                                      e.target.value
                                    )
                                  }
                                  className={cellCls(15, 'font-mono')}
                                />
                              </td>
                              <td className="p-1">
                                <input
                                  type="text"
                                  value={r[13]}
                                  placeholder="TPO No"
                                  onChange={(e) =>
                                    updateCell(
                                      S.key,
                                      rowObj.id,
                                      13,
                                      e.target.value
                                    )
                                  }
                                  className={cellCls(13, 'font-mono')}
                                />
                              </td>
                              <td className="p-1">
                                <input
                                  type="text"
                                  value={r[14]}
                                  placeholder="IAL No"
                                  onChange={(e) =>
                                    updateCell(
                                      S.key,
                                      rowObj.id,
                                      14,
                                      e.target.value
                                    )
                                  }
                                  className={cellCls(14, 'font-mono')}
                                />
                              </td>
                              <td className="p-1">
                                <input
                                  type="text"
                                  value={r[16]}
                                  placeholder="Dept"
                                  onChange={(e) =>
                                    updateCell(
                                      S.key,
                                      rowObj.id,
                                      16,
                                      e.target.value
                                    )
                                  }
                                  className={cellCls(16)}
                                />
                              </td>
                              <td className="p-1">
                                <input
                                  type="text"
                                  value={r[18]}
                                  placeholder="Description"
                                  onChange={(e) =>
                                    updateCell(
                                      S.key,
                                      rowObj.id,
                                      18,
                                      e.target.value
                                    )
                                  }
                                  className={cellCls(18)}
                                />
                              </td>
                              <td className="p-1">
                                <input
                                  type="number"
                                  step="1"
                                  value={r[19]}
                                  onChange={(e) =>
                                    updateCell(
                                      S.key,
                                      rowObj.id,
                                      19,
                                      e.target.value
                                    )
                                  }
                                  className={cellCls(
                                    19,
                                    'font-mono text-right'
                                  )}
                                />
                              </td>
                              <td className="p-1">
                                <input
                                  type="number"
                                  step="0.01"
                                  value={r[21]}
                                  onChange={(e) =>
                                    updateCell(
                                      S.key,
                                      rowObj.id,
                                      21,
                                      e.target.value
                                    )
                                  }
                                  className={cellCls(
                                    21,
                                    'font-mono text-right'
                                  )}
                                />
                              </td>
                              <td className="p-1 text-center">
                                <button
                                  type="button"
                                  title="Delete row"
                                  onClick={() =>
                                    deleteTableRow(S.key, rowObj.id)
                                  }
                                  className="p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer"
                                >
                                  <Trash2 className="w-3.5 h-3.5" />
                                </button>
                              </td>
                            </tr>
                          );
                        })}
                      </tbody>
                      <tfoot>
                        <tr className="sticky bottom-0 bg-slate-50 border-t border-slate-200 font-semibold text-xs">
                          <td
                            colSpan={8}
                            className="py-2.5 px-3 text-right text-slate-600"
                          >
                            Total ({outRows.length} rows)
                          </td>
                          <td className="py-2.5 px-3 text-right font-mono font-bold text-indigo-600">
                            {totPcs.toLocaleString()}
                          </td>
                          <td colSpan={2}></td>
                        </tr>
                      </tfoot>
                    </table>
                  </div>
                </article>
              );
            })}
          </div>
        ) : (
          /* EMPTY STATE */
          <div className="bg-white rounded-2xl border border-dashed border-slate-300 p-12 text-center space-y-2">
            <div className="w-12 h-12 rounded-2xl bg-slate-100 text-slate-400 flex items-center justify-center mx-auto mb-3">
              <LayoutGrid className="w-6 h-6" />
            </div>
            <h3 className="text-base font-bold text-slate-900">
              Ready for Any Buyer Booking File
            </h3>
            <p className="text-xs sm:text-sm text-slate-500 max-w-xl mx-auto">
              Upload any Excel workbook — automatically detects every sheet, separates multiple measurements into distinct rows in Step 3A, maps IALs to TPOs, and formats Row 2 as blank red.
            </p>
          </div>
        )}
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/interstorff-sussan-poly'],
};