import React, { useState, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Download,
  Plus,
  Trash2,
  CheckCircle2,
  AlertTriangle,
  Layers,
} from 'lucide-react';

/* ---------- CONSTANTS & PRESETS ---------- */
const CATS = ['Twill', 'Offset', 'Label', 'Poly'];
const ALL_DESTS = ['Twill', 'Offset', 'Label', 'Poly', 'Skip'];

const SZ =
  /\b(?:XXS|XS|S|M|L|XL|XXL|[2-6]XL)\s*(?:-|–|to)\s*(?:XXS|XS|S|M|L|XL|XXL|[2-6]XL)\b/i;

const PRESETS = [
  { rx: /international/i, cat: 'Label', sample: 'PFL001331', price: 0.13, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /blank\s*label/i, cat: 'Label', sample: 'PFL001329', price: 0.04, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /oeko/i, cat: 'Label', sample: 'PFL001332', price: 0.08, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /fendt\s*label/i, cat: 'Label', sample: 'PFL001333', price: 0.13, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /gots/i, cat: 'Label', sample: '', price: 0.08, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /psa\s*label/i, cat: 'Label', sample: 'PFL001417', price: 0.13, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /combination\s*label/i, cat: 'Label', sample: 'PFL001418', price: 0.013, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /^care\s*label(?:\s*\(\d+\))?$/i, cat: 'Label', sample: 'PFL001330', price: 0.13, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /brown\s*sticker|carton\s*sticker/i, cat: 'Offset', sample: 'OFF003049', price: 0.18, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /rudolf|silver\s*plus/i, cat: 'Offset', sample: 'OFF003050', price: 0.14, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /fendt\s*tag/i, cat: 'Offset', sample: 'OFF002860', price: 0.14, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /upf/i, cat: 'Offset', sample: 'OFF003051', price: 0.14, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /uv_|antibacterial|hangtag|a4/i, cat: 'Offset', sample: '', price: 0, base: 'PC', unit: '/DZ', key: 'po' },
  { rx: /hb\s*tape|harring|twill/i, cat: 'Twill', sample: 'TT000438', price: 0.05, base: 'yds', unit: '/yds', key: 'tcx' },
];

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
  ...[1, 2, 3, 4, 5, 6, 7, 8, 9].map((i) => 'KeyEntry' + i),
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
  ...[1, 2, 3, 4, 5, 6, 7, 8, 9].map((i) => 'KeyEntryName' + i),
];

const STORAGE_KEY = 'gcfg10';

/* ---------- PURE PARSING & CALCULATION HELPERS ---------- */
const r4 = (v) => Math.round(v * 1e4) / 1e4;
const nv = (v) => (/^\d+(\.\d+)?$/.test(String(v).trim()) ? Number(v) : v);

const calcTot = (r) => {
  const q = Number(r.qty) || 0;
  const p = Number(r.price) || 0;
  const u = String(r.unit || '').toLowerCase();
  return r4(u.includes('dz') ? (q / 12) * p : q * p);
};

const applyQtyMode = (v, cat, qm) =>
  qm === 'r'
    ? Math.round(v)
    : qm === 'u'
      ? Math.ceil(v)
      : cat === 'Poly'
        ? Math.round(v)
        : v;

const fmtStyle = (st, des, useStyleDes) =>
  useStyleDes && String(des || '').trim()
    ? `${String(st ?? '').trim()} (${String(des).trim()})`
    : String(st ?? '').trim();

function loadSavedCfg() {
  try {
    return JSON.parse(localStorage.getItem(STORAGE_KEY) || '{}');
  } catch {
    return {};
  }
}

function persistSavedCfg(cfg) {
  try {
    const o = {};
    for (const k in cfg) {
      const { cat, name, customName, sample, base, unit, key, size } = cfg[k];
      o[k] = { cat, name, customName, sample, base, unit, key, size };
    }
    localStorage.setItem(STORAGE_KEY, JSON.stringify(o));
  } catch {
    // ignore storage errors
  }
}

function inferPreset(fullName, erpVal, subVal) {
  const combined = `${fullName} ${erpVal} ${subVal}`;
  for (const p of PRESETS) {
    if (p.rx.test(fullName) || p.rx.test(combined)) return p;
  }
  const low = combined.toLowerCase();
  if (/tape|twill|harring/i.test(low))
    return { cat: 'Twill', sample: '', price: 0, base: 'yds', unit: '/yds', key: 'tcx' };
  if (/sticker|hangtag|paper|tag/i.test(low))
    return { cat: 'Offset', sample: '', price: 0, base: 'PC', unit: '/DZ', key: 'po' };
  if (/label/i.test(low))
    return { cat: 'Label', sample: '', price: 0, base: 'PC', unit: '/DZ', key: 'po' };
  return { cat: 'Skip', sample: '', price: 0, base: 'PC', unit: '/DZ', key: 'po' };
}

function buildDynamicItemName(r5Val, r6Val, erpVal) {
  const r5 = String(r5Val ?? '').replace(/\s+/g, ' ').trim();
  const sub = String(r6Val ?? '')
    .replace(/\(\s*(?:pcs|yds|dz|set|sets)\s*\)/gi, '')
    .replace(/\s+/g, ' ')
    .trim();
  const erp = String(erpVal ?? '').replace(/\s+/g, ' ').trim();

  if (/hb\s*tape|harring/i.test(r5 + ' ' + erp)) return '1cm HB Tape';
  const hasFeature =
    r5 &&
    !/^(style|article|poly|tpo|ial|po\b)/i.test(r5) &&
    r5.toLowerCase() !== sub.toLowerCase() &&
    r5.toLowerCase() !== erp.toLowerCase();

  if (!erp) return hasFeature ? `${sub} - ${r5}` : sub || 'Unknown Item';
  if (!sub || erp.toLowerCase() === sub.toLowerCase())
    return hasFeature ? `${erp} (${r5})` : erp;
  return hasFeature ? `${erp} (${sub} - ${r5})` : `${erp} (${sub})`;
}

function parseIalAndTpoCell(rawB) {
  const lines = String(rawB ?? '')
    .trim()
    .split(/\r?\n/)
    .map((s) => s.trim())
    .filter(Boolean);
  const ial = lines[0] || '';
  const rest = lines.slice(1).join(' ');
  const m = rest.match(/\d{2}-\d{2}-\d{3,6}-[A-Z]/gi);
  const tpo =
    m && m.length
      ? m.join(' & ')
      : rest
        ? rest
            .replace(/^TPO\s*[-:]?\s*/i, '')
            .replace(/\s+/g, ' ')
            .trim()
        : '';
  return { ial, tpo };
}

function fmtPolyName(W, L, F, fallback) {
  const w = String(W ?? '').trim();
  const l = String(L ?? '').trim();
  const f = String(F ?? '').trim();
  return w && l
    ? `PE Poly (W-${w} × L-${l}${f && Number(f) !== 0 ? ' + F-' + f : ''}) inch`
    : fallback || 'PE Poly';
}

function parsePriceCell(v) {
  if (v == null) return null;
  const m = String(v).match(/\$?\s*(\d*\.?\d+)\s*\/\s*([A-Za-z]+)/);
  if (!m) return null;
  const u = m[2].toLowerCase();
  return {
    price: Number(m[1]),
    unit: u === 'dz' ? '/DZ' : '/' + m[2].toUpperCase(),
  };
}

function parseWorkbook(wb, saved) {
  const blocks = [];
  const cfg = {};
  const hid = new Set();
  const hits = [];
  const sheets = [];

  const ensureItemCfg = (id, displayName, erpVal, subVal, isPoly = false) => {
    if (cfg[id]) return;
    const s = saved[id] || {};
    if (isPoly) {
      const isStdPoly = /11\.5\s*[×x]\s*L-15\.5\s*\+\s*F-2\.5/i.test(displayName);
      const defPolySample = isStdPoly ? 'POLY004739' : '';
      const defPolyPrice = isStdPoly ? 0.3 : 0;
      cfg[id] = {
        cat: s.cat || 'Poly',
        name: s.name || displayName,
        customName: Boolean(s.customName),
        sample: s.sample || defPolySample,
        base: s.base || 'PC',
        unit: s.unit || '/DZ',
        key: s.key || 'po',
        hdr: '',
        pOv: null,
        price: defPolyPrice,
        dp: defPolyPrice,
        src: 0,
        isNew: false,
        size: s.size || '',
      };
      return;
    }
    const pre = inferPreset(displayName, erpVal, subVal);
    cfg[id] = {
      cat: s.cat || pre.cat,
      name: s.name || displayName,
      customName: Boolean(s.customName),
      sample: s.sample || pre.sample,
      base: s.base || pre.base,
      unit: s.unit || pre.unit,
      key: s.key || pre.key,
      hdr: '',
      pOv: null,
      price: pre.price,
      dp: pre.price,
      src: 0,
      isNew: !s.cat && pre.cat === 'Skip',
      size: s.size || '',
    };
  };

  // Dynamic match: accepts "IAL", "IAL:", "IAL No", "IAL No.-", etc.
  const re = /^IAL(?:\s*No\.?\s*-?)?\s*:?$/i;
  const TP = /\b\d{2}-\d{2}-\d{3,6}-[A-Z]\b/i;
  const lastPolyPriceByDim = {};

  wb.SheetNames.forEach((sn) => {
    const ws = wb.Sheets[sn];
    if (!ws || !ws['!ref']) return;
    const n0 = blocks.length;
    const rg = XLSX.utils.decode_range(ws['!ref']);
    const mm = {};
    (ws['!merges'] || []).forEach((m) => {
      for (let r = m.s.r; r <= m.e.r; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) {
          mm[r + ',' + c] = [m.s.r, m.s.c];
        }
      }
    });

    const hc = ws['!cols'] || [];
    const hr = ws['!rows'] || [];
    if (/poly/i.test(sn)) hits.push('sheet name ' + sn);
    for (const a in ws) {
      if (a[0] === '!') continue;
      const v = ws[a].v;
      if (typeof v === 'string' && /poly/i.test(v) && hits.length < 8) {
        const c = XLSX.utils.decode_cell(a).c;
        hits.push(
          sn +
            '!' +
            a +
            ' (' +
            v.trim().replace(/\s+/g, ' ').slice(0, 40) +
            ')' +
            (hc[c] && hc[c].hidden ? ' [hidden column]' : '')
        );
      }
    }
    for (let c = 4; c < 60; c++) {
      if (hc[c] && hc[c].hidden) hid.add(XLSX.utils.encode_col(c));
    }

    const gRaw = (r, c) => {
      if (r < 0 || c < 0) return undefined;
      const k = mm[r + ',' + c];
      if (k) {
        r = k[0];
        c = k[1];
      }
      const x = ws[XLSX.utils.encode_cell({ r, c })];
      return x ? x.v : undefined;
    };
    const g = (r, c) => {
      if (c >= 4 && hc[c] && hc[c].hidden) return undefined;
      return gRaw(r, c);
    };

    const prices = {};
    let tcol = -1;

    for (let r = rg.s.r; r <= rg.e.r; r++) {
      const a = gRaw(r, 0);
      if (typeof a === 'string' && re.test(a.trim())) {
        const h = r + 1;
        let d = h + 1;
        let er = -1;
        if (/ERP/i.test(String(gRaw(d, 3) ?? ''))) {
          er = d;
          d++;
        }

        const parsedB = parseIalAndTpoCell(gRaw(r, 1));
        let styleVal = '';
        let styleDesVal = '';
        let articleVal = '';
        for (let c = 2; c <= rg.e.c; c++) {
          const lbl = String(gRaw(r, c) ?? '').trim();
          if (/^Style\s*:?$/i.test(lbl))
            styleVal = String(gRaw(r, c + 1) ?? '').trim();
          else if (/^Article\s*:?$/i.test(lbl))
            articleVal = String(gRaw(r, c + 1) ?? '').trim();
          else if (/^(?:Style\s*Des|Description)\s*:?$/i.test(lbl))
            styleDesVal = String(gRaw(r, c + 1) ?? '').trim();
        }

        let tc = -1;
        for (let c = 4; c <= rg.e.c; c++) {
          if (
            /TPO/i.test(String(gRaw(r, c) ?? '')) ||
            TP.test(String(gRaw(h, c) ?? ''))
          ) {
            tc = c;
            break;
          }
        }
        if (tc > 0) tcol = tc;
        else tc = tcol;

        let polySub = null;
        if (er > 0) {
          let pStart = -1;
          for (let c = 4; c <= rg.e.c; c++) {
            if (/poly/i.test([gRaw(r, c), gRaw(h, c)].join(' '))) {
              pStart = c;
              break;
            }
          }
          if (pStart >= 4) {
            const subMap = {};
            for (let c = pStart; c <= Math.min(rg.e.c, pStart + 10); c++) {
              const subHdr = String(gRaw(er, c) ?? '')
                .trim()
                .toLowerCase();
              if (!subHdr) continue;
              if (/^size$/i.test(subHdr)) subMap.size = c;
              else if (/^width$/i.test(subHdr)) subMap.width = c;
              else if (/^length$/i.test(subHdr)) subMap.length = c;
              else if (/^f[il]ap$/i.test(subHdr)) subMap.flap = c;
              else if (/garment/i.test(subHdr)) subMap.gqty = c;
              else if (/poly\s*qty/i.test(subHdr)) subMap.pqty = c;
              else if (/^price$/i.test(subHdr)) subMap.price = c;
            }
            if (
              subMap.pqty != null &&
              (subMap.size != null ||
                subMap.width != null ||
                subMap.length != null)
            ) {
              polySub = {
                start: pStart,
                end: Math.max(...Object.values(subMap)),
                ...subMap,
              };
            }
          }
        }

        let lc = 3;
        for (let c = 4; c <= rg.e.c; c++) {
          if (g(h, c) != null) lc = c;
        }
        let mx = lc;
        if (tc > 0) mx = Math.min(mx, tc - 1);
        if (polySub) mx = Math.min(mx, polySub.start - 1);

        const b = {
          ial: parsedB.ial,
          style: styleVal,
          article: articleVal,
          styleDes: styleDesVal,
          prices: { ...prices },
          hdr: {},
          ids: {},
          rows: [],
          polyRows: [],
          tpo: parsedB.tpo,
          tc,
        };
        const seenInBlock = {};

        for (let c = 4; c <= mx; c++) {
          if (g(h, c) == null) continue;
          const r5Raw = g(r, c);
          const r6Val = g(h, c);
          const erpVal = er > 0 ? g(er, c) : '';
          const prevR5 = String(g(r, c - 1) ?? '').trim();
          const r5Val =
            /^(?:style\s*des|description)\s*:?$/i.test(prevR5) ||
            /^article\s*:?$/i.test(prevR5) ||
            /^style\s*:?$/i.test(prevR5)
              ? ''
              : r5Raw;
          const hd = String(r6Val)
            .replace(/\(.*?\)/g, '')
            .replace(/\s+/g, ' ')
            .trim();
          const combined = [r6Val, erpVal, r5Val].join(' ');
          let baseId = null;
          let displayName = null;
          let sz = '';
          let isPoly = false;

          if (/poly|\(\s*L\s*\)\s*x/i.test(combined)) {
            isPoly = true;
            const m = (x) => {
              const y = combined.match(x);
              return y && y[1];
            };
            const N = '(\\d+(?:\\.\\d+)?)\\s*\\(\\s*';
            const L_ = m(new RegExp(N + 'L\\s*\\)', 'i'));
            const W_ = m(new RegExp(N + 'W\\s*\\)', 'i'));
            const F_ = m(new RegExp(N + 'F\\s*\\)', 'i'));
            displayName = fmtPolyName(W_, L_, F_, hd || 'PE Poly');
            baseId =
              'POLY_' +
              (L_ && W_
                ? `${W_}x${L_}x${F_ || ''}`
                : displayName.toLowerCase().replace(/[^a-z0-9]+/g, '_'));
            const z = [g(r - 1, c), combined].join(' ').match(SZ);
            sz = z
              ? z[0]
                  .toUpperCase()
                  .replace(/\s*(?:–|TO)\s*/g, '-')
                  .replace(/\s/g, '')
              : '';
          } else {
            displayName = buildDynamicItemName(r5Val, r6Val, erpVal);
            baseId =
              'ITEM_' +
              displayName.toLowerCase().replace(/[^a-z0-9]+/g, '_');
          }

          seenInBlock[baseId] = (seenInBlock[baseId] || 0) + 1;
          const occ = seenInBlock[baseId];
          const id = occ > 1 ? `${baseId}_${occ}` : baseId;
          const finalName = occ > 1 ? `${displayName} (${occ})` : displayName;

          ensureItemCfg(id, finalName, erpVal, r6Val, isPoly);
          if (isPoly && sz) cfg[id].size = sz;
          b.ids[c] = id;
          b.hdr[c] = hd;
        }

        if (!b.tpo && tc > 0) {
          const vHead = gRaw(h, tc);
          if (vHead != null && String(vHead).trim() !== '')
            b.tpo = String(vHead).trim();
          for (let x = d; x <= rg.e.r && !b.tpo; x++) {
            if (re.test(String(gRaw(x, 0) ?? '').trim())) break;
            const v = gRaw(x, tc);
            if (v != null && String(v).trim() !== '') b.tpo = String(v).trim();
          }
        }
        if (!b.tpo) {
          for (let x = r; x <= rg.e.r && !b.tpo; x++) {
            if (x > r && re.test(String(gRaw(x, 0) ?? '').trim())) break;
            for (let cc = 2; cc <= rg.e.c; cc++) {
              const m = String(gRaw(x, cc) ?? '').match(
                /\d{2}-\d{2}-\d{3,6}-[A-Z]/gi
              );
              if (m) {
                b.tpo = m.join(' & ');
                break;
              }
            }
          }
        }

        let curPo = '';
        let curColor = '';
        let curErp = '';
        for (; d <= rg.e.r; d++) {
          const e = gRaw(d, 0);
          if (typeof e === 'string' && re.test(e.trim())) break;
          if (hr[d] && hr[d].hidden) continue;
          const hasMainRow = e != null && String(e).trim() !== '';
          const hasPolySubRow =
            polySub &&
            (gRaw(d, polySub.pqty) != null || gRaw(d, polySub.size) != null);
          if (!hasMainRow && !hasPolySubRow) break;

          if (hasMainRow) {
            curErp = e;
            curPo = gRaw(d, 1) ?? curPo;
            curColor = gRaw(d, 2) ?? curColor;
            const q = {};
            for (const c in b.ids) {
              const v = g(d, +c);
              if (typeof v === 'number' && v > 0) q[c] = v;
            }
            b.rows.push({ erp: curErp, po: curPo, tcx: curColor, q });
          }

          if (hasPolySubRow) {
            const rawQty = gRaw(d, polySub.pqty);
            const qtyNum =
              typeof rawQty === 'number'
                ? rawQty
                : Number(String(rawQty ?? '').replace(/[^0-9.]/g, ''));
            const szVal =
              polySub.size != null
                ? String(gRaw(d, polySub.size) ?? '').trim()
                : '';
            const wVal =
              polySub.width != null
                ? String(gRaw(d, polySub.width) ?? '').trim()
                : '';
            const lVal =
              polySub.length != null
                ? String(gRaw(d, polySub.length) ?? '').trim()
                : '';
            const fVal =
              polySub.flap != null
                ? String(gRaw(d, polySub.flap) ?? '').trim()
                : '';
            const dimKey = `${wVal}x${lVal}x${fVal}`;
            const itemName = fmtPolyName(wVal, lVal, fVal, 'PE Poly');
            const id = 'POLY_' + (wVal && lVal ? dimKey : szVal || d);
            if (!(qtyNum > 0)) continue;

            let prObj =
              polySub.price != null
                ? parsePriceCell(gRaw(d, polySub.price))
                : null;
            if (prObj) lastPolyPriceByDim[dimKey] = prObj;
            else if (lastPolyPriceByDim[dimKey])
              prObj = lastPolyPriceByDim[dimKey];

            ensureItemCfg(id, itemName, 'Poly', 'Poly', true);
            if (szVal && !cfg[id].size) cfg[id].size = szVal;
            if (prObj && !cfg[id].price) {
              cfg[id].price = prObj.price;
              cfg[id].dp = prObj.price;
              cfg[id].unit = prObj.unit;
            }
            cfg[id].src += qtyNum;
            b.polyRows.push({
              col: id,
              erp: curErp,
              po: curPo,
              tcx: curColor,
              size: szVal,
              item: itemName,
              qty: qtyNum,
              price: prObj ? prObj.price : cfg[id].price,
              unit: prObj ? prObj.unit : cfg[id].unit,
            });
          }
        }
        blocks.push(b);
        r = d - 1;
        continue;
      }
      for (let c = 4; c <= rg.e.c; c++) {
        const prObj = parsePriceCell(gRaw(r, c));
        if (prObj) prices[c] = prObj;
      }
    }
    sheets.push(sn + ': ' + (blocks.length - n0) + ' IAL blocks');
  });

  blocks.forEach((b) => {
    for (const c in b.ids) {
      const k = b.ids[c];
      if (b.prices[c]) {
        cfg[k].price = b.prices[c].price;
        cfg[k].dp = b.prices[c].price;
        cfg[k].unit = b.prices[c].unit;
      }
      if (!cfg[k].hdr) cfg[k].hdr = b.hdr[c];
      b.rows.forEach((r) => {
        if (r.q[c] > 0) cfg[k].src += r.q[c];
      });
    }
  });

  return {
    blocks,
    cfg,
    meta: { hid: [...hid], hits, sheets },
  };
}

function buildRowsFromState(blocks, cfg, qm, useStyleDes) {
  const rows = [];
  let nid = 1;
  for (const k in cfg) {
    const f = cfg[k];
    if (f.cat === 'Skip') continue;
    blocks.forEach((b, bi) => {
      for (const c in b.ids) {
        if (b.ids[c] !== k) continue;
        const p = b.prices[c];
        b.rows.forEach((r) => {
          const q = r.q[c];
          if (!(q > 0)) return;
          rows.push({
            id: nid++,
            bi,
            col: k,
            cat: f.cat,
            sample: f.sample,
            style: fmtStyle(b.style, b.styleDes, useStyleDes),
            rawStyle: b.style,
            styleDes: b.styleDes,
            article: b.article,
            key2: f.key === 'tcx' ? r.tcx : r.po,
            po: r.po,
            tcx: r.tcx,
            erp: r.erp,
            tpo: b.tpo,
            size: f.size,
            ial: b.ial,
            item: f.name,
            raw: r4(q),
            qty: applyQtyMode(r4(q), f.cat, qm),
            base: f.base,
            price: f.pOv ?? (p ? p.price : f.price),
            unit: p ? p.unit : f.unit,
          });
        });
      }
      b.polyRows.forEach((pr) => {
        if (pr.col !== k) return;
        rows.push({
          id: nid++,
          bi,
          col: k,
          cat: f.cat,
          sample: f.sample,
          style: fmtStyle(b.style, b.styleDes, useStyleDes),
          rawStyle: b.style,
          styleDes: b.styleDes,
          article: b.article,
          key2: f.key === 'tcx' ? pr.tcx : pr.po,
          po: pr.po,
          tcx: pr.tcx,
          erp: pr.erp,
          tpo: b.tpo,
          size: pr.size || f.size,
          ial: b.ial,
          item: f.customName ? f.name : pr.item,
          raw: r4(pr.qty),
          qty: applyQtyMode(r4(pr.qty), f.cat, qm),
          base: f.base,
          price: f.pOv ?? pr.price,
          unit: pr.unit || f.unit,
        });
      });
    });
  }
  return rows;
}

/* ---------- COMPONENT ---------- */
export default function InterstoffSchoffleProTool() {
  const [blocks, setBlocks] = useState([]);
  const [cfg, setCfg] = useState({});
  const [rows, setRows] = useState([]);
  const [parseMeta, setParseMeta] = useState({ hid: [], hits: [], sheets: [] });
  const [fileName, setFileName] = useState('');
  const [activeTab, setActiveTab] = useState('Twill');
  const [syncRows, setSyncRows] = useState(true);
  const [qtyMode, setQtyMode] = useState('n');
  const [useStyleDes, setUseStyleDes] = useState(true);
  const [globalColorKey, setGlobalColorKey] = useState('');
  const [isDragging, setIsDragging] = useState(false);
  const [toastMsg, setToastMsg] = useState('');

  const fileInputRef = useRef(null);
  const toastTimerRef = useRef(null);

  const showToast = (msg) => {
    setToastMsg(msg);
    if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
    toastTimerRef.current = setTimeout(() => setToastMsg(''), 3000);
  };

  /* ---------- FILE UPLOAD ---------- */
  const handleFile = async (file) => {
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array', cellStyles: true });
      const saved = loadSavedCfg();
      const parsed = parseWorkbook(wb, saved);

      if (!parsed.blocks.length) {
        showToast(
          'No "IAL" blocks found — is this the buyer booking sheet?'
        );
        return;
      }

      const generatedRows = buildRowsFromState(
        parsed.blocks,
        parsed.cfg,
        qtyMode,
        useStyleDes
      );
      const firstPopulatedTab =
        CATS.find((c) => generatedRows.some((r) => r.cat === c)) || 'Twill';

      setBlocks(parsed.blocks);
      setCfg(parsed.cfg);
      setRows(generatedRows);
      setParseMeta(parsed.meta);
      setFileName(file.name);
      setActiveTab(firstPopulatedTab);

      const hasNew = Object.values(parsed.cfg).some((f) => f.isNew && f.src);
      showToast(
        `${generatedRows.length} rows generated` +
          (hasNew ? ' · NEW item(s) found — see master data' : '') +
          (parsed.meta.hid.length
            ? ' · hidden columns ignored: ' + parsed.meta.hid.join(', ')
            : '')
      );
    } catch (err) {
      showToast('Could not read file: ' + (err.message || 'Unknown error'));
    }
  };

  /* ---------- STEP 1: MASTER DATA HANDLERS ---------- */
  const getDisplayPrice = (k) => {
    const f = cfg[k];
    if (!f) return 0;
    const r = rows.find((x) => x.col === k);
    return f.pOv ?? (r ? r.price : f.price);
  };

  const updateMasterField = (k, field, rawValue) => {
    const val = field === 'price' ? Number(rawValue) : rawValue;
    const nextCfg = {
      ...cfg,
      [k]: {
        ...cfg[k],
        ...(field === 'price' ? { pOv: val } : { [field]: val }),
        ...(field === 'name' ? { customName: true } : {}),
        ...(field === 'cat' ? { isNew: false } : {}),
      },
    };
    setCfg(nextCfg);
    persistSavedCfg(nextCfg);

    if (field === 'cat') {
      const rebuilt = buildRowsFromState(blocks, nextCfg, qtyMode, useStyleDes);
      setRows(rebuilt);
      if (!rebuilt.some((r) => r.cat === activeTab)) {
        const fallback =
          CATS.find((c) => rebuilt.some((r) => r.cat === c)) || activeTab;
        setActiveTab(fallback);
      }
      return;
    }

    if (field === 'key') {
      setRows((prev) =>
        prev.map((r) =>
          r.col === k && r.po !== undefined
            ? { ...r, key2: val === 'tcx' ? r.tcx : r.po }
            : r
        )
      );
      return;
    }

    const rowFieldMap = {
      name: 'item',
      sample: 'sample',
      price: 'price',
      base: 'base',
      unit: 'unit',
      size: 'size',
    };
    const rf = rowFieldMap[field];
    if (rf) {
      setRows((prev) =>
        prev.map((r) => (r.col === k ? { ...r, [rf]: val } : r))
      );
    }
  };

  const handleGlobalColorKeyChange = (val) => {
    setGlobalColorKey('');
    if (!val) return;
    const nextCfg = {};
    for (const k in cfg) {
      nextCfg[k] = { ...cfg[k], key: val };
    }
    setCfg(nextCfg);
    persistSavedCfg(nextCfg);
    setRows((prev) =>
      prev.map((r) =>
        r.po !== undefined ? { ...r, key2: val === 'tcx' ? r.tcx : r.po } : r
      )
    );
    showToast(
      'Colour: ' + (val === 'po' ? 'PO colour code' : 'TCX colour name')
    );
  };

  const handleToggleStyleDes = (checked) => {
    setUseStyleDes(checked);
    setRows((prev) =>
      prev.map((r) =>
        r.rawStyle != null
          ? { ...r, style: fmtStyle(r.rawStyle, r.styleDes, checked) }
          : r
      )
    );
    showToast(checked ? 'Style + Style Desc. ON' : 'Style + Style Desc. OFF');
  };

  /* ---------- STEP 2: IAL, ARTICLE & TPO HANDLERS ---------- */
  const updateBlockField = (bi, field, val) => {
    setBlocks((prev) =>
      prev.map((b, idx) => (idx === bi ? { ...b, [field]: val } : b))
    );
    setRows((prev) =>
      prev.map((r) => (r.bi === bi ? { ...r, [field]: val } : r))
    );
  };

  /* ---------- STEP 3: G-FORMAT TABLE HANDLERS ---------- */
  const handleQtyModeChange = (nextQm) => {
    setQtyMode(nextQm);
    setRows((prev) =>
      prev.map((r) =>
        r.raw != null ? { ...r, qty: applyQtyMode(r.raw, r.cat, nextQm) } : r
      )
    );
    const labelMap = {
      n: 'Normal (exact trims / whole Poly)',
      r: 'Round figure (nearest whole)',
      u: 'Round up',
    };
    showToast('Quantity: ' + labelMap[nextQm]);
  };

  const updateRowCell = (rowId, field, rawVal) => {
    const isNum = field === 'qty' || field === 'price';
    const val = isNum ? (rawVal === '' ? '' : Number(rawVal)) : rawVal;

    const targetRow = rows.find((x) => x.id === rowId);
    if (!targetRow) return;

    setRows((prev) =>
      prev.map((r) => {
        if (r.id === rowId) {
          return {
            ...r,
            [field]: val,
            ...(field === 'qty' && r.raw != null ? { raw: val } : {}),
          };
        }
        if (
          syncRows &&
          ['sample', 'price', 'base', 'unit'].includes(field) &&
          r.cat === targetRow.cat &&
          r.item === targetRow.item
        ) {
          return { ...r, [field]: val };
        }
        return r;
      })
    );

    if (
      syncRows &&
      ['sample', 'price', 'base', 'unit'].includes(field) &&
      targetRow.col &&
      cfg[targetRow.col]
    ) {
      const k = targetRow.col;
      const nextCfg = {
        ...cfg,
        [k]: {
          ...cfg[k],
          ...(field === 'price' ? { pOv: val } : { [field]: val }),
        },
      };
      setCfg(nextCfg);
      persistSavedCfg(nextCfg);
    }
  };

  const addBlankRow = () => {
    const b0 = blocks[0] || {
      ial: '',
      style: '',
      article: '',
      styleDes: '',
      tpo: '',
    };
    const nextId = rows.reduce((m, r) => Math.max(m, r.id), 0) + 1;
    setRows((prev) => [
      ...prev,
      {
        id: nextId,
        bi: 0,
        col: '',
        cat: activeTab,
        sample: activeTab === 'Poly' ? 'POLY004739' : '',
        style: fmtStyle(b0.style, b0.styleDes, useStyleDes),
        rawStyle: b0.style,
        styleDes: b0.styleDes,
        article: b0.article || '',
        key2: '',
        erp: '',
        tpo: b0.tpo,
        ial: b0.ial,
        item:
          activeTab === 'Poly'
            ? 'PE Poly (W-11.5 × L-15.5 + F-2.5) inch'
            : '',
        qty: 0,
        size: activeTab === 'Poly' ? 'XXS-XL' : '',
        base: 'PC',
        price: activeTab === 'Poly' ? 0.3 : 0,
        unit: '/DZ',
      },
    ]);
  };

  const deleteRow = (rowId) => {
    setRows((prev) => prev.filter((r) => r.id !== rowId));
  };

  /* ---------- XLSX EXPORT ---------- */
  const buildWorkbookForCat = (cat) => {
    const a = [H1, []];
    rows
      .filter((r) => r.cat === cat)
      .forEach((r) => {
        const x = Array(23).fill(null);
        x[9] = r.sample || null;
        x[10] = nv(r.style);
        x[11] = nv(r.key2);
        x[12] = r.erp || null;
        x[13] = r.tpo || null;
        x[14] = r.ial || null;
        x[15] = r.size || null;
        x[16] = r.article ? String(r.article).trim() : null;
        x[18] = r.item || null;
        x[19] = Number(r.qty) || 0;
        x[20] = r.base || null;
        x[21] = Number(r.price) || 0;
        x[22] = r.unit || null;
        a.push(x);
      });

    const ws1 = XLSX.utils.aoa_to_sheet(a);
    const hideAI = cat !== 'Poly';
    ws1['!cols'] = [
      { wch: 31.4, hidden: hideAI },
      { wch: 19.7, hidden: hideAI },
      { wch: 38.1, hidden: hideAI },
      { wch: 10.4, hidden: hideAI },
      { wch: 13.7, hidden: hideAI },
      { wch: 19.7, hidden: hideAI },
      { wch: 22.9, hidden: hideAI },
      { wch: 7.3, hidden: hideAI },
      { wch: 4.9, hidden: hideAI },
      { wch: 12.4 },
      { wch: 24.0 },
      { wch: 14.3 },
      { wch: 11.0 },
      { wch: 22.0 },
      { wch: 22.0 },
      { wch: 13.6 },
      { wch: 12.0 },
      { wch: 6.4 },
      { wch: 34.0 },
      { wch: 13.0 },
      { wch: 9.0 },
      { wch: 9.5 },
      { wch: 9.0 },
    ];
    ws1['!rows'] = [{}, { hpt: 21 }];
    for (let r = 2; r < a.length; r++) {
      const cell = ws1[XLSX.utils.encode_cell({ r, c: 21 })];
      if (cell) cell.z = '0.00';
    }

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([H2]), 'Sheet2');
    return wb;
  };

  const downloadCategory = (cat) => {
    if (!rows.some((r) => r.cat === cat)) {
      showToast(`G-${cat} has no rows`);
      return;
    }
    const outName = cat === 'Label' ? 'G-Label.xlsx' : `G-${cat}.xlsx`;
    XLSX.writeFile(buildWorkbookForCat(cat), outName);
    showToast(`Downloading ${outName}`);
  };

  const downloadAllCategories = () => {
    const activeCats = CATS.filter((c) => rows.some((r) => r.cat === c));
    activeCats.forEach((c, idx) => {
      setTimeout(() => {
        const outName = c === 'Label' ? 'G-Label.xlsx' : `G-${c}.xlsx`;
        XLSX.writeFile(buildWorkbookForCat(c), outName);
      }, idx * 250);
    });
    if (activeCats.length) {
      showToast(`Exporting ${activeCats.length} G-format file(s)`);
    }
  };

  /* ---------- DERIVED METRICS ---------- */
  const masterItems = useMemo(
    () =>
      Object.entries(cfg)
        .filter(([, f]) => f.src > 0)
        .map(([k, f]) => {
          const itemRows = rows.filter((r) => r.col === k);
          const dispPrice = f.pOv ?? (itemRows[0] ? itemRows[0].price : f.price);
          const bad = [];
          if (f.cat !== 'Skip') {
            if (!String(f.sample).trim() && f.cat !== 'Poly')
              bad.push('Sample No');
            if (!(Number(dispPrice) > 0)) bad.push('Price');
            if (f.cat === 'Poly' && !String(f.size).trim()) bad.push('Size');
          }
          return {
            k,
            f,
            dispPrice,
            rowCount: itemRows.length,
            totQty: r4(
              itemRows.reduce((s, r) => s + (Number(r.qty) || 0), 0)
            ),
            bad,
          };
        }),
    [cfg, rows]
  );

  const warnCount = useMemo(
    () => masterItems.filter((it) => it.f.isNew || it.bad.length > 0).length,
    [masterItems]
  );

  const visibleTabs = useMemo(
    () => CATS.filter((c) => c === 'Poly' || rows.some((r) => r.cat === c)),
    [rows]
  );

  const activeRows = useMemo(
    () => rows.filter((r) => r.cat === activeTab),
    [rows, activeTab]
  );

  const tableColumns = useMemo(() => {
    const baseCols = [
      ['sample', 'Sample No', 'w-28 font-mono'],
      ['style', 'Style', 'w-44'],
      ['key2', 'Colour / PO code', 'w-32 font-mono'],
      ['erp', 'PO Number', 'w-28 font-mono'],
      ['article', 'Article No', 'w-24 font-mono'],
      ['tpo', 'TPO No', 'w-36 font-mono'],
      ['ial', 'IAL No', 'w-44 font-mono'],
      ['item', 'Item name', 'w-52'],
      ['qty', 'Qty', 'w-24 font-mono text-right'],
      ['base', 'Base', 'w-16 font-mono'],
      ['price', 'Price', 'w-20 font-mono text-right'],
      ['unit', 'Unit', 'w-16 font-mono'],
      ['tot', 'Total', 'w-24 font-mono text-right'],
    ];
    return activeTab === 'Poly'
      ? [baseCols[0], ['size', 'Size (col P)', 'w-24 font-mono'], ...baseCols.slice(1)]
      : baseCols;
  }, [activeTab]);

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
                Back to Interstoff Workspace
              </Link>
              <div className="flex items-center gap-3">
                <div className="w-10 h-10 rounded-xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center text-indigo-200 font-bold">
                  G
                </div>
                <div>
                  <h1 className="text-xl sm:text-2xl font-bold tracking-tight">
                    Schoffle Pro · Booking → G Format
                  </h1>
                  <p className="text-xs sm:text-sm text-slate-300">
                    Interstoff Apparels · Trims & Poly Work Order Converter (Twill, Offset, Label & Poly)
                  </p>
                </div>
              </div>
            </div>

            <button
              type="button"
              onClick={() => fileInputRef.current?.click()}
              className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs sm:text-sm font-semibold bg-indigo-600 hover:bg-indigo-700 text-white shadow-sm transition cursor-pointer"
            >
              <Upload className="w-4 h-4" />
              {blocks.length ? 'Replace Buyer Booking' : 'Upload Buyer Booking'}
            </button>
          </div>
        </div>

        {/* DROPZONE */}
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
            if (e.dataTransfer?.files?.[0]) handleFile(e.dataTransfer.files[0]);
          }}
          className={`bg-white rounded-2xl border-2 border-dashed transition cursor-pointer ${
            blocks.length ? 'px-5 py-3.5 flex items-center gap-3' : 'p-10 text-center'
          } ${
            isDragging
              ? 'border-indigo-500 bg-indigo-50/60'
              : 'border-slate-300 hover:border-indigo-500 hover:bg-slate-50/60'
          }`}
        >
          {blocks.length ? (
            <>
              <FileSpreadsheet className="w-5 h-5 text-indigo-600 shrink-0" />
              <div className="text-xs sm:text-sm">
                <span className="font-mono font-bold text-slate-900">
                  {fileName}
                </span>{' '}
                <span className="text-slate-500">
                  — drop another booking (.xlsx) here to replace it
                </span>
              </div>
            </>
          ) : (
            <>
              <div className="w-12 h-12 rounded-2xl bg-indigo-50 text-indigo-600 flex items-center justify-center mx-auto mb-3">
                <Upload className="w-6 h-6" />
              </div>
              <div className="text-base font-bold text-slate-900">
                Drop the buyer booking (.xlsx) here
              </div>
              <div className="text-xs sm:text-sm text-slate-500 mt-1">
                or click to choose a file — the Twill, Offset, Label and Poly G files are built automatically
              </div>
            </>
          )}
        </div>

        {/* MAIN WORKSPACE */}
        {blocks.length > 0 && (
          <div className="space-y-6">
            {/* SUMMARY METRIC CARDS */}
            <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-3.5">
              <div className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs">
                <div className="text-xs font-medium text-slate-500">
                  IAL Blocks
                </div>
                <div className="text-2xl font-mono font-bold text-slate-900 mt-1">
                  {blocks.length}
                </div>
              </div>

              {CATS.filter((c) => rows.some((r) => r.cat === c)).map((c) => {
                const badgeColors = {
                  Twill: 'text-purple-700 bg-purple-50 border-purple-200',
                  Offset: 'text-amber-700 bg-amber-50 border-amber-200',
                  Label: 'text-indigo-700 bg-indigo-50 border-indigo-200',
                  Poly: 'text-teal-700 bg-teal-50 border-teal-200',
                };
                return (
                  <div
                    key={c}
                    className="bg-white rounded-2xl border border-slate-200/90 p-4 shadow-xs"
                  >
                    <span
                      className={`inline-block px-2.5 py-0.5 rounded-full text-[11px] font-semibold border ${badgeColors[c]}`}
                    >
                      {c}
                    </span>
                    <div className="text-2xl font-mono font-bold text-slate-900 mt-1.5">
                      {rows.filter((r) => r.cat === c).length}
                    </div>
                    <div className="text-[11px] text-slate-400">rows</div>
                  </div>
                );
              })}

              <div
                className={`rounded-2xl border p-4 shadow-xs ${
                  warnCount
                    ? 'bg-amber-50 border-amber-300 text-amber-900'
                    : 'bg-white border-slate-200/90'
                }`}
              >
                <div className="text-xs font-medium text-slate-500">
                  {warnCount ? 'Needs attention' : 'All set'}
                </div>
                <div
                  className={`text-2xl font-mono font-bold mt-1 ${
                    warnCount ? 'text-amber-700' : 'text-emerald-600'
                  }`}
                >
                  {warnCount
                    ? `${warnCount} item${warnCount > 1 ? 's' : ''}`
                    : '✓'}
                </div>
                <div className="text-[11px] text-slate-500 mt-0.5">
                  {warnCount
                    ? 'fill missing Sample No / Price'
                    : 'ready to download'}
                </div>
              </div>
            </div>

            {/* SECTION 1: ITEM MASTER DATA */}
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
              <div className="px-5 py-4 border-b border-slate-200/80 flex flex-wrap items-center gap-3 bg-slate-50/50">
                <span className="w-6 h-6 rounded-full bg-indigo-600 text-white text-xs font-bold flex items-center justify-center shrink-0">
                  1
                </span>
                <div>
                  <h2 className="text-sm font-bold text-slate-900">
                    Item Master Data
                  </h2>
                  <p className="text-xs text-slate-500">
                    Change here once — every row in the G files below updates automatically.
                  </p>
                </div>

                <div className="flex-1" />

                <div className="flex flex-wrap items-center gap-3">
                  <label className="inline-flex items-center gap-2 px-3 py-1.5 rounded-full border border-slate-200 bg-slate-50 text-xs font-semibold text-slate-700 cursor-pointer select-none">
                    <input
                      type="checkbox"
                      checked={useStyleDes}
                      onChange={(e) => handleToggleStyleDes(e.target.checked)}
                      className="sr-only peer"
                    />
                    <span className="w-8 h-4 bg-slate-300 rounded-full relative transition peer-checked:bg-indigo-600 after:content-[''] after:absolute after:top-0.5 after:left-0.5 after:w-3 after:h-3 after:bg-white after:rounded-full after:transition peer-checked:after:translate-x-4" />
                    <span>Style + Style Desc.</span>
                    <span className="text-[11px] font-normal text-slate-400">
                      {useStyleDes
                        ? '(7730 (WS Signalheld T Shirt H))'
                        : '(7730 only)'}
                    </span>
                  </label>

                  <label className="inline-flex items-center gap-2 text-xs text-slate-600 font-medium">
                    <span>Colour in G files</span>
                    <select
                      value={globalColorKey}
                      onChange={(e) =>
                        handleGlobalColorKeyChange(e.target.value)
                      }
                      className="rounded-xl bg-slate-50 border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                    >
                      <option value="">Per item (as set in table)</option>
                      <option value="po">All: PO colour code</option>
                      <option value="tcx">All: TCX colour name</option>
                    </select>
                  </label>
                </div>
              </div>

              <div className="overflow-x-auto max-h-[460px]">
                <table className="w-full min-w-[1060px] border-collapse text-left text-xs">
                  <thead>
                    <tr className="sticky top-0 z-10 bg-slate-50/95 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                      <th className="py-2.5 px-3">Destination</th>
                      <th className="py-2.5 px-3">Item Name</th>
                      <th className="py-2.5 px-3">Sample No</th>
                      <th className="py-2.5 px-3">Price</th>
                      <th className="py-2.5 px-3">Base</th>
                      <th className="py-2.5 px-3">Unit</th>
                      <th className="py-2.5 px-3">Size (Col P)</th>
                      <th className="py-2.5 px-3">Colour Key</th>
                      <th className="py-2.5 px-3 text-right">Rows</th>
                      <th className="py-2.5 px-3 text-right">Total Qty</th>
                      <th className="py-2.5 px-3">Status</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {masterItems.map(
                      ({ k, f, dispPrice, rowCount, totQty, bad }) => {
                        const isSampleMissing =
                          f.cat !== 'Skip' &&
                          f.cat !== 'Poly' &&
                          !String(f.sample).trim();
                        const isPriceMissing =
                          f.cat !== 'Skip' && !(Number(dispPrice) > 0);
                        const isSizeMissing =
                          f.cat === 'Poly' && !String(f.size).trim();

                        return (
                          <tr key={k} className="hover:bg-slate-50/70">
                            <td className="p-1.5 w-28">
                              <select
                                value={f.cat}
                                onChange={(e) =>
                                  updateMasterField(k, 'cat', e.target.value)
                                }
                                className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2 py-1.5 font-semibold text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                              >
                                {ALL_DESTS.map((o) => (
                                  <option key={o} value={o}>
                                    {o}
                                  </option>
                                ))}
                              </select>
                            </td>
                            <td className="p-1.5 min-w-[200px]">
                              <input
                                type="text"
                                value={f.name}
                                onChange={(e) =>
                                  updateMasterField(k, 'name', e.target.value)
                                }
                                className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2 py-1.5 text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                              />
                            </td>
                            <td className="p-1.5 w-32">
                              <input
                                type="text"
                                value={f.sample}
                                onChange={(e) =>
                                  updateMasterField(k, 'sample', e.target.value)
                                }
                                className={`w-full rounded-lg border px-2 py-1.5 font-mono focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                                  isSampleMissing
                                    ? 'bg-amber-50 border-amber-400 text-amber-900'
                                    : 'bg-slate-50 border-slate-200 text-slate-900'
                                }`}
                              />
                            </td>
                            <td className="p-1.5 w-24">
                              <input
                                type="number"
                                step="any"
                                value={dispPrice}
                                onChange={(e) =>
                                  updateMasterField(k, 'price', e.target.value)
                                }
                                className={`w-full rounded-lg border px-2 py-1.5 font-mono text-right focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                                  isPriceMissing
                                    ? 'bg-amber-50 border-amber-400 text-amber-900'
                                    : 'bg-slate-50 border-slate-200 text-slate-900'
                                }`}
                              />
                            </td>
                            <td className="p-1.5 w-20">
                              <input
                                type="text"
                                value={f.base}
                                onChange={(e) =>
                                  updateMasterField(k, 'base', e.target.value)
                                }
                                className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2 py-1.5 font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                              />
                            </td>
                            <td className="p-1.5 w-20">
                              <input
                                type="text"
                                value={f.unit}
                                onChange={(e) =>
                                  updateMasterField(k, 'unit', e.target.value)
                                }
                                className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2 py-1.5 font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                              />
                            </td>
                            <td className="p-1.5 w-24">
                              <input
                                type="text"
                                disabled={f.cat !== 'Poly'}
                                value={f.size}
                                onChange={(e) =>
                                  updateMasterField(k, 'size', e.target.value)
                                }
                                className={`w-full rounded-lg border px-2 py-1.5 font-mono disabled:opacity-40 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                                  isSizeMissing
                                    ? 'bg-amber-50 border-amber-400 text-amber-900'
                                    : 'bg-slate-50 border-slate-200 text-slate-900'
                                }`}
                              />
                            </td>
                            <td className="p-1.5 w-36">
                              <select
                                value={f.key}
                                onChange={(e) =>
                                  updateMasterField(k, 'key', e.target.value)
                                }
                                className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2 py-1.5 text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                              >
                                <option value="po">PO colour code</option>
                                <option value="tcx">TCX colour name</option>
                              </select>
                            </td>
                            <td className="py-2 px-3 text-right font-mono text-slate-700">
                              {rowCount}
                            </td>
                            <td className="py-2 px-3 text-right font-mono text-slate-700 whitespace-nowrap">
                              {f.cat === 'Skip'
                                ? `(${r4(f.src)} skipped)`
                                : totQty}
                            </td>
                            <td className="py-2 px-3 whitespace-nowrap">
                              {f.isNew ? (
                                <span className="inline-flex items-center gap-1 text-amber-700 font-semibold">
                                  <AlertTriangle className="w-3.5 h-3.5" />
                                  New item — choose Destination
                                </span>
                              ) : f.cat === 'Skip' ? (
                                <span className="text-slate-400">
                                  Not exported
                                </span>
                              ) : bad.length ? (
                                <span className="inline-flex items-center gap-1 text-amber-700 font-semibold">
                                  <AlertTriangle className="w-3.5 h-3.5" />
                                  {bad.join(' & ')} missing
                                </span>
                              ) : (
                                <span className="inline-flex items-center gap-1 text-emerald-700 font-semibold">
                                  <CheckCircle2 className="w-3.5 h-3.5" />
                                  Ready
                                </span>
                              )}
                            </td>
                          </tr>
                        );
                      }
                    )}
                  </tbody>
                </table>
              </div>
            </section>

            {/* SECTION 2: IAL, ARTICLE & TPO NUMBERS */}
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
              <div className="px-5 py-4 border-b border-slate-200/80 flex items-center gap-3 bg-slate-50/50">
                <span className="w-6 h-6 rounded-full bg-indigo-600 text-white text-xs font-bold flex items-center justify-center shrink-0">
                  2
                </span>
                <div>
                  <h2 className="text-sm font-bold text-slate-900">
                    IAL, Article & TPO Numbers
                  </h2>
                  <p className="text-xs text-slate-500">
                    Edit IAL, Article, or TPO here and it updates in every G file. Found automatically from the buyer file when possible.
                  </p>
                </div>
              </div>

              <div className="overflow-x-auto max-h-64">
                <table className="w-full min-w-[760px] border-collapse text-left text-xs">
                  <thead>
                    <tr className="sticky top-0 z-10 bg-slate-50/95 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                      <th className="py-2.5 px-4">IAL No (Editable · Col O)</th>
                      <th className="py-2.5 px-4">Style</th>
                      <th className="py-2.5 px-4">
                        Article No (Editable · KeyEntry7 / Col Q)
                      </th>
                      <th className="py-2.5 px-4">Style Des.</th>
                      <th className="py-2.5 px-4">
                        TPO No (Editable · KeyEntry4 / Col N)
                      </th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {blocks.map((b, i) => (
                      <tr key={i} className="hover:bg-slate-50/70">
                        <td className="p-1.5 pl-4 w-56">
                          <input
                            type="text"
                            value={b.ial}
                            onChange={(e) =>
                              updateBlockField(i, 'ial', e.target.value)
                            }
                            className={`w-full rounded-lg border px-2.5 py-1.5 font-mono focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                              String(b.ial).trim()
                                ? 'bg-slate-50 border-slate-200 text-slate-900'
                                : 'bg-amber-50 border-amber-400 text-amber-900'
                            }`}
                          />
                        </td>
                        <td className="py-2 px-4 font-mono font-semibold text-slate-800">
                          {b.style}
                        </td>
                        <td className="p-1.5 w-36">
                          <input
                            type="text"
                            value={b.article || ''}
                            onChange={(e) =>
                              updateBlockField(i, 'article', e.target.value)
                            }
                            className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2.5 py-1.5 font-mono text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </td>
                        <td className="py-2 px-4 text-slate-500">
                          {b.styleDes || ''}
                        </td>
                        <td className="p-1.5 pr-4 w-56">
                          <input
                            type="text"
                            value={b.tpo}
                            onChange={(e) =>
                              updateBlockField(i, 'tpo', e.target.value)
                            }
                            className={`w-full rounded-lg border px-2.5 py-1.5 font-mono focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                              String(b.tpo).trim()
                                ? 'bg-slate-50 border-slate-200 text-slate-900'
                                : 'bg-amber-50 border-amber-400 text-amber-900'
                            }`}
                          />
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </section>

            {/* SECTION 3: G-FORMAT FILES */}
            <section className="bg-white rounded-2xl border border-slate-200/90 shadow-xs overflow-hidden">
              <div className="px-5 py-4 border-b border-slate-200/80 flex flex-wrap items-center justify-between gap-3 bg-slate-50/50">
                <div className="flex items-center gap-3">
                  <span className="w-6 h-6 rounded-full bg-indigo-600 text-white text-xs font-bold flex items-center justify-center shrink-0">
                    3
                  </span>
                  <h2 className="text-sm font-bold text-slate-900">
                    G-Format Files
                  </h2>
                </div>

                {/* CATEGORY TABS */}
                <div className="flex flex-wrap items-center gap-1.5 bg-slate-100 p-1 rounded-xl">
                  {visibleTabs.map((t) => {
                    const cnt = rows.filter((r) => r.cat === t).length;
                    return (
                      <button
                        key={t}
                        type="button"
                        onClick={() => setActiveTab(t)}
                        className={`px-3.5 py-1.5 rounded-lg text-xs font-semibold transition cursor-pointer ${
                          activeTab === t
                            ? 'bg-white text-slate-900 shadow-2xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        G-{t}{' '}
                        <span className="font-mono text-slate-400">
                          ({cnt})
                        </span>
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* ACTION BAR */}
              <div className="px-5 py-3 bg-slate-50 border-b border-slate-200/80 flex flex-wrap items-center gap-3">
                <button
                  type="button"
                  onClick={() => downloadCategory(activeTab)}
                  className="inline-flex items-center gap-1.5 px-4 py-2 rounded-xl text-xs font-semibold bg-emerald-600 hover:bg-emerald-700 text-white shadow-2xs transition cursor-pointer"
                >
                  <Download className="w-3.5 h-3.5" />
                  Download G-{activeTab}.xlsx
                </button>

                <button
                  type="button"
                  onClick={downloadAllCategories}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition cursor-pointer"
                >
                  <Layers className="w-3.5 h-3.5" />
                  Download All
                </button>

                <button
                  type="button"
                  onClick={addBlankRow}
                  className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs font-semibold bg-white border border-slate-200 text-slate-700 hover:border-indigo-400 hover:text-indigo-600 transition cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Add Row
                </button>

                <label className="inline-flex items-center gap-2 text-xs text-slate-600 font-medium">
                  <span>Quantity</span>
                  <select
                    value={qtyMode}
                    onChange={(e) => handleQtyModeChange(e.target.value)}
                    className="rounded-xl bg-white border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  >
                    <option value="n">
                      Normal (exact trims / whole Poly)
                    </option>
                    <option value="r">Round figure (nearest whole)</option>
                    <option value="u">Round up</option>
                  </select>
                </label>

                <div className="flex-1" />

                <label className="inline-flex items-center gap-2 text-xs text-slate-600 cursor-pointer select-none">
                  <input
                    type="checkbox"
                    checked={syncRows}
                    onChange={(e) => setSyncRows(e.target.checked)}
                    className="rounded accent-indigo-600"
                  />
                  <span>
                    Row edit changes all rows of the same item (Sample No, Price, Base, Unit)
                  </span>
                </label>
              </div>

              {/* LINE ITEMS TABLE */}
              <div className="overflow-x-auto max-h-[520px]">
                {activeRows.length > 0 ? (
                  <table className="w-full min-w-[1260px] border-collapse text-left text-xs">
                    <thead>
                      <tr className="sticky top-0 z-10 bg-slate-50/95 border-b border-slate-200/80 text-[11px] font-semibold uppercase tracking-wider text-slate-500">
                        {tableColumns.map(([key, label]) => (
                          <th key={key} className="py-2.5 px-3">
                            {label}
                          </th>
                        ))}
                        <th className="py-2.5 px-2 w-10"></th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100">
                      {activeRows.map((r) => (
                        <tr
                          key={r.id}
                          className="hover:bg-slate-50/70 transition-colors"
                        >
                          {tableColumns.map(([field, , widthCls]) => {
                            const isTotal = field === 'tot';
                            const isNum = field === 'qty' || field === 'price';
                            const isSampleWarn =
                              field === 'sample' &&
                              r.cat !== 'Poly' &&
                              !String(r.sample).trim();
                            const isPriceWarn =
                              field === 'price' && !(Number(r.price) > 0);

                            return (
                              <td key={field} className="p-1.5">
                                <input
                                  type={isNum ? 'number' : 'text'}
                                  step={isNum ? 'any' : undefined}
                                  readOnly={isTotal}
                                  value={
                                    isTotal ? calcTot(r) : (r[field] ?? '')
                                  }
                                  onChange={
                                    isTotal
                                      ? undefined
                                      : (e) =>
                                          updateRowCell(
                                            r.id,
                                            field,
                                            e.target.value
                                          )
                                  }
                                  className={`${widthCls} rounded-lg border px-2 py-1.5 text-xs outline-none transition ${
                                    isTotal
                                      ? 'bg-slate-100/80 border-transparent font-semibold text-slate-700 cursor-default'
                                      : isSampleWarn || isPriceWarn
                                        ? 'bg-amber-50 border-amber-400 text-amber-900 focus:bg-white focus:border-indigo-500'
                                        : 'bg-slate-50 border-slate-200 text-slate-900 focus:bg-white focus:border-indigo-500 focus:ring-2 focus:ring-indigo-500/20'
                                  }`}
                                />
                              </td>
                            );
                          })}
                          <td className="p-1.5 text-center">
                            <button
                              type="button"
                              title="Delete row"
                              onClick={() => deleteRow(r.id)}
                              className="p-1 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer"
                            >
                              <Trash2 className="w-3.5 h-3.5" />
                            </button>
                          </td>
                        </tr>
                      ))}
                    </tbody>
                  </table>
                ) : (
                  <div className="p-8 text-xs sm:text-sm text-slate-600 space-y-2">
                    {activeTab === 'Poly' ? (
                      <>
                        <p className="font-semibold text-slate-900">
                          No Poly found in this booking.
                        </p>
                        <p>
                          <strong>What the app read:</strong>{' '}
                          {parseMeta.sheets.join('; ')}.{' '}
                          {parseMeta.hits.length
                            ? 'Cells with the word Poly: ' +
                              parseMeta.hits.join('; ')
                            : 'The word Poly does not appear anywhere in this file.'}
                        </p>
                      </>
                    ) : (
                      <p>No rows for this file in this booking.</p>
                    )}
                  </div>
                )}
              </div>
            </section>
          </div>
        )}
      </div>

      {/* TOAST NOTIFICATION */}
      {toastMsg && (
        <div className="fixed left-1/2 bottom-6 -translate-x-1/2 z-40 px-4 py-2.5 rounded-xl bg-slate-900 text-white text-xs sm:text-sm font-medium shadow-xl">
          {toastMsg}
        </div>
      )}
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/interstoff-schoffle-pro'],
};
