import React, { useState, useRef, useMemo } from 'react';
import { Link } from 'react-router-dom';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Sliders,
  LayoutGrid,
  Table2,
  Download,
  RotateCcw,
  Plus,
  Trash2,
  X,
  Lock,
  GripVertical,
  CheckCircle2,
  AlertCircle,
  Tag,
  Layers,
  Package,
  DollarSign,
  Receipt,
} from 'lucide-react';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

// ===== Pure Parsing & Utility Helpers (100% Preserved from Original) =====
const cleanStr = (s) => String(s ?? '').replace(/\u0000/g, '-');
const fix = (s) => cleanStr(s).replace(/\s+/g, ' ').trim();
const na = (s) => {
  const v = fix(s);
  return !v || /^(n\/a|not\s*applicable|-)$/i.test(v) ? 'N/A' : v;
};
const num = (s) => {
  const n = +String(s ?? '').replace(/,/g, '').trim();
  return Number.isFinite(n) ? n : 0;
};

function mkLines(items) {
  const it = items
    .filter((i) => i.str && i.str.trim())
    .map((i) => ({
      s: cleanStr(i.str).trim(),
      x: i.transform[4],
      y: i.transform[5],
      w: i.width,
      h: i.height || 10,
    }));
  it.sort((a, b) => b.y - a.y || a.x - b.x);
  const L = [];
  for (const i of it) {
    let l = L.find((line) => Math.abs(line.y - i.y) <= 2.5);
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

function mergeChars(items) {
  const src = items
    .filter((i) => i.str && i.str.trim())
    .map((i) => ({
      s: cleanStr(i.str).trim(),
      x: i.transform[4],
      y: i.transform[5],
      w: i.width,
      h: i.height,
    }))
    .sort((a, b) => b.y - a.y || a.x - b.x);
  const out = [];
  let cur = null;
  for (const t of src) {
    if (cur && Math.abs(cur.y - t.y) < 0.8 && t.x - (cur.x + cur.w) <= 1.2 && t.x >= cur.x) {
      cur.s += t.s;
      cur.w = Math.max(cur.w, t.x + t.w - cur.x);
    } else {
      if (cur) out.push(cur);
      cur = { s: t.s, x: t.x, y: t.y, w: t.w, h: t.h };
    }
  }
  if (cur) out.push(cur);
  return out.map((o) => ({ str: o.s, transform: [1, 0, 0, 1, o.x, o.y], width: o.w, height: o.h }));
}

// 1. Offset / Main Size Label Parser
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
      if ((m = t.match(/JOB NO[:\s-]+([A-Za-z0-9-]+)/i))) job = job || fix(m[1]);
      if ((m = t.match(/QTY[:\s-]+([\d,]+)\s*PCS/i))) stated.qty = num(m[1]);
      if (/^(.*\s)?TOTAL[:\s-]+\$[\d,.]+$/i.test(t) && (m = t.match(/\$([\d,.]+)$/))) stated.amt = num(m[1]);
      if ((m = t.match(/INHOUSE\s+(.+?)\s+BOOKING QTY/i))) {
        sizes = m[1].split(/\s+/);
      }
      if (
        (m = t.match(
          /STYLE NO[:\s-]+(\S+).*?ORDER[:\s-]+(\S+)\s*\|\s*JO CODE[:\s-]+(\S+)\s*\|\s*PO NO[:\s-]+(\S+)\s*\|\s*COLOR[:\s-]+(.+)$/i
        ))
      ) {
        cur = { style: m[1], order: na(m[2]), jo: na(m[3]), po: na(m[4]), color: fix(m[5]) };
        continue;
      }
      if (/Allowance/i.test(t)) {
        const mm = t.match(/^(\S+)\s+(.+?)\s+(\d+)\s+(\S+)\s+\d{1,2}-[A-Za-z]{3}-\d{2}/);
        const pp = t.match(/\$([\d,.]+)/);
        if (mm && pp) win = { item: fix(mm[2]), model: mm[3], price: num(pp[1]) };
        continue;
      }
      if ((m = t.match(/^BOOKING QTY\s+(.+)$/i)) && cur && win) {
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
  return { type: 'offset', label: 'Offset label', job, rows, stated, unitLabel: 'pcs' };
}

// 2. Sewing Thread Booking Statement Parser
function parseSewing(pages) {
  const rows = [];
  let cols = null;
  let job = '';
  const all = [];
  let grp = { style: '', jo: 'N/A', po: 'N/A', order: 'N/A' };
  let barStyle = '';
  const gre = /STYLE & GROUP[:\s-]+(.+?)\s*\|\s*JO[:\s-]+(\S+)\s*\|\s*PO[:\s-]+(\S+).*?ORDER NO[:\s-]+(\S+)/i;
  const barRe = /BOOKING\s*BATCH|STYLE\s*NAME\s*:/i;
  const HDR = [
    ['jo', (s) => s === 'JO'],
    ['style', (s) => s === 'STYLE'],
    ['color', (s) => s === 'BODY'],
    ['part', (s) => s.startsWith('PARTICUL')],
    ['brand', (s) => s === 'BRAND'],
    ['cone', (s) => s === 'CONE'],
    ['inhouse', (s) => s === 'INHOUSE'],
    ['gmts', (s) => s === 'GMTS'],
    ['allow', (s) => s.startsWith('ALLOWANCE')],
    ['book', (s) => s === 'BOOKING'],
    ['price', (s) => s.startsWith('PRICE')],
    ['total', (s) => s === 'TOTAL'],
    ['remarks', (s) => s === 'REMARKS'],
    ['status', (s) => s === 'STATUS'],
  ];
  const isHdrLine = (l) => /JO\s*CODE/i.test(l.t) && /STATUS/i.test(l.t);

  const headerCols = (items, hy) => {
    const H = items
      .filter((i) => i.transform[5] <= hy + 8 && i.transform[5] >= hy - 12)
      .map((i) => ({ s: cleanStr(i.str).trim().toUpperCase(), x: i.transform[4], w: i.width }))
      .sort((p, q) => p.x - q.x);
    const st = [];
    let prev = -1e9;
    for (const [n, test] of HDR) {
      const f = H.find((t) => test(t.s) && t.x > prev);
      if (!f) return null;
      st.push({ n, x: f.x });
      prev = f.x;
    }
    return st.map((c, k) => {
      const lo = c.x - 6;
      const hi = k + 1 < st.length ? st[k + 1].x - 6 : 1e9;
      const g = H.filter((t) => t.x >= lo && t.x < hi);
      return { n: c.n, c: (Math.min(...g.map((t) => t.x)) + Math.max(...g.map((t) => t.x + t.w))) / 2 };
    });
  };

  for (const raw of pages) {
    const items = mergeChars(raw);
    const L = mkLines(items);
    L.forEach((l) => all.push(l.t));
    for (const l of L) {
      const m = l.t.match(/JOB NO[:\s-]+([A-Za-z0-9-]+)/i);
      if (m) job = job || fix(m[1]);
    }
    const heads = L.filter(isHdrLine);
    if (heads.length) {
      const c = headerCols(items, heads[0].y);
      if (c) cols = c;
    }
    if (!cols) continue;

    const sumLine = L.find((l) => /SUMMARY\s*BREAKDOWN/i.test(l.t));
    const limitY = sumLine ? sumLine.y + 4 : -1e9;

    const skipLines = L.filter((l) => barRe.test(l.t) || (/FINANCIAL|SUMMARY/i.test(l.t) && !isHdrLine(l)));
    const inBand = (i) => heads.some((hd) => i.y <= hd.y + 9 && i.y >= hd.y - 9);
    const onSkip = (i) => skipLines.some((l) => Math.abs(l.y - i.y) <= 2.5);

    const D = items
      .filter((i) => i.str && i.str.trim() && i.transform[5] > limitY)
      .map((i) => ({ s: cleanStr(i.str).trim(), x: i.transform[4], y: i.transform[5], w: i.width }))
      .filter((i) => !inBand(i) && !onSkip(i));

    const colOf = (i) => {
      const cx = i.x + i.w / 2;
      let b = 0;
      cols.forEach((c, k) => {
        if (Math.abs(c.c - cx) < Math.abs(cols[b].c - cx)) b = k;
      });
      return cols[b].n;
    };

    let A = D.filter((i) => colOf(i) === 'status' && /^[A-Z]{4,}$/.test(i.s)).sort((p, q) => q.y - p.y);
    A = A.filter((a, k) => k === 0 || A[k - 1].y - a.y > 6);
    if (!A.length) continue;

    const bars = L.filter((l) => /STYLE\s*NAME\s*:/i.test(l.t));
    const G = L.filter((l) => gre.test(l.t));
    const rowItems = A.map(() => []);
    for (const i of D) {
      let k = -1;
      let d = 1e9;
      A.forEach((a, n) => {
        const dd = Math.abs(a.y - i.y);
        if (dd < d) {
          d = dd;
          k = n;
        }
      });
      if (k >= 0 && d <= 16) rowItems[k].push(i);
    }

    A.forEach((a, k) => {
      const f = {};
      cols.forEach((c) => {
        const g = rowItems[k]
          .filter((i) => colOf(i) === c.n)
          .sort((p, q) => (Math.abs(p.y - q.y) > 2.5 ? q.y - p.y : p.x - q.x));
        let t = '';
        let pe = null;
        let py = null;
        for (const i of g) {
          if (pe !== null && (Math.abs(i.y - py) > 2.5 || i.x - pe > 1.2)) t += ' ';
          t += i.s;
          pe = i.x + i.w;
          py = i.y;
        }
        f[c.n] = t;
      });
      const q = (f.book || '').match(/[\d,]+(?:\.\d+)?/);
      const pr = (f.price || '').match(/[\d.]+/);
      if (!q || !pr) return;

      const gl = G.filter((g) => g.y > a.y).pop();
      const gm = gl && gl.t.match(gre);
      const gg = gm ? { style: gm[1], jo: gm[2], po: gm[3], order: gm[4] } : grp;
      const bl = bars.filter((b) => b.y > a.y).pop();
      const bm = bl && bl.t.match(/STYLE\s*NAME\s*:\s*(.+)$/i);
      const style = fix(f.style) || (bm ? fix(bm[1]) : barStyle) || gg.style;

      const cone = num(((f.cone || '').match(/[\d,.]+/) || [0])[0]);
      const cnt = ((f.part || '').match(/\d+\/\d+/) || [''])[0];
      rows.push({
        sample: '',
        style,
        color: fix(f.color),
        po: na(gg.po),
        order: na(gg.order),
        jo: na(f.jo || gg.jo),
        size: '',
        model: '',
        item: fix('Sewing Thread ' + cnt + ' ' + Math.round(cone) + ' MTR'),
        qty: num(q[0]),
        base: 'cone',
        price: +pr[0],
        unit: '/cone',
      });
    });
    const lastBar = bars[bars.length - 1];
    if (lastBar) {
      const m = lastBar.t.match(/STYLE\s*NAME\s*:\s*(.+)$/i);
      if (m) barStyle = fix(m[1]);
    }
    const lastG = G[G.length - 1];
    if (lastG) {
      const m = lastG.t.match(gre);
      grp = { style: m[1], jo: m[2], po: m[3], order: m[4] };
    }
  }

  const txt = all.join(' ');
  const stated = {};
  let m;
  {
    const pc = [...txt.matchAll(/([\d,]+)\s*Pcs/gi)];
    if (pc.length > 1) stated.qty = num(pc[pc.length - 1][1]);
  }
  if ((m = txt.match(/Grand\s*Total[\s\S]*?\$\s*([\d,.]+)/i))) stated.amt = num(m[1]);
  return { type: 'sewing', label: 'Sewing thread', job, rows, stated, unitLabel: 'cones' };
}

// 3. Dedicated Accessories / Elastic Booking Statement Parser
function buildAccHeaderCols(items, hy) {
  const H = items
    .filter((i) => i.str && i.str.trim() && i.transform[5] >= hy - 14 && i.transform[5] <= hy + 10)
    .map((i) => ({ s: cleanStr(i.str).trim().toUpperCase(), x: i.transform[4], y: i.transform[5], w: i.width }))
    .sort((a, b) => a.x - b.x || b.y - a.y);

  const labelDefs = [
    { n: 'artwork', test: (s) => s === 'ARTWORK' },
    { n: 'jo', test: (s) => s === 'JO' || s === 'JO CODE' },
    { n: 'color', test: (s) => s === 'BODY' || s === 'COLOR' || s === 'BODY COLOR' },
    { n: 'brand', test: (s) => s === 'BRAND' || s === 'BRAND REF' },
    { n: 'part', test: (s) => s.includes('PARTICULAR') },
    { n: 'inhouse', test: (s) => s === 'INHOUSE' },
    { n: 'gmts', test: (s) => s === 'GMTS' },
    { n: 'allow', test: (s) => s.startsWith('ALLOWANCE') },
    { n: 'cons', test: (s) => s === 'CONS' },
    { n: 'book', test: (s) => s === 'BOOKING' },
    { n: 'price', test: (s) => s === 'PRICE' },
    { n: 'amount', test: (s) => s === 'AMOUNT' },
    { n: 'remarks', test: (s) => s === 'REMARKS' },
    { n: 'status', test: (s) => s === 'STATUS' },
  ];

  const found = [];
  for (const def of labelDefs) {
    const matches = H.filter((h) => def.test(h.s));
    if (!matches.length) continue;
    const primary = def.n === 'color' ? matches.find((m) => m.s.includes('BODY')) || matches[0] : matches[0];
    found.push({ n: def.n, x: primary.x, w: primary.w });
  }

  if (!found.some((c) => c.n === 'part') || !found.some((c) => c.n === 'book' || c.n === 'price')) {
    return null;
  }

  found.sort((a, b) => a.x - b.x);

  const enriched = found.map((c) => {
    const cluster = H.filter((h) => Math.abs(h.x - c.x) <= 22);
    const minX = cluster.length ? Math.min(...cluster.map((h) => h.x)) : c.x;
    const maxX = cluster.length ? Math.max(...cluster.map((h) => h.x + h.w)) : c.x + c.w;
    return { n: c.n, minX, maxX, mid: (minX + maxX) / 2 };
  });

  return enriched.map((c, k) => ({
    n: c.n,
    mid: c.mid,
    leftEdge: k === 0 ? -1e9 : (enriched[k - 1].mid + c.mid) / 2,
    rightEdge: k + 1 < enriched.length ? (c.mid + enriched[k + 1].mid) / 2 : 1e9,
  }));
}

function parseAccessories(pages) {
  const rows = [];
  const cur = { style: '', jo: 'N/A', order: 'N/A', po: 'N/A' };
  let job = '';
  const stated = {};
  const allText = [];
  let reachedSummary = false;

  const styleRe = /STYLE\s*[:\-]\s*(.+?)(?:\s*\|\s*JO\s*CODE\s*[:\-]\s*(\S+)|$)/i;
  const orderPoRe = /ORDER\s*(?:NO)?\s*[:\-]\s*(.+?)(?:\s*(?:\|\s*)?PO\s*(?:NO)?\s*[:\-]\s*(.+)|$)/i;
  const poOnlyRe = /^PO\s*(?:NO)?\s*[:\-]\s*(.+)$/i;

  for (const rawPageItems of pages) {
    const items = mergeChars(rawPageItems);
    const L = mkLines(items);
    L.forEach((l) => allText.push(l.t));

    for (const l of L) {
      const m = l.t.match(/JOB NO[:\s-]+([A-Za-z0-9-]+)/i);
      if (m) job = job || fix(m[1]);
    }

    if (reachedSummary) continue;

    const finLine = L.find((l) => /FINANCIAL SUMMARY BREAKDOWN/i.test(l.t));
    const finY = finLine ? finLine.y : -1e9;
    if (finLine) reachedSummary = true;

    const metaBanners = [];
    for (const l of L) {
      if (l.y <= finY) continue;
      const t = l.t;

      const sm = t.match(styleRe);
      if (sm && !/STYLE\s*\/\s*PARTICULAR/i.test(t)) {
        const rawStyle = fix(sm[1]).replace(/\|\s*$/, '').trim();
        const rawJo = sm[2] ? na(sm[2]) : null;
        if (rawStyle) {
          metaBanners.push({ y: l.y, kind: 'style', style: rawStyle, jo: rawJo });
        }
      }

      if (!/ORDER\s*&\s*PO\s*INFO/i.test(t)) {
        const om = t.match(orderPoRe);
        if (om) {
          metaBanners.push({
            y: l.y,
            kind: 'order',
            order: na(om[1]),
            po: om[2] ? na(om[2]) : null,
          });
        } else {
          const pm = t.match(poOnlyRe);
          if (pm) {
            metaBanners.push({ y: l.y, kind: 'po', po: na(pm[1]) });
          }
        }
      }
    }
    metaBanners.sort((a, b) => b.y - a.y);

    const candidateLines = L.filter((l) => l.y > finY).sort((a, b) => b.y - a.y);
    const headerYs = [];
    for (const l of candidateLines) {
      const hy = l.y;
      const bandLines = candidateLines.filter((bl) => bl.y >= hy - 14 && bl.y <= hy + 6);
      const bandTxt = bandLines.map((bl) => bl.t).join(' ').toUpperCase();
      if (bandTxt.includes('PARTICULAR') && (bandTxt.includes('BOOKING') || bandTxt.includes('PRICE') || bandTxt.includes('GMTS'))) {
        if (!headerYs.some((existingY) => Math.abs(existingY - hy) <= 18)) {
          headerYs.push(hy);
        }
      }
    }

    if (!headerYs.length) {
      for (const mb of metaBanners) {
        if (mb.kind === 'style') {
          cur.style = mb.style;
          if (mb.jo) cur.jo = mb.jo;
        }
        if (mb.kind === 'order') {
          cur.order = mb.order;
          if (mb.po) cur.po = mb.po;
        }
        if (mb.kind === 'po') {
          cur.po = mb.po;
        }
      }
      continue;
    }

    const rawItems = items
      .filter((i) => i.str && i.str.trim() && i.transform[5] > finY)
      .map((i) => ({
        s: cleanStr(i.str).trim(),
        x: i.transform[4],
        y: i.transform[5],
        w: i.width,
      }));

    let metaCursor = 0;
    for (let hIdx = 0; hIdx < headerYs.length; hIdx++) {
      const hy = headerYs[hIdx];

      while (metaCursor < metaBanners.length && metaBanners[metaCursor].y > hy - 2) {
        const mb = metaBanners[metaCursor++];
        if (mb.kind === 'style') {
          cur.style = mb.style;
          if (mb.jo) cur.jo = mb.jo;
        }
        if (mb.kind === 'order') {
          cur.order = mb.order;
          if (mb.po) cur.po = mb.po;
        }
        if (mb.kind === 'po') {
          cur.po = mb.po;
        }
      }

      const cols = buildAccHeaderCols(items, hy);
      if (!cols) continue;

      const yTop = hy - 14;
      let yBot = Math.max(hy - 75, finY + 4, 24);

      if (hIdx + 1 < headerYs.length) {
        yBot = Math.max(yBot, headerYs[hIdx + 1] + 10);
      }

      for (const l of candidateLines) {
        if (l.y >= yTop) continue;
        if (l.y < yBot) break;
        const lt = l.t;
        if (
          /PROGRAM NAME|STYLE\s*[:\-]|ORDER\s*(?:NO)?\s*[:\-]|PO\s*(?:NO)?\s*[:\-]|ARTWORK|PARTICULAR|FINANCIAL SUMMARY|https?:\/\/|mnaerp\.com|\d{1,2}\/\d{1,2}\/\d{4}|\d+\s+of\s+\d+/i.test(
            lt
          )
        ) {
          yBot = Math.max(yBot, l.y + 3);
          break;
        }
      }

      const sliceItems = rawItems.filter((i) => i.y <= yTop && i.y >= yBot);
      if (!sliceItems.length) continue;

      const statusCol = cols.find((c) => c.n === 'status');
      const statusTokens = statusCol
        ? sliceItems
            .filter((i) => {
              const cx = i.x + i.w / 2;
              return (
                cx >= statusCol.leftEdge &&
                cx < statusCol.rightEdge &&
                /^(APPROVED|PENDING|CONFIRMED|OPEN|HOLD|CANCELLED)$/i.test(i.s)
              );
            })
            .sort((a, b) => b.y - a.y)
        : [];

      const subSlices =
        statusTokens.length > 1
          ? statusTokens.map((st, k) => ({
              top: k === 0 ? yTop : (statusTokens[k - 1].y + st.y) / 2,
              bot: k + 1 < statusTokens.length ? (st.y + statusTokens[k + 1].y) / 2 : yBot,
            }))
          : [{ top: yTop, bot: yBot }];

      const assignCol = (item) => {
        const cx = item.x + item.w / 2;
        const byEdge = cols.find((c) => cx >= c.leftEdge && cx < c.rightEdge);
        if (byEdge) return byEdge.n;
        let best = cols[0];
        for (const c of cols) {
          if (Math.abs(c.mid - cx) < Math.abs(best.mid - cx)) best = c;
        }
        return best.n;
      };

      for (const sub of subSlices) {
        const subItems = sliceItems.filter((i) => i.y <= sub.top && i.y >= sub.bot);
        const f = {};
        for (const c of cols) {
          const colTokens = subItems
            .filter((i) => assignCol(i) === c.n)
            .sort((p, q) => (Math.abs(p.y - q.y) > 2.5 ? q.y - p.y : p.x - q.x));

          let joined = '';
          let prevEnd = null;
          let prevY = null;
          for (const tok of colTokens) {
            if (prevEnd !== null) {
              if (Math.abs(tok.y - prevY) > 2.5) {
                joined += joined.endsWith('-') ? '' : ' ';
              } else if (tok.x - prevEnd > 1.2) {
                joined += ' ';
              }
            }
            joined += tok.s;
            prevEnd = tok.x + tok.w;
            prevY = tok.y;
          }
          f[c.n] = fix(joined);
        }

        const joCell = f.jo ? na(f.jo) : 'N/A';
        const jo = joCell !== 'N/A' ? joCell : cur.jo;
        const color = fix(f.color || '');
        const item = fix(f.part || f.brand || '');

        const bookStr = f.book || '';
        const qMatch = bookStr.match(/([\d,]+(?:\.\d+)?)\s*([A-Za-z]+)?/);
        const priceStr = f.price || '';
        const prMatch = priceStr.match(/\$?\s*([\d,]+(?:\.\d+)?)/);
        const rateUnitMatch = priceStr.match(/\/\s*([A-Za-z]+)/);

        const qty = qMatch ? num(qMatch[1]) : 0;
        const unitStr = qMatch && qMatch[2] ? qMatch[2] : '';
        const price = prMatch ? num(prMatch[1]) : 0;
        const rateUnit = rateUnitMatch ? '/' + rateUnitMatch[1] : '';

        const base = unitStr || (rateUnit ? rateUnit.replace(/^\//, '') : 'Yds');
        const unit = rateUnit || (unitStr ? '/' + unitStr : '/Yds');

        if (item && qty > 0) {
          rows.push({
            sample: '',
            style: cur.style,
            color,
            po: cur.po,
            order: cur.order,
            jo,
            size: '',
            model: '',
            item,
            qty,
            base,
            price,
            unit,
          });
        }
      }
    }

    while (metaCursor < metaBanners.length) {
      const mb = metaBanners[metaCursor++];
      if (mb.kind === 'style') {
        cur.style = mb.style;
        if (mb.jo) cur.jo = mb.jo;
      }
      if (mb.kind === 'order') {
        cur.order = mb.order;
        if (mb.po) cur.po = mb.po;
      }
      if (mb.kind === 'po') {
        cur.po = mb.po;
      }
    }
  }

  const fullTxt = allText.join(' ');
  const gtMatch = fullTxt.match(/Grand\s*Total[:\s\-\u2013]*\$?\s*([\d,]+(?:\.\d+)?)/i);
  if (gtMatch) stated.amt = num(gtMatch[1]);

  const isElastic = rows.some((r) => /elastic/i.test(r.item)) || /elastic/i.test(fullTxt);
  const commonUnit = rows[0] && rows[0].base ? rows[0].base : 'Yds';

  return {
    type: isElastic ? 'elastic' : 'accessories',
    label: isElastic ? 'Elastic / Accessories' : 'Accessories',
    job,
    rows,
    stated,
    unitLabel: commonUnit,
  };
}

// 4. Generic PDF Fallback Parser
function parseGenericPdf(pages) {
  const rows = [];
  let curStyle = '';
  let curJo = 'N/A';
  let curPo = 'N/A';
  let curOrder = 'N/A';
  let job = '';

  for (const items of pages) {
    for (const l of mkLines(items)) {
      const t = l.t;
      let m;
      if ((m = t.match(/JOB NO[:\s-]+([A-Za-z0-9-]+)/i))) job = job || fix(m[1]);
      if ((m = t.match(/STYLE(?:\s*NO)?[:\s-]+([^|]+)/i))) curStyle = fix(m[1]);
      if ((m = t.match(/JO(?:\s*CODE)?[:\s-]+(\S+)/i))) curJo = na(m[1]);
      if ((m = t.match(/PO(?:\s*NO)?[:\s-]+([^|]+)/i))) curPo = na(m[1]);
      if ((m = t.match(/ORDER(?:\s*NO)?[:\s-]+([^|]+)/i))) curOrder = na(m[1]);

      const rowMatch = t.match(
        /([\d,]+(?:\.\d+)?)\s+(Yds|Pcs|Cones|Mtr|Doz|Gross|Sets|Rolls)\s+\$?([\d,]+(?:\.\d+)?)\s*\/\s*([A-Za-z]+)/i
      );
      if (rowMatch) {
        const prefix = t.slice(0, rowMatch.index).trim();
        const parts = prefix.split(/\s{2,}/);
        const item = fix(parts[parts.length - 1] || prefix);
        const color = parts.length > 1 ? fix(parts[0]) : '';
        rows.push({
          sample: '',
          style: curStyle,
          color,
          po: curPo,
          order: curOrder,
          jo: curJo,
          size: '',
          model: '',
          item,
          qty: num(rowMatch[1]),
          base: rowMatch[2],
          price: num(rowMatch[3]),
          unit: '/' + rowMatch[4],
        });
      }
    }
  }
  return rows.length
    ? { type: 'accessories', label: 'Booking Statement', job, rows, stated: {}, unitLabel: rows[0].base || 'pcs' }
    : null;
}

function detect(pages) {
  const t = pages
    .map((p) => mkLines(p).map((l) => l.t).join(' '))
    .join(' ')
    .replace(/\u0000/g, '-')
    .replace(/\s+/g, ' ')
    .toUpperCase();

  if (t.includes('THREAD BOOKING STATEMENT')) return 'sewing';
  if (t.includes('MAIN SIZE LABEL') || (t.includes('OFFSET') && t.includes('BOOKING QTY') && t.includes('INHOUSE'))) {
    return 'offset';
  }
  if (
    t.includes('ACCESSORIES BOOKING STATEMENT') ||
    (t.includes('PARTICULAR') && (t.includes('BOOKING QTY') || (t.includes('BOOKING') && t.includes('PRICE'))))
  ) {
    return 'accessories';
  }
  return 'generic';
}

function parseBooking(pages) {
  const d = detect(pages);
  let res = null;
  if (d === 'sewing') res = parseSewing(pages);
  else if (d === 'offset') res = parseOffset(pages);
  else if (d === 'accessories') res = parseAccessories(pages);
  if (!res || !res.rows.length) res = parseGenericPdf(pages);
  return res;
}

// 5. Parse uploaded Excel (.xlsx, .xls) or CSV files
function parseSpreadsheet(arrayBuffer, fileName) {
  const wb = XLSX.read(arrayBuffer, { type: 'array' });
  const sheetName = wb.SheetNames[0];
  const sheet = wb.Sheets[sheetName];
  const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
  if (!aoa || !aoa.length) return null;

  const HDR_RE =
    /^(style|styleno|bodycolor|gmtscolor|color|colour|bookingqty|breakdownqty|reqqty|requiredqty|qty|quantity|gmtsqty|price|pricerate|pricepercone|rate|unitprice|particulars?|particulers|item|description|jocode|jo|pono|po|orderno|order|size|sampleno|model|base|uom|unit|keyentry\d)$/;
  const hdrScore = (r) => {
    const cells = r.map((c) => String(c ?? '').toLowerCase().replace(/[^a-z0-9]/g, '')).filter(Boolean);
    return cells.length < 3 ? 0 : cells.filter((c) => HDR_RE.test(c)).length;
  };
  let headerIdx = -1;
  let bestScore = 1;
  aoa.forEach((r, i) => {
    const s = hdrScore(r);
    if (s > bestScore) {
      bestScore = s;
      headerIdx = i;
    }
  });
  if (headerIdx === -1) headerIdx = aoa.findIndex((r) => r.filter((c) => String(c ?? '').trim() !== '').length >= 3);
  if (headerIdx === -1) return null;

  const preamble = aoa
    .slice(0, headerIdx)
    .map((r) => r.map((c) => String(c ?? '').trim()).filter(Boolean).join(' '))
    .join(' | ');
  const jobM = preamble.match(/JOB\s*:?\s*([A-Za-z0-9&\-]+)/i);
  const stM = preamble.match(/sewing\s*thread\s*(\d+\/\d+)?[,\s]*(\d[\d,]*)\s*m(?:tr|trs|eters?)?\b/i);
  const defaultItem = stM
    ? fix('Sewing Thread ' + (stM[1] || '') + ' ' + stM[2].replace(/,/g, '') + ' MTR')
    : /sewing\s*thread/i.test(preamble)
    ? 'Sewing Thread'
    : '';

  const rawHeaders = aoa[headerIdx].map((h) => String(h ?? '').trim());
  const normHeaders = rawHeaders.map((h) => h.toLowerCase().replace(/[^a-z0-9]/g, ''));
  const isErpTemplate = normHeaders.includes('keyentry1') || normHeaders.includes('sampleno');

  const findCol = (patterns) => {
    for (const p of patterns) {
      const idx = normHeaders.findIndex((h) => h === p || h.includes(p));
      if (idx !== -1) return idx;
    }
    return -1;
  };

  let idxMap;
  if (isErpTemplate) {
    const priceIndices = normHeaders.reduce((acc, h, i) => (h === 'price' ? [...acc, i] : acc), []);
    idxMap = {
      sample: findCol(['sampleno', 'sample']),
      style: findCol(['keyentry1', 'style']),
      color: findCol(['keyentry2', 'color']),
      po: findCol(['keyentry3', 'po']),
      order: findCol(['keyentry4', 'order']),
      jo: findCol(['keyentry5', 'jo']),
      size: findCol(['size']),
      model: findCol(['keyentry6', 'keyentry7', 'model']),
      item: findCol(['keyentry9', 'item', 'particulars']),
      qty: findCol(['breakdownqty', 'bookingqty', 'qty']),
      base: findCol(['base']),
      price: priceIndices[0] ?? findCol(['price', 'rate']),
      unit: priceIndices[1] ?? findCol(['unit']),
    };
  } else {
    idxMap = {
      sample: findCol(['sampleno', 'sample']),
      style: findCol(['style', 'styleno']),
      color: findCol(['bodycolor', 'color', 'colour']),
      po: findCol(['pono', 'po']),
      order: findCol(['orderno', 'order']),
      jo: findCol(['jocode', 'jo']),
      size: findCol(['size']),
      model: findCol(['model', 'keyentry6', 'keyentry7']),
      item: findCol(['particulars', 'particulers', 'item', 'description', 'material']),
      qty: findCol(['bookingqty', 'breakdownqty', 'reqqty', 'requiredqty', 'qty', 'quantity']),
      base: findCol(['base', 'uom']),
      price: findCol(['pricerate', 'pricepercone', 'price', 'rate', 'unitprice']),
      unit: findCol(['unit', 'priceunit']),
    };
  }

  const parsedRows = [];
  const perCone = normHeaders.some((h) => h.includes('percone'));
  const stated = {};
  const totIdx = normHeaders.findIndex((h) => h === 'totalprice' || h === 'amount');
  let lastStyle = '';

  for (let r = headerIdx + 1; r < aoa.length; r++) {
    const row = aoa[r];
    if (!row || row.every((c) => String(c ?? '').trim() === '')) continue;

    const getVal = (idx) => (idx >= 0 && row[idx] != null ? fix(row[idx]) : '');
    const rawQty = getVal(idxMap.qty);
    const rawPrice = getVal(idxMap.price);
    let style = getVal(idxMap.style);
    const item = getVal(idxMap.item) || defaultItem;
    const color = getVal(idxMap.color);

    const firstCell = fix(row[0]);
    if (
      /^(grand\s*)?total/i.test(firstCell) ||
      /^(grand\s*)?total/i.test(style) ||
      /^(grand\s*)?total/i.test(getVal(idxMap.item))
    ) {
      const tq = num(rawQty);
      const ta = totIdx >= 0 ? num(row[totIdx]) : 0;
      if (tq) stated.qty = tq;
      if (ta) stated.amt = ta;
      continue;
    }
    if (!style && !item && !color && !rawQty) continue;
    if (!/\d/.test(rawQty)) continue;
    if (style) lastStyle = style;
    else style = lastStyle;

    const qMatch = rawQty.match(/([\d,]+(?:\.\d+)?)\s*([A-Za-z]+)?/);
    const pMatch = rawPrice.match(/([\d,]+(?:\.\d+)?)\s*(?:\/\s*([A-Za-z]+))?/);

    const qtyVal = qMatch ? num(qMatch[1]) : '';
    const priceVal = pMatch ? num(pMatch[1]) : '';
    const baseVal =
      getVal(idxMap.base) ||
      (qMatch && qMatch[2]) ||
      (pMatch && pMatch[2]) ||
      (perCone || /sewing\s*thread/i.test(item) ? 'cone' : 'Yds');
    let unitVal = getVal(idxMap.unit) || (pMatch && pMatch[2] ? '/' + pMatch[2] : '/' + baseVal);
    if (unitVal && !unitVal.startsWith('/')) unitVal = '/' + unitVal;

    let rawSize = getVal(idxMap.size);
    let rawModel = getVal(idxMap.model);
    if (rawSize && /^\d+$/.test(rawSize) && !rawModel) {
      rawModel = rawSize;
      rawSize = '';
    }

    parsedRows.push({
      sample: getVal(idxMap.sample),
      style,
      color,
      po: na(getVal(idxMap.po)),
      order: na(getVal(idxMap.order)),
      jo: na(getVal(idxMap.jo)),
      size: rawSize,
      model: rawModel,
      item,
      qty: qtyVal,
      base: baseVal,
      price: priceVal,
      unit: unitVal,
    });
  }

  const commonUnit = parsedRows[0] && parsedRows[0].base ? parsedRows[0].base : 'pcs';
  const isSewingSheet = parsedRows.length && parsedRows.every((x) => /sewing\s*thread/i.test(x.item));
  return {
    type: isSewingSheet ? 'sewing' : 'excel',
    label: (isSewingSheet ? 'Sewing thread (Excel)' : 'Excel / CSV') + ' (' + fileName.replace(/\.[^.]+$/, '') + ')',
    job: jobM ? fix(jobM[1]) : '',
    rows: parsedRows,
    stated,
    unitLabel: commonUnit,
  };
}

// ===== Table & ERP Export Constants =====
const DEFAULT_COLS = [
  ['sample', 'Sample No', 130, 0, 'SampleNo', false],
  ['style', 'Style', 145, 0, 'KeyEntry1', false],
  ['color', 'Color', 135, 0, 'KeyEntry2', false],
  ['po', 'PO', 95, 0, 'KeyEntry3', false],
  ['order', 'Order No', 105, 0, 'KeyEntry4', false],
  ['jo', 'JO', 95, 0, 'KeyEntry5', false],
  ['size', 'Size', 95, 0, 'KeyEntry6 · Fixed', true],
  ['model', 'Model', 95, 1, 'KeyEntry7', false],
  ['item', 'Description', 300, 0, 'KeyEntry9', false],
  ['qty', 'Qty', 110, 1, 'BreakDownQTY', false],
  ['base', 'Base', 80, 0, 'Base', false],
  ['price', 'Price', 100, 1, 'Price', false],
  ['unit', 'Unit', 80, 0, 'Price Unit', false],
].map(([k, l, w, n, ke, fixed]) => ({ k, l, w, n, ke, fixed }));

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

const ERP_SLOT_BY_KEY = {
  sample: 9,
  style: 10,
  color: 11,
  po: 12,
  order: 13,
  jo: 14,
  size: 15,
  model: 16,
  item: 18,
  qty: 19,
  base: 20,
  price: 21,
  unit: 22,
};

const ELA = /^\s*(.+?)\s+COLOR\s+(\d+(?:\.\d+)?)\s*CM\b/i;

const money = (r) => (+r.qty || 0) * (+r.price || 0) / (/DZ/i.test(r.unit) ? 12 : 1);
const fm = (n) => n.toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fq = (n) => (Number.isInteger(n) ? n.toLocaleString('en-US') : fm(n));
const descOf = (g) => (g.kind === 'ela' ? `Elastic ${g.w} cm` + (g.dnr ? ` ${g.dnr} Dnr` : '') : g.label);
const effPrice = (g) => g.override ?? g.buyer ?? '';
const nn = (v) => (v === '' || v == null ? null : isNaN(+v) ? v : +v);

export default function MaBookingStatementTool() {
  const fileInputRef = useRef(null);
  const toastTimerRef = useRef(null);
  const rowIdCounter = useRef(1);

  const [fileNameDisplay, setFileNameDisplay] = useState('');
  const [isDraggingFile, setIsDraggingFile] = useState(false);
  const [statusMsg, setStatusMsg] = useState({ text: '', type: '' });
  const [exportMsg, setExportMsg] = useState({ text: '', type: '' });

  const [meta, setMeta] = useState(null); // { type, label, job, stated, unitLabel }
  const [rows, setRows] = useState([]);
  const [groups, setGroups] = useState([]);
  const [isEla, setIsEla] = useState(false);

  // Conversion Options
  const [useBodyColor, setUseBodyColor] = useState(false);
  const [qMode, setQMode] = useState('asis');
  const [qStep, setQStep] = useState('1');
  const [samplePrefix, setSamplePrefix] = useState('OFF');
  const [dnrAll, setDnrAll] = useState('');

  // Table Columns & Drag/Resize State
  const [cols, setCols] = useState(() => DEFAULT_COLS.map((c) => ({ ...c })));
  const [colWidths, setColWidths] = useState(() => {
    const map = {};
    DEFAULT_COLS.forEach((c) => (map[c.k] = c.w));
    return map;
  });
  const [dragColIdx, setDragColIdx] = useState(null);
  const [dragOverIdx, setDragOverIdx] = useState(null);
  const [resizingKey, setResizingKey] = useState(null);

  // Export & Undo Toast State
  const [blankRow2, setBlankRow2] = useState(true);
  const [outFileName, setOutFileName] = useState('G-offset.xlsx');
  const [warned, setWarned] = useState(false);
  const [toast, setToast] = useState({ visible: false, message: '', undoFn: null });

  const showToast = (message, undoFn) => {
    setToast({ visible: true, message, undoFn });
    if (toastTimerRef.current) clearTimeout(toastTimerRef.current);
    toastTimerRef.current = setTimeout(() => {
      setToast((prev) => ({ ...prev, visible: false }));
    }, 8000);
  };

  const computeRoundedQty = (v, mode, step) => {
    const n = +v;
    const s = +step;
    if (v === '' || v == null || !Number.isFinite(n) || mode === 'asis') return v;
    const f = mode === 'up' ? Math.ceil : mode === 'down' ? Math.floor : Math.round;
    return +(f(n / s) * s).toFixed(6);
  };

  const prepareData = (parsedResult, fromPdf) => {
    const clonedRows = parsedResult.rows.map((x) => {
      const copy = {
        ...x,
        _id: rowIdCounter.current++,
        _body: x.color,
        _q0: x.qty,
        _p0: x.price,
      };
      const m = ELA.exec(x.item || '');
      if (m && /ELASTIC/i.test(x.item)) {
        copy._our = fix(m[1]);
        copy._w = String(parseFloat(m[2]));
      }
      return copy;
    });

    const hasEla = clonedRows.some((x) => x._w);
    const map = new Map();
    const builtGroups = [];

    clonedRows.forEach((x) => {
      const baseKey = x._w ? 'E' + x._w : 'G' + x.item;
      const priceKey = x._p0 === '' || x._p0 == null ? '' : String(+x._p0);
      const key = baseKey + '|P:' + priceKey;
      let i = map.get(key);
      if (i == null) {
        i = builtGroups.length;
        map.set(key, i);
        builtGroups.push({
          kind: x._w ? 'ela' : 'gen',
          w: x._w,
          label: x.item,
          dnr: '',
          sample: x.sample || '',
          override: null,
          ps: [],
        });
      }
      builtGroups[i].ps.push(x._p0);
      x._g = i;
    });

    const isSewing =
      parsedResult.type === 'sewing' || clonedRows.some((x) => /sewing\s*thread/i.test(x.item || ''));
    const pre = hasEla ? 'ELA' : isSewing ? 'ST-' : 'OFF';

    builtGroups.forEach((g) => {
      g.buyer = g.ps.every((p) => p === g.ps[0]) ? g.ps[0] : null;
      if (fromPdf || !g.sample) g.sample = pre;
    });

    const finalRows = clonedRows.map((x) => {
      const next = { ...x };
      if (next._our != null) {
        next.color = next._our;
      }
      if (fromPdf || isSewing) {
        const g = builtGroups[next._g];
        if (g) {
          next.sample = g.sample;
          if (g.kind === 'ela') next.item = descOf(g);
          next.price = g.override ?? next._p0;
        }
      }
      return next;
    });

    setMeta({
      type: parsedResult.type,
      label: parsedResult.label,
      job: parsedResult.job,
      stated: parsedResult.stated,
      unitLabel: parsedResult.unitLabel,
    });
    setIsEla(hasEla);
    setSamplePrefix(pre);
    setUseBodyColor(false);
    setQMode('asis');
    setQStep('1');
    setDnrAll('');
    setWarned(false);
    setExportMsg({ text: '', type: '' });
    setGroups(builtGroups);
    setRows(finalRows);
  };

  const handleFileLoad = async (file) => {
    if (!file) return;
    setFileNameDisplay(file.name);
    setStatusMsg({ text: 'Reading statement...', type: '' });

    try {
      const ext = (file.name.split('.').pop() || '').toLowerCase();
      let r;
      if (['xlsx', 'xls', 'csv'].includes(ext)) {
        r = parseSpreadsheet(await file.arrayBuffer(), file.name);
        if (!r || !r.rows.length) {
          setStatusMsg({ text: 'No valid booking rows were found in this spreadsheet.', type: 'bad' });
          return;
        }
        setOutFileName(
          (r.type === 'sewing' ? 'G-Sewing' : file.name.replace(/\.[^.]+$/, '') + '-converted') + '.xlsx'
        );
      } else {
        const doc = await pdfjsLib.getDocument({ data: new Uint8Array(await file.arrayBuffer()) }).promise;
        const pages = [];
        for (let p = 1; p <= doc.numPages; p++) {
          const page = await doc.getPage(p);
          const content = await page.getTextContent();
          pages.push(content.items);
        }
        r = parseBooking(pages);
        if (!r || !r.rows.length) {
          setStatusMsg({
            text: 'No booking rows could be read from this PDF (Offset Label, Sewing Thread and Accessories/Elastic statements are supported).',
            type: 'bad',
          });
          return;
        }
        const defaultNames = {
          offset: 'G-offset.xlsx',
          sewing: 'G-Sewing.xlsx',
          elastic: 'G-Elastic.xlsx',
          accessories: 'G-Accessories.xlsx',
        };
        setOutFileName(defaultNames[r.type] || 'G-Booking.xlsx');
      }

      prepareData(r, ext === 'pdf');
      const hasEla = r.rows.some((x) => {
        const m = ELA.exec(x.item || '');
        return m && /ELASTIC/i.test(x.item);
      });
      if (hasEla && ext === 'pdf') setOutFileName('G-Elastic.xlsx');

      setStatusMsg({ text: `Loaded ${r.rows.length} rows (${r.label}) successfully.`, type: 'ok' });
    } catch (e) {
      setStatusMsg({ text: 'Could not read the file: ' + ((e && e.message) || e), type: 'bad' });
    }
  };

  // Option Handlers
  const handleToggleBodyColor = (checked) => {
    setUseBodyColor(checked);
    setRows((prev) =>
      prev.map((x) => (x._our != null ? { ...x, color: checked ? x._body : x._our } : x))
    );
  };

  const handleQtyRoundingChange = (nextMode, nextStep) => {
    setQMode(nextMode);
    setQStep(nextStep);
    setRows((prev) => prev.map((x) => ({ ...x, qty: computeRoundedQty(x._q0, nextMode, nextStep) })));
  };

  const handleSamplePrefixChange = (rawVal) => {
    const p = rawVal.toUpperCase().replace(/[^A-Z-]/g, '');
    setSamplePrefix(p);
    setGroups((prevGroups) => {
      const updatedGroups = prevGroups.map((g) => ({
        ...g,
        sample: g.sample.replace(/^[A-Za-z-]*/, p),
      }));
      setRows((prevRows) =>
        prevRows.map((x) => {
          const g = updatedGroups[x._g];
          return g ? { ...x, sample: g.sample } : x;
        })
      );
      return updatedGroups;
    });
  };

  const handleApplyDnrAll = () => {
    const d = dnrAll.trim();
    setGroups((prevGroups) => {
      const updatedGroups = prevGroups.map((g) => (g.kind === 'ela' ? { ...g, dnr: d } : g));
      setRows((prevRows) =>
        prevRows.map((x) => {
          const g = updatedGroups[x._g];
          if (!g || g.kind !== 'ela') return x;
          return { ...x, item: descOf(g) };
        })
      );
      return updatedGroups;
    });
  };

  // Group Summary Card Handlers
  const handleGroupChange = (idx, field, val) => {
    setWarned(false);
    setGroups((prevGroups) => {
      const updatedGroups = prevGroups.map((g, i) => {
        if (i !== idx) return g;
        if (field === 'sample') return { ...g, sample: val.trim() };
        if (field === 'dnr') return { ...g, dnr: val.replace(/\s*dnr\s*$/i, '').trim() };
        if (field === 'price') {
          return { ...g, override: val === '' || +val === +g.buyer ? null : val };
        }
        return g;
      });
      const targetGroup = updatedGroups[idx];
      setRows((prevRows) =>
        prevRows.map((x) => {
          if (x._g !== idx) return x;
          return {
            ...x,
            sample: targetGroup.sample,
            item: targetGroup.kind === 'ela' ? descOf(targetGroup) : x.item,
            price: targetGroup.override ?? x._p0,
          };
        })
      );
      return updatedGroups;
    });
  };

  const handleResetGroupPrice = (idx) => {
    handleGroupChange(idx, 'price', '');
  };

  // Table Row Handlers
  const handleCellChange = (rowIdx, key, val) => {
    setRows((prev) => prev.map((r, i) => (i === rowIdx ? { ...r, [key]: val } : r)));
  };

  const handleDeleteRow = (rowIdx) => {
    setRows((prev) => prev.filter((_, i) => i !== rowIdx));
  };

  const handleAddRow = () => {
    setRows((prev) => {
      const last = prev[prev.length - 1] || {};
      return [
        ...prev,
        {
          ...last,
          _id: rowIdCounter.current++,
          sample: last.sample || '',
          color: last._our != null ? (useBodyColor ? last._body : last._our) : '',
          qty: '',
          _q0: '',
          model: '',
          size: '',
        },
      ];
    });
  };

  // Column Swap, Clear, Reset & Resize Handlers
  const swapColumns = (fromIdx, toIdx) => {
    if (fromIdx === toIdx || fromIdx < 0 || toIdx < 0 || fromIdx >= cols.length || toIdx >= cols.length) return;
    const prevSnapshot = cols.map((c) => ({ ...c }));
    const nextCols = [...cols];
    const first = nextCols[fromIdx];
    const second = nextCols[toIdx];
    nextCols[fromIdx] = second;
    nextCols[toIdx] = first;
    setCols(nextCols);
    showToast(`Swapped #${fromIdx + 1} (${first.l}) ↔ #${toIdx + 1} (${second.l})`, () => {
      setCols(prevSnapshot);
    });
  };

  const handleResetColumns = () => {
    const prevSnapshot = cols.map((c) => ({ ...c }));
    const prevWidths = { ...colWidths };
    setCols(DEFAULT_COLS.map((c) => ({ ...c })));
    const resetWidths = {};
    DEFAULT_COLS.forEach((c) => (resetWidths[c.k] = c.w));
    setColWidths(resetWidths);
    showToast('Restored default column order (KeyEntry6 = Size)', () => {
      setCols(prevSnapshot);
      setColWidths(prevWidths);
    });
  };

  const handleClearColumn = (colKey, colLabel) => {
    const snapshot = rows.map((r) => ({ ...r }));
    setRows((prev) => prev.map((r) => ({ ...r, [colKey]: '' })));
    showToast(`Cleared "${colLabel}" column`, () => {
      setRows(snapshot);
    });
  };

  const startResize = (e, colKey) => {
    e.preventDefault();
    e.stopPropagation();
    const x0 = e.clientX;
    const w0 = colWidths[colKey] || 100;
    setResizingKey(colKey);

    const onMove = (ev) => {
      const nextW = Math.max(50, Math.round(w0 + ev.clientX - x0));
      setColWidths((prev) => ({ ...prev, [colKey]: nextW }));
    };

    const onUp = () => {
      setResizingKey(null);
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
      window.removeEventListener('pointercancel', onUp);
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
    window.addEventListener('pointercancel', onUp);
  };

  // KPI Metrics Calculation
  const kpiStats = useMemo(() => {
    if (!meta) return null;
    const q = rows.reduce((s, r) => s + (+r.qty || 0), 0);
    const a = rows.reduce((s, r) => s + money(r), 0);
    const q0 = rows.reduce((s, r) => s + (+r._q0 || 0), 0);
    const a0 = rows.reduce((s, r) => s + money({ qty: r._q0, price: r._p0, unit: r.unit }), 0);
    const st = meta.stated || {};
    const u = meta.unitLabel || '';

    let checkStatus = 'neutral';
    let checkTitle = 'Statement total';
    let checkValue = '—';
    let checkSub = 'not in file';

    if (st.amt != null || st.qty != null) {
      const ok =
        (st.qty == null || Math.abs(st.qty - q0) < 0.01) &&
        (st.amt == null || Math.abs(st.amt - a0) <= Math.max(0.05, st.amt * 0.001));
      checkStatus = ok ? 'good' : 'bad';
      checkTitle = 'Statement check';
      checkValue = ok ? '✓ Matches' : '≠ Differs';
      checkSub = ok
        ? 'buyer file ' + (st.amt != null ? '$' + fm(st.amt) : fq(st.qty))
        : 'statement ' + (st.amt != null ? '$' + fm(st.amt) : fq(st.qty));
    }

    return { q, a, q0, a0, u, checkStatus, checkTitle, checkValue, checkSub };
  }, [rows, meta]);

  // Excel Workbook Export
  const buildWorkbookBuffer = () => {
    const aoa = [HEAD1];
    if (blankRow2) aoa.push([]);
    const defaultKeys = DEFAULT_COLS.map((c) => c.k);

    rows.forEach((r) => {
      const a = new Array(23).fill(null);
      cols.forEach((col, visualIdx) => {
        const mappedKeyAtPos = defaultKeys[visualIdx];
        let targetSlot;
        if (col.k === 'size') {
          targetSlot = 15; // KeyEntry6 stays fixed for Size
        } else if (mappedKeyAtPos === 'size') {
          targetSlot = ERP_SLOT_BY_KEY[col.k];
        } else {
          targetSlot = ERP_SLOT_BY_KEY[mappedKeyAtPos];
        }
        if (targetSlot == null) return;
        const val = r[col.k];
        if (col.k === 'size') a[targetSlot] = val || null;
        else if (col.k === 'model' || col.k === 'qty' || col.k === 'price') a[targetSlot] = nn(val);
        else a[targetSlot] = val;
      });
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
    s1['!cols'] = [31, 20, 38, 10, 14, 20, 23, 7, 5, 12, 26, 14, 12, 13, 13, 10, 6, 6, 36, 10, 6, 10, 8].map((w) => ({
      wch: w,
    }));

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, s1, 'Sheet1');
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([HEAD2]), 'Sheet2');
    return XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
  };

  const handleDownload = () => {
    if (!rows.length) {
      setExportMsg({ text: 'No rows to download.', type: 'bad' });
      return;
    }
    const bad = groups.filter((g) => !/\d/.test(g.sample) || (g.kind === 'ela' && !g.dnr)).length;
    if (bad && !warned) {
      setWarned(true);
      setExportMsg({
        text: `${bad} item(s) still need a sample no or Dnr (highlighted). Click Download again to export anyway.`,
        type: 'bad',
      });
      return;
    }

    let name = outFileName.trim() || 'output.xlsx';
    if (!/\.xlsx$/i.test(name)) name += '.xlsx';

    try {
      const blob = new Blob([buildWorkbookBuffer()], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = name;
      document.body.appendChild(a);
      a.click();
      a.remove();
      URL.revokeObjectURL(url);
      setExportMsg({ text: `Downloaded ${name}`, type: 'ok' });
    } catch (e) {
      setExportMsg({ text: 'Download failed: ' + ((e && e.message) || e), type: 'bad' });
    }
  };

  const totalTableWidth = cols.reduce((s, c) => s + (colWidths[c.k] || c.w), 48);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased pb-28">
      <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 pt-6 space-y-6">
        {/* Hero Header Card */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4 mb-5">
            <Link
              to="/buyer/ma"
              className="inline-flex items-center gap-2 text-xs font-semibold uppercase tracking-wider text-indigo-200 hover:text-white bg-white/10 hover:bg-white/15 px-3.5 py-2 rounded-full transition"
            >
              <ArrowLeft className="w-3.5 h-3.5" />
              Back to M&amp;A Automations
            </Link>
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-xs font-medium px-3 py-1 rounded-full bg-indigo-500/25 border border-indigo-400/30 text-indigo-100">
                Auto-Detects Offset, Sewing &amp; Elastic
              </span>
              <span className="text-xs font-medium px-3 py-1 rounded-full bg-emerald-500/20 border border-emerald-400/30 text-emerald-200">
                ERP Ready
              </span>
            </div>
          </div>

          <div className="flex items-start gap-4">
            <div className="w-12 h-12 rounded-2xl bg-indigo-500/20 border border-indigo-400/30 flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-6 h-6 text-indigo-300" />
            </div>
            <div>
              <h1 className="text-2xl sm:text-3xl font-bold tracking-tight">
                Booking Statement to Excel
              </h1>
              <p className="text-slate-300 text-sm sm:text-base mt-1.5 max-w-3xl">
                Upload a buyer booking statement (PDF) or an Excel/CSV file. Everything is detected automatically;
                adjust the item summary or column mapping, then export the ERP workbook.
              </p>
            </div>
          </div>
        </div>

        {/* Upload Dropzone Card */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
          <div
            onClick={() => fileInputRef.current?.click()}
            onDragOver={(e) => {
              e.preventDefault();
              setIsDraggingFile(true);
            }}
            onDragEnter={(e) => {
              e.preventDefault();
              setIsDraggingFile(true);
            }}
            onDragLeave={() => setIsDraggingFile(false)}
            onDrop={(e) => {
              e.preventDefault();
              setIsDraggingFile(false);
              handleFileLoad(e.dataTransfer.files?.[0]);
            }}
            role="button"
            tabIndex={0}
            onKeyDown={(e) => {
              if (e.key === 'Enter' || e.key === ' ') fileInputRef.current?.click();
            }}
            className={`flex flex-wrap items-center gap-4 border-2 border-dashed rounded-2xl p-5 sm:p-6 cursor-pointer transition ${
              isDraggingFile
                ? 'border-indigo-500 bg-indigo-50/70'
                : 'border-slate-300 hover:border-indigo-400 bg-slate-50/60 hover:bg-indigo-50/30'
            }`}
          >
            <input
              ref={fileInputRef}
              type="file"
              accept=".pdf,.xlsx,.xls,.csv"
              className="hidden"
              onChange={(e) => handleFileLoad(e.target.files?.[0])}
            />
            <div className="w-12 h-12 rounded-2xl bg-indigo-600 text-white flex items-center justify-center shrink-0 shadow-sm">
              <Upload className="w-5 h-5" />
            </div>
            <div className="flex-1 min-w-[200px]">
              <p className="font-bold text-slate-900 text-base">
                {fileNameDisplay || 'Choose a booking statement'}
              </p>
              <p className="text-xs sm:text-sm text-slate-500 mt-0.5">
                {fileNameDisplay
                  ? 'Click or drop another file to replace'
                  : 'Click to browse or drag & drop your PDF, XLSX, XLS, or CSV file here'}
              </p>
            </div>
            <div className="flex items-center gap-1.5">
              <span className="font-mono text-xs font-semibold px-2.5 py-1 rounded-full bg-rose-50 text-rose-700 border border-rose-200">
                PDF
              </span>
              <span className="font-mono text-xs font-semibold px-2.5 py-1 rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200">
                XLSX
              </span>
              <span className="font-mono text-xs font-semibold px-2.5 py-1 rounded-full bg-sky-50 text-sky-700 border border-sky-200">
                CSV
              </span>
            </div>
          </div>

          {statusMsg.text && (
            <div
              className={`mt-4 px-4 py-3 rounded-xl text-sm font-medium flex items-center gap-2 border ${
                statusMsg.type === 'ok'
                  ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
                  : statusMsg.type === 'bad'
                  ? 'bg-rose-50 text-rose-800 border-rose-200'
                  : 'bg-slate-50 text-slate-700 border-slate-200'
              }`}
            >
              {statusMsg.type === 'ok' && <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />}
              {statusMsg.type === 'bad' && <AlertCircle className="w-4 h-4 text-rose-600 shrink-0" />}
              <span>{statusMsg.text}</span>
            </div>
          )}
        </div>

        {/* Parsed Workspace */}
        {meta && kpiStats && (
          <>
            {/* KPI Summary Cards */}
            <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-4">
              <div className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs flex items-start justify-between gap-3">
                <div>
                  <p className="text-xs font-bold uppercase tracking-wider text-slate-500">Job Reference</p>
                  <p className="font-mono text-xl font-bold text-slate-900 mt-1">{meta.job || '—'}</p>
                  <p className="text-xs text-slate-500 mt-1 truncate max-w-[160px]" title={meta.label}>
                    {meta.label}
                  </p>
                </div>
                <div className="w-9 h-9 rounded-xl bg-indigo-50 text-indigo-600 flex items-center justify-center shrink-0">
                  <Tag className="w-4 h-4" />
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs flex items-start justify-between gap-3">
                <div>
                  <p className="text-xs font-bold uppercase tracking-wider text-slate-500">Extracted Rows</p>
                  <p className="font-mono text-xl font-bold text-slate-900 mt-1">{rows.length}</p>
                  <p className="text-xs text-slate-500 mt-1">{groups.length} unique items</p>
                </div>
                <div className="w-9 h-9 rounded-xl bg-violet-50 text-violet-600 flex items-center justify-center shrink-0">
                  <Layers className="w-4 h-4" />
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs flex items-start justify-between gap-3">
                <div>
                  <p className="text-xs font-bold uppercase tracking-wider text-slate-500">Total Quantity</p>
                  <p className="font-mono text-xl font-bold text-slate-900 mt-1">{fq(kpiStats.q)}</p>
                  <p className="text-xs text-slate-500 mt-1">
                    {Math.abs(kpiStats.q - kpiStats.q0) > 1e-9
                      ? `buyer file ${fq(kpiStats.q0)} ${kpiStats.u}`
                      : kpiStats.u}
                  </p>
                </div>
                <div className="w-9 h-9 rounded-xl bg-sky-50 text-sky-600 flex items-center justify-center shrink-0">
                  <Package className="w-4 h-4" />
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs flex items-start justify-between gap-3">
                <div>
                  <p className="text-xs font-bold uppercase tracking-wider text-slate-500">Total Amount</p>
                  <p className="font-mono text-xl font-bold text-slate-900 mt-1">${fm(kpiStats.a)}</p>
                  <p className="text-xs text-slate-500 mt-1">
                    {Math.abs(kpiStats.a - kpiStats.a0) > 0.005
                      ? `buyer file $${fm(kpiStats.a0)}`
                      : 'at buyer rates'}
                  </p>
                </div>
                <div className="w-9 h-9 rounded-xl bg-emerald-50 text-emerald-600 flex items-center justify-center shrink-0">
                  <DollarSign className="w-4 h-4" />
                </div>
              </div>

              <div className="bg-white rounded-2xl border border-slate-200/90 p-5 shadow-xs flex items-start justify-between gap-3">
                <div>
                  <p className="text-xs font-bold uppercase tracking-wider text-slate-500">{kpiStats.checkTitle}</p>
                  <p
                    className={`font-mono text-xl font-bold mt-1 ${
                      kpiStats.checkStatus === 'good'
                        ? 'text-emerald-600'
                        : kpiStats.checkStatus === 'bad'
                        ? 'text-rose-600'
                        : 'text-slate-900'
                    }`}
                  >
                    {kpiStats.checkValue}
                  </p>
                  <p className="text-xs text-slate-500 mt-1">{kpiStats.checkSub}</p>
                </div>
                <div
                  className={`w-9 h-9 rounded-xl flex items-center justify-center shrink-0 ${
                    kpiStats.checkStatus === 'good'
                      ? 'bg-emerald-50 text-emerald-600'
                      : kpiStats.checkStatus === 'bad'
                      ? 'bg-rose-50 text-rose-600'
                      : 'bg-slate-100 text-slate-600'
                  }`}
                >
                  <Receipt className="w-4 h-4" />
                </div>
              </div>
            </div>

            {/* Conversion Options Card */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
              <div className="flex items-center gap-2.5 mb-4">
                <div className="w-8 h-8 rounded-xl bg-indigo-600 text-white flex items-center justify-center">
                  <Sliders className="w-4 h-4" />
                </div>
                <h2 className="text-base font-bold text-slate-900">Conversion Options</h2>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-4 gap-4">
                {/* Color Mapping */}
                <div className="rounded-xl bg-slate-50/80 border border-slate-200/80 p-4 flex flex-col justify-between">
                  <div>
                    <h3 className="text-xs font-bold uppercase tracking-wider text-slate-700 mb-3">
                      Color Mapping
                    </h3>
                    <label className="inline-flex items-center gap-2.5 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={useBodyColor}
                        disabled={!isEla}
                        onChange={(e) => handleToggleBodyColor(e.target.checked)}
                        className="w-4 h-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500/30 disabled:opacity-40"
                      />
                      <span className={`text-sm font-semibold ${!isEla ? 'text-slate-400' : 'text-slate-800'}`}>
                        Use body color
                      </span>
                    </label>
                  </div>
                  <p className="text-xs text-slate-500 mt-3 leading-relaxed">
                    {isEla
                      ? 'Off: our color from description (e.g. WHITE). On: buyer body color (e.g. GREY-AOP).'
                      : 'Only available for elastic booking statements.'}
                  </p>
                </div>

                {/* Quantity Rounding */}
                <div className="rounded-xl bg-slate-50/80 border border-slate-200/80 p-4 flex flex-col justify-between">
                  <div>
                    <h3 className="text-xs font-bold uppercase tracking-wider text-slate-700 mb-3">
                      Quantity Rounding
                    </h3>
                    <div className="grid grid-cols-[1fr_84px] gap-2">
                      <select
                        value={qMode}
                        onChange={(e) => handleQtyRoundingChange(e.target.value, qStep)}
                        className="rounded-xl bg-white border border-slate-200 px-2.5 py-2 text-xs font-medium text-slate-800 focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                      >
                        <option value="asis">Buyer file qty (as is)</option>
                        <option value="nearest">Round to nearest</option>
                        <option value="up">Round up</option>
                        <option value="down">Round down</option>
                      </select>
                      <select
                        value={qStep}
                        disabled={qMode === 'asis'}
                        onChange={(e) => handleQtyRoundingChange(qMode, e.target.value)}
                        className="rounded-xl bg-white border border-slate-200 px-2.5 py-2 font-mono text-xs font-semibold text-slate-800 focus:ring-2 focus:ring-indigo-500/30 focus:outline-none disabled:opacity-50"
                      >
                        <option value="1">1</option>
                        <option value="5">5</option>
                        <option value="10">10</option>
                        <option value="50">50</option>
                        <option value="100">100</option>
                      </select>
                    </div>
                  </div>
                  <p className="text-xs text-slate-500 mt-3 leading-relaxed">
                    Always calculated from the buyer&apos;s original qty.
                  </p>
                </div>

                {/* Sample Prefix */}
                <div className="rounded-xl bg-slate-50/80 border border-slate-200/80 p-4 flex flex-col justify-between">
                  <div>
                    <h3 className="text-xs font-bold uppercase tracking-wider text-slate-700 mb-3">
                      Sample Prefix
                    </h3>
                    <input
                      type="text"
                      maxLength={8}
                      value={samplePrefix}
                      onChange={(e) => handleSamplePrefixChange(e.target.value)}
                      className="w-full rounded-xl bg-white border border-slate-200 px-3 py-2 font-mono text-sm font-bold uppercase text-slate-900 focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                    />
                  </div>
                  <p className="text-xs text-slate-500 mt-3 leading-relaxed">
                    OFF = offset · ELA = elastic · ST- = sewing thread. Updates every sample no.
                  </p>
                </div>

                {/* Dnr for All Elastics */}
                {isEla && (
                  <div className="rounded-xl bg-slate-50/80 border border-slate-200/80 p-4 flex flex-col justify-between">
                    <div>
                      <h3 className="text-xs font-bold uppercase tracking-wider text-slate-700 mb-3">
                        Dnr for All Elastics
                      </h3>
                      <div className="grid grid-cols-[1fr_auto] gap-2">
                        <input
                          type="text"
                          inputMode="numeric"
                          placeholder="e.g. 750"
                          value={dnrAll}
                          onChange={(e) => setDnrAll(e.target.value)}
                          className="w-full rounded-xl bg-white border border-slate-200 px-3 py-2 font-mono text-sm text-slate-900 focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
                        />
                        <button
                          type="button"
                          onClick={handleApplyDnrAll}
                          className="px-3.5 py-2 rounded-xl bg-slate-900 hover:bg-indigo-600 text-white text-xs font-semibold transition cursor-pointer"
                        >
                          Apply
                        </button>
                      </div>
                    </div>
                    <p className="text-xs text-slate-500 mt-3 leading-relaxed">
                      Or set each width individually in the summary below.
                    </p>
                  </div>
                )}
              </div>
            </div>

            {/* Item Summary Cards */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
              <div className="flex items-center justify-between gap-2 mb-4">
                <div className="flex items-center gap-2.5">
                  <div className="w-8 h-8 rounded-xl bg-indigo-600 text-white flex items-center justify-center">
                    <LayoutGrid className="w-4 h-4" />
                  </div>
                  <h2 className="text-base font-bold text-slate-900">Item Summary</h2>
                  <span className="font-mono text-xs font-semibold px-2.5 py-0.5 rounded-full bg-indigo-50 text-indigo-700 border border-indigo-200">
                    {groups.length} unique
                  </span>
                </div>
              </div>

              <div className="flex gap-4 overflow-x-auto pb-2">
                {groups.map((g, i) => {
                  const groupRows = rows.filter((r) => r._g === i);
                  const gQty = groupRows.reduce((s, r) => s + (+r.qty || 0), 0);
                  const gAmt = groupRows.reduce((s, r) => s + money(r), 0);
                  const gUnit = groupRows[0]?.base || meta.unitLabel || '';
                  const missingSample = !/\d/.test(g.sample);
                  const missingDnr = g.kind === 'ela' && !g.dnr;

                  return (
                    <div
                      key={i}
                      className="flex-none w-72 rounded-2xl border border-slate-200 bg-slate-50/60 p-4 flex flex-col justify-between shadow-2xs"
                    >
                      <div>
                        <div className="flex items-center justify-between text-xs font-semibold text-slate-500">
                          <span className="font-mono px-2.5 py-0.5 rounded-full bg-indigo-600 text-white font-bold">
                            #{i + 1}
                          </span>
                          <span>
                            {groupRows.length} {groupRows.length === 1 ? 'row' : 'rows'}
                          </span>
                        </div>

                        <h3 className="font-bold text-slate-900 text-sm mt-3 min-h-[40px] leading-snug">
                          {descOf(g)}
                        </h3>

                        <div className="inline-block font-mono text-xs font-semibold text-indigo-700 bg-indigo-50 border border-indigo-200/70 px-2.5 py-1 rounded-lg mt-2">
                          {fq(gQty)} {gUnit} · ${fm(gAmt)}
                        </div>
                      </div>

                      <div className="space-y-3 mt-4 pt-3 border-t border-slate-200/80">
                        <div>
                          <label className="block text-xs font-semibold text-slate-600 mb-1">Sample no</label>
                          <input
                            type="text"
                            autoComplete="off"
                            value={g.sample}
                            onChange={(e) => handleGroupChange(i, 'sample', e.target.value)}
                            className={`w-full rounded-xl border px-3 py-1.5 font-mono text-xs font-semibold focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                              missingSample
                                ? 'bg-amber-50 border-amber-400 text-amber-950'
                                : 'bg-white border-slate-200 text-slate-900'
                            }`}
                          />
                        </div>

                        {g.kind === 'ela' && (
                          <div>
                            <label className="block text-xs font-semibold text-slate-600 mb-1">Dnr</label>
                            <input
                              type="text"
                              inputMode="numeric"
                              placeholder="e.g. 750"
                              value={g.dnr}
                              onChange={(e) => handleGroupChange(i, 'dnr', e.target.value)}
                              className={`w-full rounded-xl border px-3 py-1.5 font-mono text-xs font-semibold focus:outline-none focus:ring-2 focus:ring-indigo-500/30 ${
                                missingDnr
                                  ? 'bg-amber-50 border-amber-400 text-amber-950'
                                  : 'bg-white border-slate-200 text-slate-900'
                              }`}
                            />
                          </div>
                        )}

                        <div>
                          <div className="flex items-center justify-between mb-1">
                            <label className="text-xs font-semibold text-slate-600">Price</label>
                            <span
                              className={`text-[10px] font-bold px-2 py-0.5 rounded-full ${
                                g.override != null || g.buyer == null
                                  ? 'bg-amber-100 text-amber-800'
                                  : 'bg-emerald-100 text-emerald-800'
                              }`}
                            >
                              {g.override != null ? 'Edited' : g.buyer == null ? 'Mixed' : 'Buyer rate'}
                            </span>
                          </div>
                          <div className="flex gap-1.5">
                            <input
                              type="number"
                              step="any"
                              placeholder="mixed rates"
                              value={effPrice(g)}
                              onChange={(e) => handleGroupChange(i, 'price', e.target.value)}
                              className="w-full rounded-xl bg-white border border-slate-200 px-3 py-1.5 font-mono text-xs font-semibold text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                            />
                            <button
                              type="button"
                              onClick={() => handleResetGroupPrice(i)}
                              title="Back to buyer rate"
                              className="px-2.5 rounded-xl bg-white hover:bg-slate-100 border border-slate-200 text-slate-600 transition cursor-pointer"
                            >
                              <RotateCcw className="w-3.5 h-3.5" />
                            </button>
                          </div>
                        </div>
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Extracted Rows Table Card */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
              <div className="flex flex-wrap items-center justify-between gap-3 mb-4">
                <div className="flex items-center gap-2.5">
                  <div className="w-8 h-8 rounded-xl bg-emerald-600 text-white flex items-center justify-center">
                    <Table2 className="w-4 h-4" />
                  </div>
                  <h2 className="text-base font-bold text-slate-900">Extracted Rows</h2>
                  <span className="font-mono text-xs font-semibold px-2.5 py-0.5 rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200">
                    {rows.length} rows
                  </span>
                </div>

                <button
                  type="button"
                  onClick={handleResetColumns}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl bg-slate-100 hover:bg-slate-200/80 text-slate-700 text-xs font-semibold transition cursor-pointer"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  Reset Column Order
                </button>
              </div>

              <div className="flex flex-wrap items-center gap-2.5 mb-4 px-3.5 py-2.5 rounded-xl bg-slate-50 border border-slate-200/80 text-xs text-slate-600">
                <span className="inline-flex items-center gap-1 font-mono font-bold px-2.5 py-0.5 rounded-full bg-emerald-50 text-emerald-700 border border-emerald-200">
                  <Lock className="w-3 h-3" /> KeyEntry6 = Size (Fixed)
                </span>
                <span className="font-mono font-semibold px-2 py-0.5 rounded-md bg-indigo-50 text-indigo-700">
                  KeyEntry7 = Model
                </span>
                <span>
                  Drag any column header or pick a slot <b>#1–#13</b> to swap column positions before export.
                </span>
              </div>

              <div className="overflow-auto max-h-[64vh] border border-slate-200 rounded-xl">
                <table className="border-collapse table-fixed text-sm" style={{ width: `${totalTableWidth}px` }}>
                  <colgroup>
                    {cols.map((c) => (
                      <col key={c.k} style={{ width: `${colWidths[c.k] || c.w}px` }} />
                    ))}
                    <col style={{ width: '48px' }} />
                  </colgroup>
                  <thead>
                    <tr className="bg-slate-50/90 border-b border-slate-200">
                      {cols.map((c, idx) => (
                        <th
                          key={c.k}
                          draggable
                          onDragStart={(e) => {
                            if (e.target.closest('select') || e.target.closest('button')) {
                              e.preventDefault();
                              return;
                            }
                            setDragColIdx(idx);
                            e.dataTransfer.effectAllowed = 'move';
                          }}
                          onDragOver={(e) => {
                            if (dragColIdx === null) return;
                            e.preventDefault();
                            if (dragOverIdx !== idx) setDragOverIdx(idx);
                          }}
                          onDragLeave={() => {
                            if (dragOverIdx === idx) setDragOverIdx(null);
                          }}
                          onDrop={(e) => {
                            e.preventDefault();
                            if (dragColIdx !== null) {
                              swapColumns(dragColIdx, idx);
                            }
                            setDragColIdx(null);
                            setDragOverIdx(null);
                          }}
                          onDragEnd={() => {
                            setDragColIdx(null);
                            setDragOverIdx(null);
                          }}
                          className={`sticky top-0 z-10 relative select-none px-2.5 py-2 text-left border-r border-slate-200 transition ${
                            c.fixed ? 'bg-emerald-50/70' : 'bg-slate-50/95'
                          } ${dragColIdx === idx ? 'opacity-45' : ''} ${
                            dragOverIdx === idx && dragColIdx !== idx ? 'ring-2 ring-inset ring-indigo-500 bg-indigo-50' : ''
                          }`}
                        >
                          <div className="flex flex-col gap-1.5">
                            <div className="flex items-center justify-between gap-1">
                              <span className="inline-flex items-center gap-1 text-xs font-bold uppercase tracking-wider text-slate-700 truncate">
                                <GripVertical className="w-3 h-3 text-slate-400 cursor-grab shrink-0" />
                                {c.l}
                              </span>
                              <button
                                type="button"
                                onClick={() => handleClearColumn(c.k, c.l)}
                                title={`Clear every ${c.l} cell`}
                                className="p-0.5 rounded text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer"
                              >
                                <X className="w-3.5 h-3.5" />
                              </button>
                            </div>

                            <div className="flex items-center justify-between gap-1">
                              <span
                                className={`font-mono text-[10px] font-bold px-1.5 py-0.5 rounded ${
                                  c.fixed
                                    ? 'bg-emerald-100 text-emerald-800 border border-emerald-200'
                                    : 'bg-indigo-50 text-indigo-700'
                                }`}
                              >
                                {c.fixed ? `🔒 ${c.ke}` : c.ke}
                              </span>

                              <select
                                value={idx}
                                onChange={(e) => swapColumns(idx, +e.target.value)}
                                title={`Swap column ${idx + 1} (${c.l}) with another column position`}
                                className="font-mono text-[10px] font-bold px-1 py-0.5 rounded border border-slate-300 bg-white text-slate-700 cursor-pointer focus:outline-none focus:ring-1 focus:ring-indigo-500"
                              >
                                {cols.map((target, tIdx) => (
                                  <option key={target.k} value={tIdx}>
                                    #{tIdx + 1}
                                    {tIdx === idx ? '' : ` ↔ ${target.l}`}
                                  </option>
                                ))}
                              </select>
                            </div>
                          </div>

                          <div
                            onPointerDown={(e) => startResize(e, c.k)}
                            className={`absolute right-0 top-0 bottom-0 w-2 cursor-col-resize hover:bg-indigo-500/40 ${
                              resizingKey === c.k ? 'bg-indigo-600' : ''
                            }`}
                          />
                        </th>
                      ))}
                      <th className="sticky top-0 z-10 bg-slate-50/95 border-b border-slate-200" />
                    </tr>
                  </thead>

                  <tbody className="divide-y divide-slate-100 bg-white">
                    {rows.map((r, rIdx) => (
                      <tr key={r._id || rIdx} className="hover:bg-indigo-50/40 transition-colors">
                        {cols.map((c) => (
                          <td key={c.k} className="border-r border-slate-100 p-0">
                            <input
                              type="text"
                              value={r[c.k] ?? ''}
                              onChange={(e) => handleCellChange(rIdx, c.k, e.target.value)}
                              className={`w-full px-2.5 py-2 bg-transparent text-slate-900 text-xs focus:bg-white focus:outline-none focus:ring-2 focus:ring-inset focus:ring-indigo-500 ${
                                c.n ? 'text-right font-mono' : ''
                              }`}
                            />
                          </td>
                        ))}
                        <td className="text-center p-0">
                          <button
                            type="button"
                            onClick={() => handleDeleteRow(rIdx)}
                            title="Remove row"
                            className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition cursor-pointer"
                          >
                            <Trash2 className="w-3.5 h-3.5 mx-auto" />
                          </button>
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>

              <div className="mt-4">
                <button
                  type="button"
                  onClick={handleAddRow}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200/80 text-xs font-semibold transition cursor-pointer"
                >
                  <Plus className="w-3.5 h-3.5" />
                  Add row
                </button>
              </div>
            </div>
          </>
        )}
      </div>

      {/* Floating Export Dock */}
      {meta && (
        <div className="fixed bottom-0 left-0 right-0 z-20 bg-white/95 backdrop-blur-md border-t border-slate-200 px-4 sm:px-6 py-3 shadow-lg">
          <div className="max-w-7xl mx-auto flex flex-wrap items-center justify-between gap-3">
            <label className="inline-flex items-center gap-2 cursor-pointer select-none">
              <input
                type="checkbox"
                checked={blankRow2}
                onChange={(e) => setBlankRow2(e.target.checked)}
                className="w-4 h-4 rounded border-slate-300 text-indigo-600 focus:ring-indigo-500/30"
              />
              <span className="text-xs sm:text-sm font-medium text-slate-700">Leave row 2 blank</span>
            </label>

            <div className="flex flex-wrap items-center gap-3 ml-auto">
              {exportMsg.text && (
                <span
                  className={`text-xs font-semibold ${
                    exportMsg.type === 'ok'
                      ? 'text-emerald-700'
                      : exportMsg.type === 'bad'
                      ? 'text-rose-700'
                      : 'text-slate-600'
                  }`}
                >
                  {exportMsg.text}
                </span>
              )}

              <input
                type="text"
                aria-label="Output file name"
                value={outFileName}
                onChange={(e) => setOutFileName(e.target.value)}
                className="w-48 sm:w-56 rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 font-mono text-xs font-semibold text-slate-900 focus:bg-white focus:ring-2 focus:ring-indigo-500/30 focus:outline-none"
              />

              <button
                type="button"
                onClick={handleDownload}
                className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-700 text-white text-sm font-semibold shadow-sm transition cursor-pointer"
              >
                <Download className="w-4 h-4" />
                Download Excel
              </button>
            </div>
          </div>
        </div>
      )}

      {/* Undo Toast */}
      {toast.visible && (
        <div className="fixed bottom-20 left-1/2 -translate-x-1/2 z-30 flex items-center gap-3 bg-slate-900 text-white px-4 py-2.5 rounded-2xl shadow-xl border border-slate-700 text-xs font-medium">
          <span>{toast.message}</span>
          {toast.undoFn && (
            <button
              type="button"
              onClick={() => {
                toast.undoFn();
                setToast((prev) => ({ ...prev, visible: false }));
              }}
              className="px-2.5 py-1 rounded-lg bg-indigo-600 hover:bg-indigo-500 text-white font-semibold transition cursor-pointer"
            >
              Undo
            </button>
          )}
        </div>
      )}
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/ma-booking-statement'],
};