import React, { useState, useRef, useMemo, useEffect } from 'react';
import { Link } from 'react-router-dom';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Plus,
  Trash2,
  Sparkles,
  GraduationCap,
  SlidersHorizontal,
  Save,
  Download,
  FolderUp,
  CheckCircle2,
  AlertTriangle,
  Settings2,
} from 'lucide-react';
import * as XLSX from 'xlsx';
import * as pdfjsLib from 'pdfjs-dist';

pdfjsLib.GlobalWorkerOptions.workerSrc = `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/${pdfjsLib.version}/pdf.worker.min.js`;

const HEAD = [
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

const DEF_MASTER = [
  ['HANG TAG', 'OFF002952'],
  ['PRICE TAG', 'OFF002953'],
  ['HANG TAG/BARCODE STICKER', 'OFF002954'],
  ['HANGTAG STRING', 'OFF002955'],
  ['SIZE STICKER', 'OFF002956'],
  ['PRINTED TISSUE PAPER', 'OFF002957'],
  ['CARTON BARCODE STICKER', 'OFF002958'],
].map(([n, c], idx) => ({ id: `def_${idx}`, n, c, on: true, mode: 'auto' }));

const SZ = /^(XXXS|XXS|XS|S|M|L|XL|XXL|XXXL|2XL|3XL|4XL)$/;
const ROLES = [
  ['ignore', '—'],
  ['item', 'Item'],
  ['color', 'Color'],
  ['order', 'Order qty'],
  ['size', 'Size qty'],
  ['req', 'Required qty'],
  ['total', 'Total'],
];

const norm = (s) => String(s || '').replace(/\s+/g, ' ').trim().toUpperCase();
const colLetter = (i) => String.fromCharCode(65 + i);
const parseNum = (t) => (/^[\d,]+(\.\d+)?$/.test(t) ? parseFloat(t.replace(/,/g, '')) : null);

function indexify(g) {
  const xs = g
    .flat()
    .map((c) => c.c)
    .sort((a, b) => a - b);
  const bs = [];
  xs.forEach((x) => {
    const b = bs[bs.length - 1];
    if (b && x - b.max < 10) {
      b.max = x;
      b.s += x;
      b.n++;
    } else {
      bs.push({ max: x, s: x, n: 1 });
    }
  });
  const cs = bs.map((b) => b.s / b.n);
  return g.map((r) =>
    r.map((c) => ({
      t: c.t,
      c: cs.reduce((a, v, i) => (Math.abs(v - c.c) < Math.abs(cs[a] - c.c) ? i : a), 0),
    }))
  );
}

function parseGrid(grid, fallback) {
  let style = fallback;
  let hdr = null;
  let item = '';
  let color = '';
  const out = [];

  for (const r of grid) {
    if (!style) {
      const s = r.find((c) => /^STYLE\s*[-:]/i.test(c.t));
      if (s) style = s.t.replace(/^STYLE\s*[-:]?\s*/i, '').trim();
    }
    const di = r.find((c) => /^ITEM DESC/i.test(c.t));
    if (di) {
      hdr = r.map((c) => {
        const u = norm(c.t);
        let k = 'x';
        if (/^ITEM DESC/.test(u)) k = 'desc';
        else if (/^COLOR/.test(u)) k = 'color';
        else if (/^ORDER/.test(u)) k = 'order';
        else if (/^TOTAL/.test(u)) k = 'total';
        else if (/REQUIRED/.test(u)) k = 'req';
        else if (SZ.test(u)) k = 'size';
        return { c: c.c, k, u };
      });
      item = '';
      color = '';
      continue;
    }
    if (!hdr) continue;
    if (/^TOTAL/i.test(r[0]?.t || '') || /PREPARED BY/i.test(r[0]?.t || '')) {
      hdr = null;
      continue;
    }
    const sizes = [];
    let desc = '';
    let col = '';
    const nums = [];
    for (const c of r) {
      const h = hdr.reduce((a, b) => (Math.abs(b.c - c.c) < Math.abs(a.c - c.c) ? b : a));
      const n = parseNum(c.t);
      if (h.k === 'desc' && n === null) desc += (desc ? ' ' : '') + c.t;
      else if (h.k === 'color' && n === null) col += (col ? ' ' : '') + c.t;
      else if (n !== null && h.k === 'size') sizes.push([h.u, n]);
      else if (n !== null && h.k !== 'total' && h.k !== 'x') nums.push(n);
    }
    if (desc) item = norm(desc);
    if (col) color = norm(col);
    if (!item || (!sizes.length && !nums.length)) continue;
    out.push({
      item,
      color: color || 'ALL COLOR',
      sizes,
      req: nums.length ? nums[nums.length - 1] : 0,
    });
  }
  return {
    name: (style || 'STYLE').replace(/^STYLE\s*[-:]?\s*/i, '').trim(),
    rows: out,
  };
}

function manualParse(s, cfg) {
  const g = s.igrid || s.grid;
  const R = cfg.roles || {};
  const kw = (cfg.style || '').trim();
  const stops = (cfg.stop || '')
    .split(',')
    .map(norm)
    .filter(Boolean);
  let style = null;
  let item = '';
  let color = '';
  const out = [];
  let xs = {};

  for (const row of g) {
    const first = norm(row[0] && row[0].t);
    if (kw && !style) {
      const c = row.find((c) => norm(c.t).startsWith(norm(kw)));
      if (c) style = c.t.slice(kw.length).replace(/^\s*[-:]?\s*/, '').trim();
    }
    if (stops.some((w) => first.startsWith(w))) {
      item = '';
      color = '';
      xs = {};
      continue;
    }
    if (row.some((c) => /^ITEM DESC/i.test(c.t))) continue;
    let desc = '';
    let col = '';
    const sizes = [];
    let req = null;
    let ord = null;
    const ex = {};

    for (const c of row) {
      const ro = R[c.c];
      if (!ro || ro.role === 'ignore') continue;
      const n = parseNum(c.t);
      if (ro.role.startsWith('erp:')) {
        ex[ro.role.slice(4)] = n !== null ? n : c.t;
        continue;
      }
      if (ro.role === 'item' && n === null) desc += (desc ? ' ' : '') + c.t;
      else if (ro.role === 'color' && n === null) col += (col ? ' ' : '') + c.t;
      else if (n !== null) {
        if (ro.role === 'size') sizes.push([norm(ro.size) || colLetter(c.c), n]);
        else if (ro.role === 'req') req = n;
        else if (ro.role === 'order') ord = n;
      }
    }
    if (desc) item = norm(desc);
    if (col) color = norm(col);
    Object.assign(xs, ex);
    if (!item || (!sizes.length && req === null && ord === null)) continue;
    out.push({
      item,
      color: color || 'ALL COLOR',
      sizes,
      req: req !== null ? req : sizes.length ? sizes[0][1] : ord,
      x: { ...xs },
    });
  }
  return { name: style || s.name, rows: out };
}

function xlsxGrids(wb) {
  return wb.SheetNames.map((n) => {
    const a = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: null });
    return {
      name: n,
      grid: a.map((r) =>
        r.map((v, i) => (v === null ? null : { c: i, t: String(v).trim() })).filter((x) => x && x.t)
      ),
    };
  });
}

async function pdfGrid(buf) {
  const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
  const out = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const tc = await (await pdf.getPage(p)).getTextContent();
    const its = tc.items
      .filter((i) => i.str.trim())
      .map((i) => ({ x: i.transform[4], y: i.transform[5], w: i.width, t: i.str.trim() }))
      .sort((a, b) => b.y - a.y);
    const lines = [];
    for (const i of its) {
      const l = lines.find((l) => Math.abs(l.y - i.y) < 3);
      if (l) l.a.push(i);
      else lines.push({ y: i.y, a: [i] });
    }
    for (const l of lines) {
      const cells = [];
      for (const i of l.a.sort((a, b) => a.x - b.x)) {
        const L = cells[cells.length - 1];
        if (L && i.x - (L.x + L.w) < 5) {
          L.t += ' ' + i.t;
          L.w = i.x + i.w - L.x;
        } else {
          cells.push({ x: i.x, w: i.w, t: i.t });
        }
      }
      out.push(cells.map((c) => ({ c: c.x + c.w / 2, t: c.t })));
    }
  }
  return [{ name: '', grid: out, igrid: indexify(out), pdf: 1 }];
}

export default function EnsaClothingErpTool() {
  const fileInputRef = useRef(null);
  const trnInputRef = useRef(null);
  const refInputRef = useRef(null);
  const profImpRef = useRef(null);

  const [dragOver, setDragOver] = useState(false);
  const [statusMsg, setStatusMsg] = useState({ type: 'neutral', text: '' });
  const [trainMsg, setTrainMsg] = useState({ type: 'neutral', text: '' });

  const [rawSheets, setRawSheets] = useState([]);
  const [styleOnMap, setStyleOnMap] = useState({});

  const [cfg, setCfg] = useState({
    mode: 'auto',
    roles: {},
    style: 'STYLE',
    stop: 'TOTAL, PREPARED',
  });

  const [master, setMaster] = useState(() => {
    try {
      const saved = JSON.parse(localStorage.getItem('erpMaster') || 'null');
      if (Array.isArray(saved) && saved.length) {
        return saved.map((m, i) => ({
          id: m.id || `m_${i}_${Date.now()}`,
          n: m.n || '',
          c: m.c || '',
          on: !!m.on,
          mode: m.mode || 'auto',
          auto: m.auto,
        }));
      }
    } catch {
      // ignore storage errors
    }
    return DEF_MASTER;
  });

  const [profiles, setProfiles] = useState(() => {
    try {
      return JSON.parse(localStorage.getItem('erpProf') || '{}');
    } catch {
      return {};
    }
  });
  const [profileName, setProfileName] = useState('');
  const [selectedProfile, setSelectedProfile] = useState('');

  const [pct, setPct] = useState('5');
  const [ext, setExt] = useState('20');
  const [baseUnit, setBaseUnit] = useState('PC');
  const [priceUnit, setPriceUnit] = useState('/DZ');

  const [headerFields, setHeaderFields] = useState(() => Array(9).fill(''));
  const [cellOverrides, setCellOverrides] = useState({});

  useEffect(() => {
    try {
      localStorage.setItem('erpMaster', JSON.stringify(master));
    } catch {
      // ignore
    }
  }, [master]);

  useEffect(() => {
    try {
      localStorage.setItem('erpProf', JSON.stringify(profiles));
    } catch {
      // ignore
    }
  }, [profiles]);

  // Parse raw sheets according to current cfg
  const parsedStyles = useMemo(() => {
    const list = [];
    rawSheets.forEach((s) => {
      const r = cfg.mode === 'manual' ? manualParse(s, cfg) : parseGrid(s.grid, s.name);
      if (!r.rows.length) return;
      const item = {
        ...r,
        on: styleOnMap[r.name] !== false,
        src: s.src,
      };
      const k = list.findIndex((x) => x.name === r.name);
      if (k >= 0) list[k] = item;
      else list.push(item);
    });
    return list;
  }, [rawSheets, cfg, styleOnMap]);

  // Auto-sync unseen items into Item Master whenever parsedStyles changes
  useEffect(() => {
    if (!parsedStyles.length) return;
    setMaster((prev) => {
      const seen = new Set(prev.map((m) => norm(m.n)));
      const additions = [];
      parsedStyles.forEach((s) => {
        s.rows.forEach((r) => {
          if (!seen.has(r.item)) {
            seen.add(r.item);
            additions.push({
              id: `auto_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
              n: r.item,
              c: '',
              on: false,
              mode: 'auto',
              auto: true,
            });
          }
        });
      });
      return additions.length ? [...prev, ...additions] : prev;
    });
  }, [parsedStyles]);

  // Build ERP output rows
  const { computedRows, skippedItems } = useMemo(() => {
    const pctNum = parseFloat(pct) || 0;
    const extNum = parseFloat(ext) || 0;
    const out = [];
    const skipped = new Set();

    for (const s of parsedStyles.filter((st) => st.on)) {
      for (const m of master.filter((it) => it.on && it.c)) {
        for (const r of s.rows.filter((rw) => rw.item === norm(m.n))) {
          const mk = (size, q) => {
            const a = [...headerFields];
            while (a.length < 23) a.push('');
            a[9] = m.c;
            a[10] = s.name;
            a[11] = r.color;
            a[15] = size;
            a[18] = m.n;
            a[19] = q;
            a[20] = baseUnit;
            a[21] = 0;
            a[22] = priceUnit;
            if (r.x) {
              Object.entries(r.x).forEach(([k, v]) => {
                a[+k] = v;
              });
            }
            out.push(a);
          };
          const md = m.mode || 'auto';
          const useSz = md === 'size' || (md === 'auto' && r.sizes.length > 0);
          if (useSz) {
            r.sizes.forEach(([z, q]) => {
              if (q > 0) mk(z, q);
            });
          } else {
            const b = r.req || (r.sizes[0] ? r.sizes[0][1] : 0);
            mk('', Math.round(b * (1 + pctNum / 100) + extNum));
          }
        }
      }
      s.rows.forEach((r) => {
        if (!master.some((m) => m.on && m.c && norm(m.n) === r.item)) {
          skipped.add(r.item);
        }
      });
    }

    return { computedRows: out, skippedItems: [...skipped] };
  }, [parsedStyles, master, pct, ext, headerFields, baseUnit, priceUnit]);

  // Reset inline cell edits when base rows regenerate
  useEffect(() => {
    setCellOverrides({});
  }, [computedRows]);

  const finalRows = useMemo(() => {
    return computedRows.map((row, rIdx) => {
      const ov = cellOverrides[rIdx];
      if (!ov) return row;
      const copy = [...row];
      Object.entries(ov).forEach(([cIdx, val]) => {
        copy[Number(cIdx)] = val;
      });
      return copy;
    });
  }, [computedRows, cellOverrides]);

  const visibleCols = useMemo(() => {
    return [...Array(23).keys()].filter(
      (c) =>
        [9, 10, 11, 15, 18, 19, 20, 21, 22].includes(c) ||
        finalRows.some((r) => r[c] !== '' && r[c] != null)
    );
  }, [finalRows]);

  // Upload Buyer Files
  const handleFiles = async (fileList) => {
    const files = Array.from(fileList || []);
    if (!files.length) return;
    setStatusMsg({ type: 'neutral', text: 'পড়া হচ্ছে…' });

    const newSheets = [];
    for (const f of files) {
      try {
        const buf = await f.arrayBuffer();
        let res;
        if (/\.pdf$/i.test(f.name)) {
          res = await pdfGrid(buf);
        } else {
          res = xlsxGrids(XLSX.read(buf, { type: 'array' }));
        }
        res.forEach((s) => {
          s.src = f.name;
          if (!s.name) s.name = f.name.replace(/\.pdf$/i, '');
          newSheets.push(s);
        });
      } catch (e) {
        setStatusMsg({
          type: 'warn',
          text: `${f.name}: পড়া যায়নি (${e.message})`,
        });
        return;
      }
    }

    setRawSheets((prev) => [...prev, ...newSheets]);
    setStatusMsg({ type: 'ok', text: `${files.length}টি ফাইল লোড হয়েছে।` });
  };

  // Training from Buyer file + Target ERP Excel
  const handleTrainUpload = async (file) => {
    if (!file) return;
    if (!rawSheets.length) {
      setTrainMsg({ type: 'warn', text: 'আগে উপরে Buyer ফাইল আপলোড করুন' });
      return;
    }

    try {
      const buf = await file.arrayBuffer();
      const wb = XLSX.read(buf, { type: 'array' });
      const a = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], {
        header: 1,
        raw: true,
        defval: null,
      });

      const hi = a.findIndex((r) => r.some((v) => norm(v) === 'BREAKDOWNQTY'));
      if (hi < 0) throw new Error('BreakDownQTY header পাওয়া যায়নি');

      const ix = (n) => a[hi].findIndex((v) => norm(v) === n);
      const [iJ, iK, iL, iP, iS, iT] = [
        'SAMPLENO',
        'KEYENTRY1',
        'KEYENTRY2',
        'KEYENTRY6',
        'KEYENTRY9',
        'BREAKDOWNQTY',
      ].map(ix);

      if (iS < 0 || iJ < 0 || iT < 0) {
        throw new Error('SampleNo / KeyEntry9 / BreakDownQTY column পাওয়া যায়নি');
      }

      const outs = a
        .slice(hi + 1)
        .filter((r) => r[iT] != null && r[iS])
        .map((r) => ({
          code: String(r[iJ] || '').trim(),
          style: norm(r[iK]),
          color: norm(r[iL]),
          size: norm(r[iP]),
          item: norm(r[iS]),
          q: +r[iT],
        }));

      if (!outs.length) throw new Error('ডাটা সারি নেই');

      // 1) Update item master + mode
      const its = {};
      outs.forEach((o) => {
        its[o.item] = its[o.item] || { code: o.code, sz: false };
        if (o.size) its[o.item].sz = true;
      });

      setMaster((prev) => {
        const next = [...prev];
        Object.entries(its).forEach(([n, v]) => {
          let m = next.find((x) => norm(x.n) === n);
          if (!m) {
            m = {
              id: `trn_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
              n,
              c: '',
              on: true,
              mode: 'auto',
            };
            next.push(m);
          }
          if (v.code) m.c = v.code;
          m.on = !!m.c;
          m.mode = v.sz ? 'size' : 'qty';
        });
        return next;
      });

      // 2) Column roles by voting
      const votes = {};
      const vote = (c, r, z) => {
        const k = `${c}|${r}|${z || ''}`;
        votes[k] = (votes[k] || 0) + 1;
      };

      const colors = new Set(outs.map((o) => o.color));
      const pctNum = parseFloat(pct) || 0;
      const extNum = parseFloat(ext) || 0;

      for (const s of rawSheets) {
        for (const row of s.igrid || s.grid) {
          const txt = new Set(row.filter((c) => parseNum(c.t) === null).map((c) => norm(c.t)));
          row.forEach((c) => {
            const u = norm(c.t);
            const n = parseNum(c.t);
            if (n === null) {
              if (its[u]) vote(c.c, 'item');
              else if (colors.has(u)) vote(c.c, 'color');
              return;
            }
            outs.forEach((o) => {
              if (!txt.has(o.color)) return;
              if (o.size && o.q === n) vote(c.c, 'size', o.size);
              else if (!o.size && Math.abs(o.q - (n * (1 + pctNum / 100) + extNum)) <= 1) {
                vote(c.c, 'req');
              }
            });
          });
        }
      }

      const best = {};
      const sizeCols = new Set();
      Object.entries(votes).forEach(([k]) => {
        const [c, r] = k.split('|');
        if (r === 'size') sizeCols.add(c);
      });
      Object.entries(votes).forEach(([k, v]) => {
        const [c, r, z] = k.split('|');
        if (r === 'req' && sizeCols.has(c)) return;
        if (!best[c] || v > best[c].v) best[c] = { v, role: r, size: z };
      });

      if (!Object.keys(best).length) {
        throw new Error(
          'Buyer ফাইলের সাথে ERP Excel-এর কোনো মিল পাওয়া যায়নি (এটা কি একই ফাইলের output?)'
        );
      }

      const newRoles = {};
      Object.entries(best).forEach(([c, b]) => {
        newRoles[c] = { role: b.role, size: b.size || '' };
      });
      const updatedCfg = { ...cfg, mode: 'manual', roles: newRoles };
      setCfg(updatedCfg);

      // 3) Deduce wastage rule from qty-only rows
      const tempStyles = rawSheets.map((s) => manualParse(s, updatedCfg));
      const pairs = [];
      outs
        .filter((o) => !o.size)
        .forEach((o) => {
          const st = tempStyles.find((s) => norm(s.name) === o.style);
          const rw = st && st.rows.find((r) => r.item === o.item && r.color === o.color);
          if (rw && rw.req) pairs.push([rw.req, o.q]);
        });

      let ruleTxt = '';
      for (const p of [0.05, 0, 0.03, 0.02, 0.1, 0.07]) {
        const es = pairs.map(([R, T]) => T - R * (1 + p));
        if (es.length && es.every((x) => Math.abs(x - es[0]) < 1.01)) {
          setPct(String(p * 100));
          setExt(String(Math.round(es[0])));
          ruleTxt = ` · নিয়ম: qty × ${1 + p} + ${Math.round(es[0])}`;
          break;
        }
      }

      const rl = Object.entries(newRoles)
        .filter(([, r]) => r.role !== 'ignore')
        .map(([c, r]) => `${colLetter(+c)}=${r.role}${r.size ? ' ' + r.size : ''}`)
        .join(', ');

      setTrainMsg({
        type: 'ok',
        text: `শেখা হয়েছে: ${rl} · ${Object.keys(its).length}টি আইটেম/Code${
          ruleTxt || ' · (wastage নিয়ম মেলেনি, হাতে দিন)'
        }. সব ঠিক থাকলে Profile সেভ করুন।`,
      });
    } catch (err) {
      setTrainMsg({ type: 'warn', text: err.message });
    }
  };

  // Guess headers automatically
  const handleGuessHeaders = () => {
    if (!rawSheets.length) {
      alert('আগে ফাইল আপলোড করুন');
      return;
    }
    const s = rawSheets[0];
    const g = s.igrid || s.grid;
    const hr = g.find((r) => r.some((c) => /^ITEM DESC/i.test(c.t)));
    if (!hr) {
      alert('“ITEM DESCRIPTION” লেখা header পাওয়া যায়নি, নিজে বেছে নিন');
      return;
    }
    const guessedRoles = {};
    hr.forEach((c) => {
      const u = norm(c.t);
      let k = 'ignore';
      if (/^ITEM DESC/.test(u)) k = 'item';
      else if (/^COLOR/.test(u)) k = 'color';
      else if (/^ORDER/.test(u)) k = 'order';
      else if (/^TOTAL/.test(u)) k = 'total';
      else if (/REQUIRED/.test(u)) k = 'req';
      else if (SZ.test(u)) k = 'size';
      guessedRoles[c.c] = { role: k, size: k === 'size' ? u : '' };
    });
    setCfg((prev) => ({ ...prev, mode: 'manual', roles: guessedRoles }));
  };

  // Profile Actions
  const handleSaveProfile = () => {
    const n = profileName.trim();
    if (!n) {
      alert('Buyer / Profile-এর নাম দিন');
      return;
    }
    setProfiles((prev) => ({
      ...prev,
      [n]: {
        cfg: JSON.parse(JSON.stringify(cfg)),
        master: JSON.parse(JSON.stringify(master.filter((m) => m.c))),
        rules: { pct, ext, base: baseUnit, pu: priceUnit },
      },
    }));
    setSelectedProfile(n);
  };

  const handleSelectProfile = (name) => {
    setSelectedProfile(name);
    const p = profiles[name];
    if (!p) return;
    setCfg(JSON.parse(JSON.stringify(p.cfg)));
    setProfileName(name);

    setMaster((prev) => {
      const next = [...prev];
      (p.master || []).forEach((pm) => {
        const ex = next.find((m) => norm(m.n) === norm(pm.n));
        if (ex) Object.assign(ex, pm);
        else
          next.push({
            ...pm,
            id: pm.id || `prof_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
          });
      });
      Object.entries(p.modes || {}).forEach(([k, v]) => {
        const ex = next.find((m) => norm(m.n) === k);
        if (ex) ex.mode = v;
      });
      return next;
    });

    if (p.rules) {
      setPct(p.rules.pct ?? '5');
      setExt(p.rules.ext ?? '20');
      setBaseUnit(p.rules.base ?? 'PC');
      setPriceUnit(p.rules.pu ?? '/DZ');
    }
  };

  const handleDeleteProfile = () => {
    if (!selectedProfile) return;
    if (window.confirm(`${selectedProfile} মুছবেন?`)) {
      setProfiles((prev) => {
        const next = { ...prev };
        delete next[selectedProfile];
        return next;
      });
      setSelectedProfile('');
    }
  };

  const handleExportProfiles = () => {
    const a = document.createElement('a');
    a.href = URL.createObjectURL(
      new Blob([JSON.stringify(profiles, null, 2)], { type: 'application/json' })
    );
    a.download = 'buyer_profiles.json';
    a.click();
  };

  const handleImportProfiles = async (file) => {
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      setProfiles((prev) => ({ ...prev, ...parsed }));
    } catch {
      alert('JSON পড়া যায়নি');
    }
  };

  // Reference Excel SWITCH extractor
  const handleReferenceExcel = async (file) => {
    if (!file) return;
    try {
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
      let count = 0;
      const extracted = [];

      for (const sn of wb.SheetNames) {
        const ws = wb.Sheets[sn];
        for (const k in ws) {
          const fx = ws[k] && ws[k].f;
          if (fx && /SWITCH/i.test(fx)) {
            for (const m of fx.matchAll(/"([^"]+)"\s*,\s*"([A-Z0-9]+)"/g)) {
              extracted.push({ name: norm(m[1]), code: m[2] });
              count++;
            }
            break;
          }
        }
        if (count) break;
      }

      if (count) {
        setMaster((prev) => {
          const next = [...prev];
          extracted.forEach(({ name, code }) => {
            const ex = next.find((x) => norm(x.n) === name);
            if (ex) {
              ex.c = code;
              ex.on = true;
            } else {
              next.push({
                id: `ref_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
                n: name,
                c: code,
                on: true,
                mode: 'auto',
              });
            }
          });
          return next;
        });
        setStatusMsg({
          type: 'ok',
          text: `Reference থেকে ${count}টি Item Code আনা হয়েছে`,
        });
      } else {
        setStatusMsg({
          type: 'warn',
          text: 'এই ফাইলে SWITCH সূত্র পাওয়া যায়নি',
        });
      }
    } catch (err) {
      setStatusMsg({ type: 'warn', text: `Reference পড়া যায়নি: ${err.message}` });
    }
  };

  // Export ERP Excel
  const handleExportExcel = () => {
    if (!finalRows.length) {
      alert('এক্সপোর্ট করার মতো সারি নেই');
      return;
    }
    const ws = XLSX.utils.aoa_to_sheet([
      HEAD,
      ...finalRows.map((r) => r.map((v) => (v === '' ? null : v))),
    ]);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
    XLSX.writeFile(wb, `ERP_Import_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  // Manual Preview Grid Data
  const manualPreviewData = useMemo(() => {
    if (cfg.mode !== 'manual' || !rawSheets.length) return null;
    const s = rawSheets[0];
    const g = s.igrid || s.grid;
    const W = Math.min(26, Math.max(...g.map((r) => Math.max(-1, ...r.map((c) => c.c)))) + 1);
    const rs = g.slice(0, 45);
    return { W, rs };
  }, [cfg.mode, rawSheets]);

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased">
      <div className="max-w-[1360px] mx-auto px-4 sm:px-6 lg:px-8 py-6 sm:py-8 space-y-6">
        {/* Hero Header */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/ensa-clothing"
                className="inline-flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wider text-indigo-300 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Ensa Clothing Tools
              </Link>
              <h1 className="text-2xl sm:text-3xl font-extrabold tracking-tight">
                Ensa Clothing — ERP Excel Generator
              </h1>
              <p className="text-sm sm:text-base text-slate-300 max-w-2xl">
                Buyer-এর Accessories Booking (PDF বা Excel) আপলোড করুন → Item Code ম্যাচ হবে → ERP Excel এক্সপোর্ট।
              </p>
            </div>
            <div className="flex items-center gap-2 self-start sm:self-center bg-white/10 border border-white/15 backdrop-blur-xs px-3.5 py-2 rounded-2xl text-xs font-semibold text-indigo-100">
              <Sparkles className="w-4 h-4 text-emerald-400" />
              <span>AI Pattern Trainer &amp; Mapper</span>
            </div>
          </div>
        </div>

        {/* Section 1: Buyer File Upload */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
          <div className="flex items-center justify-between">
            <h2 className="text-base font-bold text-slate-900">১. Buyer ফাইল (PDF / Excel)</h2>
            {rawSheets.length > 0 && (
              <button
                type="button"
                onClick={() => {
                  setRawSheets([]);
                  setStyleOnMap({});
                  setStatusMsg({ type: 'neutral', text: '' });
                }}
                className="text-xs font-semibold text-rose-600 hover:text-rose-700"
              >
                ফাইল মুছে রিসেট করুন
              </button>
            )}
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
              setDragOver(true);
            }}
            onDragLeave={() => setDragOver(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragOver(false);
              handleFiles(e.dataTransfer.files);
            }}
            className={`border-2 border-dashed rounded-2xl p-7 text-center cursor-pointer transition-all ${
              dragOver
                ? 'border-indigo-600 bg-indigo-50/70'
                : 'border-indigo-300/80 bg-slate-50/70 hover:border-indigo-500 hover:bg-indigo-50/40'
            }`}
          >
            <div className="mx-auto w-11 h-11 rounded-2xl bg-indigo-100 text-indigo-600 flex items-center justify-center mb-2.5">
              <Upload className="w-5 h-5" />
            </div>
            <p className="text-sm font-bold text-slate-900">
              এখানে ড্রপ করুন বা ক্লিক করে ফাইল বাছুন (একাধিক ফাইল চলবে)
            </p>
            <p className="text-xs text-slate-500 mt-1">সমর্থিত ফরম্যাট: .pdf, .xlsx, .xls, .csv</p>
            <input
              ref={fileInputRef}
              type="file"
              multiple
              accept=".pdf,.xlsx,.xls,.csv"
              className="hidden"
              onChange={(e) => {
                handleFiles(e.target.files);
                e.target.value = '';
              }}
            />
          </div>

          {(statusMsg.text || parsedStyles.length > 0) && (
            <div className="flex flex-wrap items-center gap-2 text-xs">
              {statusMsg.text && (
                <span
                  className={`inline-flex items-center gap-1.5 font-semibold px-3 py-1.5 rounded-xl border ${
                    statusMsg.type === 'warn'
                      ? 'bg-amber-50 border-amber-200 text-amber-800'
                      : statusMsg.type === 'ok'
                      ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
                      : 'bg-slate-50 border-slate-200 text-slate-700'
                  }`}
                >
                  {statusMsg.type === 'warn' ? (
                    <AlertTriangle className="w-3.5 h-3.5" />
                  ) : (
                    <CheckCircle2 className="w-3.5 h-3.5" />
                  )}
                  {statusMsg.text}
                </span>
              )}
              {parsedStyles.length > 0 && (
                <span className="font-semibold text-emerald-700 bg-emerald-50 border border-emerald-200 px-3 py-1.5 rounded-xl">
                  {parsedStyles.length}টি style পাওয়া গেছে
                </span>
              )}
            </div>
          )}

          {parsedStyles.length > 0 && (
            <div className="flex flex-wrap gap-2 pt-1">
              {parsedStyles.map((s) => (
                <label
                  key={s.name}
                  className="inline-flex items-center gap-2 px-3 py-1.5 rounded-full border border-slate-200 bg-slate-50 text-xs font-semibold text-slate-800 cursor-pointer hover:border-indigo-400"
                >
                  <input
                    type="checkbox"
                    checked={s.on}
                    onChange={(e) =>
                      setStyleOnMap((prev) => ({ ...prev, [s.name]: e.target.checked }))
                    }
                    className="rounded text-indigo-600 focus:ring-indigo-500"
                  />
                  <span>{s.name}</span>
                  <span className="text-slate-500 font-mono">({s.rows.length} লাইন)</span>
                </label>
              ))}
            </div>
          )}
        </div>

        {/* Section 1a-0: Training */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-3">
          <div className="flex items-center gap-2">
            <GraduationCap className="w-5 h-5 text-indigo-600" />
            <h2 className="text-base font-bold text-slate-900">
              ১ক-০. Training (উদাহরণ দিয়ে শেখান)
            </h2>
          </div>
          <p className="text-xs sm:text-sm text-slate-600 leading-relaxed">
            ধাপ: (১) উপরে Buyer-এর ফাইল (PDF/Excel) আপলোড করুন। (২) ওই ফাইল থেকে বানানো ঠিক ERP Excel এখানে দিন। Tool নিজে শিখে নেবে: কোন column-এ কী, Item Code, কোন আইটেম size-wise, আর wastage নিয়ম। পরে Profile সেভ করুন।
          </p>
          <div className="flex flex-wrap items-center gap-3 pt-1">
            <button
              type="button"
              onClick={() => trnInputRef.current?.click()}
              className="inline-flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-bold bg-indigo-600 hover:bg-indigo-700 text-white transition-colors"
            >
              <GraduationCap className="w-4 h-4" />
              ERP Excel দিয়ে শেখান
            </button>
            <input
              ref={trnInputRef}
              type="file"
              accept=".xlsx,.xls"
              className="hidden"
              onChange={(e) => {
                handleTrainUpload(e.target.files?.[0]);
                e.target.value = '';
              }}
            />
            {trainMsg.text && (
              <span
                className={`text-xs font-semibold ${
                  trainMsg.type === 'warn'
                    ? 'text-amber-700'
                    : trainMsg.type === 'ok'
                    ? 'text-emerald-700'
                    : 'text-slate-600'
                }`}
              >
                {trainMsg.text}
              </span>
            )}
          </div>
        </div>

        {/* Section 1a: Column Mapping & Profiles */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
          <div className="flex items-center gap-2">
            <SlidersHorizontal className="w-5 h-5 text-indigo-600" />
            <h2 className="text-base font-bold text-slate-900">
              ১ক. Column Mapping (Buyer-এর ফরম্যাট শেখান)
            </h2>
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3 items-end">
            <label className="block text-xs font-semibold text-slate-600">
              পড়ার পদ্ধতি
              <select
                value={cfg.mode}
                onChange={(e) => setCfg((prev) => ({ ...prev, mode: e.target.value }))}
                className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              >
                <option value="auto">Auto (header দেখে নিজে বোঝে)</option>
                <option value="manual">Manual (আমি column বলে দেব)</option>
              </select>
            </label>

            <label className="block text-xs font-semibold text-slate-600">
              Style নাম কোন শব্দ দিয়ে শুরু
              <input
                type="text"
                value={cfg.style}
                onChange={(e) => setCfg((prev) => ({ ...prev, style: e.target.value }))}
                className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs font-mono font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>

            <label className="block text-xs font-semibold text-slate-600">
              যে শব্দে block শেষ (কমা দিয়ে)
              <input
                type="text"
                value={cfg.stop}
                onChange={(e) => setCfg((prev) => ({ ...prev, stop: e.target.value }))}
                className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs font-mono font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>

            <button
              type="button"
              onClick={handleGuessHeaders}
              className="px-4 py-2 rounded-xl text-xs font-bold bg-slate-900 hover:bg-indigo-600 text-white transition-colors"
            >
              Header দেখে অনুমান করো
            </button>
          </div>

          {/* Manual Column Mapper Table */}
          {cfg.mode === 'manual' && (
            <div className="pt-2">
              {!manualPreviewData ? (
                <p className="text-xs text-slate-500 italic">আগে ফাইল আপলোড করুন</p>
              ) : (
                <div className="space-y-2">
                  <div className="overflow-x-auto max-h-96 overflow-y-auto rounded-xl border border-slate-200">
                    <table className="w-full border-collapse text-xs whitespace-nowrap">
                      <thead>
                        <tr className="bg-slate-100 border-b border-slate-200">
                          <th className="sticky top-0 bg-slate-100 px-2.5 py-2 text-left font-bold text-slate-600 border-r border-slate-200">
                            #
                          </th>
                          {Array.from({ length: manualPreviewData.W }, (_, i) => {
                            const ro = cfg.roles[i] || { role: 'ignore', size: '' };
                            return (
                              <th
                                key={i}
                                className="sticky top-0 bg-slate-100 px-2 py-2 text-left font-bold text-slate-800 border-r border-slate-200 align-top"
                              >
                                <div className="font-mono text-indigo-700 mb-1">{colLetter(i)}</div>
                                <select
                                  value={ro.role}
                                  onChange={(e) => {
                                    const val = e.target.value;
                                    setCfg((prev) => ({
                                      ...prev,
                                      roles: {
                                        ...prev.roles,
                                        [i]: {
                                          role: val,
                                          size: val === 'size' ? prev.roles[i]?.size || '' : '',
                                        },
                                      },
                                    }));
                                  }}
                                  className="w-28 rounded-lg bg-white border border-slate-300 px-1.5 py-1 text-[11px] font-medium text-slate-900"
                                >
                                  {ROLES.map(([k, n]) => (
                                    <option key={k} value={k}>
                                      {n}
                                    </option>
                                  ))}
                                  <optgroup label="ERP column-এ পাঠাও">
                                    {HEAD.map((h, hi) => (
                                      <option key={`${h}_${hi}`} value={`erp:${hi}`}>
                                        → {colLetter(hi)} {h}
                                      </option>
                                    ))}
                                  </optgroup>
                                </select>
                                {ro.role === 'size' && (
                                  <input
                                    type="text"
                                    placeholder="S / M…"
                                    value={ro.size || ''}
                                    onChange={(e) => {
                                      const szVal = e.target.value;
                                      setCfg((prev) => ({
                                        ...prev,
                                        roles: {
                                          ...prev.roles,
                                          [i]: { ...prev.roles[i], size: szVal },
                                        },
                                      }));
                                    }}
                                    className="mt-1 block w-20 rounded-md bg-white border border-indigo-300 px-1.5 py-0.5 text-[11px] font-mono"
                                  />
                                )}
                              </th>
                            );
                          })}
                        </tr>
                      </thead>
                      <tbody className="divide-y divide-slate-100">
                        {manualPreviewData.rs.map((r, ri) => {
                          const cells = [];
                          r.forEach((c) => {
                            cells[c.c] = (cells[c.c] ? `${cells[c.c]} ` : '') + c.t;
                          });
                          return (
                            <tr key={ri} className="hover:bg-slate-50">
                              <td className="px-2.5 py-1.5 font-mono text-slate-400 border-r border-slate-100">
                                {ri + 1}
                              </td>
                              {Array.from({ length: manualPreviewData.W }, (_, ci) => (
                                <td
                                  key={ci}
                                  className="px-2.5 py-1.5 max-w-[160px] truncate border-r border-slate-100 text-slate-700"
                                  title={cells[ci] || ''}
                                >
                                  {cells[ci] === undefined ? '' : cells[ci]}
                                </td>
                              ))}
                            </tr>
                          );
                        })}
                      </tbody>
                    </table>
                  </div>
                  <p className="text-xs text-slate-500">
                    ফাইলের প্রথম sheet/পাতার প্রথম ৪৫ সারি দেখানো হচ্ছে। একই mapping বাকি সব sheet-এ খাটবে।
                  </p>
                </div>
              )}
            </div>
          )}

          {/* Profile Management Bar */}
          <div className="flex flex-wrap items-center gap-2 pt-3 border-t border-slate-100">
            <input
              type="text"
              placeholder="Buyer / Profile নাম"
              value={profileName}
              onChange={(e) => setProfileName(e.target.value)}
              className="w-48 rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
            />
            <button
              type="button"
              onClick={handleSaveProfile}
              className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-bold bg-indigo-600 hover:bg-indigo-700 text-white transition-colors"
            >
              <Save className="w-3.5 h-3.5" />
              Profile সেভ
            </button>

            <select
              value={selectedProfile}
              onChange={(e) => handleSelectProfile(e.target.value)}
              className="w-48 rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-xs font-semibold text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
            >
              <option value="">— সেভ করা Profile —</option>
              {Object.keys(profiles).map((k) => (
                <option key={k} value={k}>
                  {k}
                </option>
              ))}
            </select>

            <button
              type="button"
              onClick={handleDeleteProfile}
              className="px-3 py-2 rounded-xl text-xs font-semibold bg-white border border-slate-200 text-slate-600 hover:text-rose-600 hover:border-rose-200 transition-colors"
            >
              মুছুন
            </button>

            <button
              type="button"
              onClick={handleExportProfiles}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs font-semibold bg-white border border-slate-200 text-slate-700 hover:border-indigo-300 transition-colors"
            >
              <Download className="w-3.5 h-3.5" />
              Export
            </button>

            <button
              type="button"
              onClick={() => profImpRef.current?.click()}
              className="inline-flex items-center gap-1.5 px-3 py-2 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition-colors"
            >
              <FolderUp className="w-3.5 h-3.5" />
              Import
            </button>
            <input
              ref={profImpRef}
              type="file"
              accept=".json"
              className="hidden"
              onChange={(e) => {
                handleImportProfiles(e.target.files?.[0]);
                e.target.value = '';
              }}
            />
          </div>

          <p className="text-xs text-slate-500 leading-relaxed">
            Manual-এ প্রতিটি column-এর মাথায় বলে দিন সেটা Item, Color, Size qty (সাথে size-এর নাম), Required qty, Order qty নাকি Total। একবার সাজিয়ে Profile সেভ করলে পরের বার ওই Buyer-এর ফাইলে এক ক্লিকে লোড হবে। যে আইটেমে size নেই, Item Master-এ তার Mode “Qty only” দিন।
          </p>
        </div>

        {/* Section 2: Wastage & Unit Rules */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-3">
          <div className="flex items-center gap-2">
            <Settings2 className="w-5 h-5 text-indigo-600" />
            <h2 className="text-base font-bold text-slate-900">
              ২. নিয়ম (Buyer বদলালে এখানে বদলান)
            </h2>
          </div>

          <div className="grid grid-cols-2 sm:grid-cols-4 gap-4 max-w-2xl">
            <label className="block text-xs font-semibold text-slate-600">
              Wastage % (qty-only আইটেমে)
              <input
                type="number"
                step="0.1"
                value={pct}
                onChange={(e) => setPct(e.target.value)}
                className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm font-mono font-bold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>

            <label className="block text-xs font-semibold text-slate-600">
              Extra pcs যোগ
              <input
                type="number"
                value={ext}
                onChange={(e) => setExt(e.target.value)}
                className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm font-mono font-bold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>

            <label className="block text-xs font-semibold text-slate-600">
              Base unit
              <input
                type="text"
                value={baseUnit}
                onChange={(e) => setBaseUnit(e.target.value)}
                className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm font-mono font-bold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>

            <label className="block text-xs font-semibold text-slate-600">
              Price unit
              <input
                type="text"
                value={priceUnit}
                onChange={(e) => setPriceUnit(e.target.value)}
                className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm font-mono font-bold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
              />
            </label>
          </div>

          <p className="text-xs text-slate-500">
            Size-wise আইটেমের qty buyer-এর দেওয়া সংখ্যাই যায় (ইতিমধ্যে 5% সহ)। শুধু “REQUIRED QTY” আইটেমে সূত্র: qty × (1 + %) + extra।
          </p>
        </div>

        {/* Section 3: Item Master */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <h2 className="text-base font-bold text-slate-900">৩. Item Master (Item → Code)</h2>
            <div className="flex flex-wrap items-center gap-2">
              <button
                type="button"
                onClick={() => refInputRef.current?.click()}
                className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-bold bg-indigo-600 hover:bg-indigo-700 text-white transition-colors"
              >
                <FileSpreadsheet className="w-3.5 h-3.5" />
                Reference Excel (G-offset) থেকে Code আনুন
              </button>
              <input
                ref={refInputRef}
                type="file"
                accept=".xlsx,.xls"
                className="hidden"
                onChange={(e) => {
                  handleReferenceExcel(e.target.files?.[0]);
                  e.target.value = '';
                }}
              />
              <button
                type="button"
                onClick={() =>
                  setMaster((prev) => [
                    ...prev,
                    { id: `new_${Date.now()}`, n: '', c: '', on: false, mode: 'auto' },
                  ])
                }
                className="inline-flex items-center gap-1 px-3 py-2 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition-colors"
              >
                <Plus className="w-3.5 h-3.5" />
                আইটেম যোগ
              </button>
            </div>
          </div>

          <div className="overflow-x-auto max-h-80 overflow-y-auto rounded-xl border border-slate-200">
            <table className="w-full border-collapse text-xs">
              <thead>
                <tr className="bg-slate-50/95 border-b border-slate-200 text-slate-600">
                  <th className="sticky top-0 bg-slate-100/95 px-3 py-2.5 text-center font-bold w-20">
                    Export?
                  </th>
                  <th className="sticky top-0 bg-slate-100/95 px-3 py-2.5 text-left font-bold">
                    Item নাম (booking-এর মতো)
                  </th>
                  <th className="sticky top-0 bg-slate-100/95 px-3 py-2.5 text-left font-bold w-44">
                    Item Code
                  </th>
                  <th className="sticky top-0 bg-slate-100/95 px-3 py-2.5 text-left font-bold w-36">
                    Mode
                  </th>
                  <th className="sticky top-0 bg-slate-100/95 px-3 py-2.5 w-12" />
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {master.map((m, i) => (
                  <tr key={m.id || i} className="hover:bg-slate-50/70">
                    <td className="px-3 py-1.5 text-center">
                      <input
                        type="checkbox"
                        checked={m.on}
                        onChange={(e) =>
                          setMaster((prev) =>
                            prev.map((item, idx) =>
                              idx === i ? { ...item, on: e.target.checked } : item
                            )
                          )
                        }
                        className="w-4 h-4 rounded text-indigo-600 focus:ring-indigo-500 cursor-pointer"
                      />
                    </td>
                    <td className="px-2 py-1.5">
                      <input
                        type="text"
                        value={m.n}
                        onChange={(e) => {
                          const val = e.target.value;
                          setMaster((prev) =>
                            prev.map((item, idx) => (idx === i ? { ...item, n: val } : item))
                          );
                        }}
                        onBlur={(e) => {
                          const normalized = norm(e.target.value);
                          setMaster((prev) =>
                            prev.map((item, idx) =>
                              idx === i ? { ...item, n: normalized } : item
                            )
                          );
                        }}
                        className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2.5 py-1.5 font-medium text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </td>
                    <td className="px-2 py-1.5">
                      <input
                        type="text"
                        value={m.c}
                        onChange={(e) => {
                          const code = e.target.value;
                          setMaster((prev) =>
                            prev.map((item, idx) =>
                              idx === i
                                ? {
                                    ...item,
                                    c: code,
                                    on: code.trim() ? true : item.on,
                                  }
                                : item
                            )
                          );
                        }}
                        className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2.5 py-1.5 font-mono font-bold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      />
                    </td>
                    <td className="px-2 py-1.5">
                      <select
                        value={m.mode || 'auto'}
                        onChange={(e) =>
                          setMaster((prev) =>
                            prev.map((item, idx) =>
                              idx === i ? { ...item, mode: e.target.value } : item
                            )
                          )
                        }
                        className="w-full rounded-lg bg-slate-50 border border-slate-200 px-2 py-1.5 font-semibold text-slate-800 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                      >
                        <option value="auto">Auto</option>
                        <option value="size">Size-wise</option>
                        <option value="qty">Qty only</option>
                      </select>
                    </td>
                    <td className="px-2 py-1.5 text-center">
                      <button
                        type="button"
                        onClick={() =>
                          setMaster((prev) => prev.filter((_, idx) => idx !== i))
                        }
                        className="p-1.5 rounded-lg text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>

          <p className="text-xs text-slate-500">
            Code ফাঁকা বা Export অফ থাকলে সেই আইটেম বাদ যাবে (যেমন MAIN LABEL, POLYBAG)। Booking-এ নতুন আইটেম পেলে এখানে নিজে থেকে যোগ হয়।
          </p>
        </div>

        {/* Section 4: Optional Header Fields */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
          <h2 className="text-base font-bold text-slate-900">
            ৪. Header তথ্য (ঐচ্ছিক — Reference-এ ফাঁকা ছিল)
          </h2>
          <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 lg:grid-cols-5 gap-3">
            {HEAD.slice(0, 9).map((h, i) => (
              <label key={h} className="block text-xs font-semibold text-slate-600">
                {h}
                <input
                  type="text"
                  value={headerFields[i]}
                  onChange={(e) => {
                    const val = e.target.value;
                    setHeaderFields((prev) => {
                      const next = [...prev];
                      next[i] = val;
                      return next;
                    });
                  }}
                  className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-1.5 text-xs font-medium text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                />
              </label>
            ))}
          </div>
        </div>

        {/* Section 5: Live Editable Preview & Export */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
          <div className="flex flex-wrap items-center justify-between gap-3">
            <h2 className="text-base font-bold text-slate-900">
              ৫. Preview (ঘরে ক্লিক করে এডিট করা যায়)
            </h2>

            <div className="flex flex-wrap items-center gap-3">
              <span className="text-xs font-semibold text-slate-600">
                <strong className="font-mono text-slate-900">{finalRows.length}</strong> সারি
                {skippedItems.length > 0 && (
                  <span className="text-amber-700 ml-1">
                    · বাদ: {skippedItems.join(', ')}
                  </span>
                )}
              </span>

              <button
                type="button"
                onClick={handleExportExcel}
                className="inline-flex items-center gap-2 px-4 py-2.5 rounded-xl text-xs font-bold bg-emerald-600 hover:bg-emerald-700 text-white shadow-xs transition-colors"
              >
                <FileSpreadsheet className="w-4 h-4" />
                Excel এক্সপোর্ট
              </button>
            </div>
          </div>

          <div className="overflow-x-auto max-h-[460px] overflow-y-auto rounded-xl border border-slate-200">
            <table className="w-full border-collapse text-xs whitespace-nowrap">
              <thead>
                <tr className="bg-slate-50/95 border-b border-slate-200 text-slate-700">
                  {visibleCols.map((c) => (
                    <th
                      key={c}
                      className="sticky top-0 bg-slate-100/95 px-3 py-2.5 text-left font-bold border-r border-slate-200"
                    >
                      {HEAD[c]}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {finalRows.length === 0 ? (
                  <tr>
                    <td
                      colSpan={visibleCols.length}
                      className="px-4 py-8 text-center text-slate-400 font-medium"
                    >
                      কোনো সারি তৈরি হয়নি — উপরে Buyer ফাইল আপলোড করুন এবং Item Master-এ Code দিন।
                    </td>
                  </tr>
                ) : (
                  finalRows.map((row, rIdx) => (
                    <tr key={rIdx} className="hover:bg-slate-50/80">
                      {visibleCols.map((cIdx) => {
                        const isNum = cIdx === 19 || cIdx === 21;
                        return (
                          <td
                            key={cIdx}
                            className="p-1 border-r border-slate-100"
                          >
                            <input
                              type={isNum ? 'number' : 'text'}
                              step={isNum ? 'any' : undefined}
                              value={row[cIdx] ?? ''}
                              onChange={(e) => {
                                const rawVal = e.target.value;
                                const parsedVal = isNum
                                  ? rawVal === ''
                                    ? 0
                                    : Number(rawVal)
                                  : rawVal;
                                setCellOverrides((prev) => ({
                                  ...prev,
                                  [rIdx]: {
                                    ...(prev[rIdx] || {}),
                                    [cIdx]: parsedVal,
                                  },
                                }));
                              }}
                              className={`w-full min-w-[72px] px-2 py-1 rounded bg-transparent hover:bg-slate-100/70 focus:bg-white border border-transparent focus:border-indigo-500 text-slate-900 font-medium focus:outline-none ${
                                isNum || cIdx === 9 ? 'font-mono' : ''
                              } ${isNum ? 'text-right font-bold' : ''}`}
                            />
                          </td>
                        );
                      })}
                    </tr>
                  ))
                )}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/ensa-clothing-erp'],
};