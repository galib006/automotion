// import React, { useState, useEffect, useRef, useMemo } from 'react';
// import { Link } from 'react-router-dom';
// import {
//   ArrowLeft,
//   Upload,
//   FileSpreadsheet,
//   Plus,
//   Trash2,
//   SlidersHorizontal,
//   Layers,
//   CheckCircle2,
//   AlertTriangle,
//   Sparkles,
//   RotateCcw,
// } from 'lucide-react';
// import * as pdfjsLib from 'pdfjs-dist';
// import * as XLSX from 'xlsx';

// pdfjsLib.GlobalWorkerOptions.workerSrc = `https://cdnjs.cloudflare.com/ajax/libs/pdf.js/${pdfjsLib.version}/pdf.worker.min.js`;

// const H1 = [
//   'CompanyName',
//   'CustomerName',
//   'Production',
//   'BuyerName',
//   'BrandName',
//   'ProductCategoryName',
//   'ProductSubCategoryName',
//   'CustomerReferenceNo',
//   'SampleName',
//   'SampleNo',
//   'KeyEntry1',
//   'KeyEntry2',
//   'KeyEntry3',
//   'KeyEntry4',
//   'KeyEntry5',
//   'KeyEntry6',
//   'KeyEntry7',
//   'KeyEntry8',
//   'KeyEntry9',
//   'BreakDownQTY',
//   'Base',
//   'Price',
//   'Price',
// ];

// const H2 = [
//   'CompanyName',
//   'CustomerName',
//   'BuyerName',
//   'BrandName',
//   'ProductCategoryName',
//   'ProductSubCategoryName',
//   'CustomerReferenceNo',
//   'SampleName',
//   'Length',
//   'Height',
//   'Width',
//   'MesurmentUnit',
//   'KeyEntryName1',
//   'KeyEntryName2',
//   'KeyEntryName3',
//   'KeyEntryName4',
//   'KeyEntryName5',
//   'KeyEntryName6',
//   'KeyEntryName7',
//   'KeyEntryName8',
//   'KeyEntryName9',
// ];

// const FIELDS = [
//   ['sno', 'SampleNo', 9],
//   ['color', 'Colour', 11],
//   ['order', 'Order number', 13],
//   ['size', 'Size / specification', 15],
//   ['item', 'Item name', 18],
//   ['qty', 'Quantity', 19],
//   ['base', 'Base unit', 20],
//   ['price', 'Price', 21],
//   ['punit', 'Price unit', 22],
// ];

// const DEFAULT_COL_W = {
//   sno: 140,
//   color: 155,
//   order: 165,
//   size: 150,
//   item: 240,
//   qty: 105,
//   base: 95,
//   price: 105,
//   punit: 100,
// };

// const PALETTE = [
//   { bg: 'rgba(79, 70, 229, 0.08)', border: '#4f46e5', pillBg: '#eef2ff', pillText: '#3730a3' },
//   { bg: 'rgba(13, 148, 136, 0.09)', border: '#0d9488', pillBg: '#f0fdfa', pillText: '#115e59' },
//   { bg: 'rgba(217, 119, 6, 0.09)', border: '#d97706', pillBg: '#fffbeb', pillText: '#92400e' },
//   { bg: 'rgba(219, 39, 119, 0.08)', border: '#db2777', pillBg: '#fdf2f8', pillText: '#9d174d' },
//   { bg: 'rgba(2, 132, 199, 0.09)', border: '#0284c9', pillBg: '#f0f9ff', pillText: '#075985' },
//   { bg: 'rgba(124, 58, 237, 0.08)', border: '#7c3aed', pillBg: '#f5f3ff', pillText: '#5b21b6' },
//   { bg: 'rgba(22, 163, 74, 0.09)', border: '#16a34a', pillBg: '#f0fdf4', pillText: '#166534' },
//   { bg: 'rgba(234, 88, 12, 0.09)', border: '#ea580c', pillBg: '#fff7ed', pillText: '#9a3412' },
//   { bg: 'rgba(192, 38, 211, 0.08)', border: '#c026d3', pillBg: '#fdf4ff', pillText: '#86198f' },
//   { bg: 'rgba(8, 145, 178, 0.09)', border: '#0891b2', pillBg: '#ecfeff', pillText: '#155e75' },
// ];

// const colLetter = (i) => String.fromCharCode(65 + i);
// const cx = (i) => i.x + i.w / 2;

// async function extractPdfItems(buf) {
//   const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
//   const out = [];
//   for (let p = 1; p <= pdf.numPages; p++) {
//     const pg = await pdf.getPage(p);
//     const vp = pg.getViewport({ scale: 1 });
//     const tc = await pg.getTextContent();
//     for (const it of tc.items) {
//       const s = it.str.trim();
//       if (!s) continue;
//       out.push({
//         s,
//         x: it.transform[4],
//         w: it.width,
//         y: p * 10000 + (vp.height - it.transform[5]),
//       });
//     }
//   }
//   return out;
// }

// function groupLines(items) {
//   const sorted = [...items].sort((a, b) => a.y - b.y || a.x - b.x);
//   const lines = [];
//   for (const it of sorted) {
//     const l = lines[lines.length - 1];
//     if (l && Math.abs(it.y - l.y) <= 3) l.its.push(it);
//     else lines.push({ y: it.y, its: [it] });
//   }
//   for (const l of lines) {
//     l.its.sort((a, b) => a.x - b.x);
//     l.t = l.its.reduce((t, it, i) => {
//       const p = l.its[i - 1];
//       return i ? t + (it.x - (p.x + p.w) > 1.5 ? ' ' : '') + it.s : it.s;
//     }, '');
//   }
//   return lines;
// }

// function parseContractPdf(items, defaultBase, defaultPunit) {
//   const lines = groupLines(items).filter((l) => !/^Page \d+ of \d+/.test(l.t));
//   const titles = lines.filter((l) => l.its.some((i) => /^PCS?$/i.test(i.s) && i.x > 300));
//   const endY = (lines.find((l) => /^amounttot/i.test(l.t)) || { y: 1e9 }).y;
//   const rows = [];
//   const portions = [];
//   let warn = 0;

//   titles.forEach((tl, ti) => {
//     const name = (tl.t.match(/^\d*\s*(.*?)\s*PCS?\b/) || [])[1];
//     if (!name) return;
//     const order = (tl.t.match(/\b[A-Z]{2}\d{2}[A-Z]\d{5}-[A-Z]\d{2}[A-Z]\b/) || [''])[0];
//     const stop = Math.min(endY, ti + 1 < titles.length ? titles[ti + 1].y : 1e9);

//     let price = null;
//     const pcs = tl.its.find((i) => /^PCS?$/i.test(i.s));
//     const pr = items.find(
//       (i) =>
//         /^\d*\.\d+$/.test(i.s) &&
//         i.x > pcs.x + 5 &&
//         i.x < pcs.x + 45 &&
//         Math.abs(i.y - pcs.y) < 12
//     );
//     if (pr) {
//       let s = pr.s;
//       const d = items.find(
//         (i) =>
//           /^\d{1,3}$/.test(i.s) &&
//           Math.abs(cx(i) - cx(pr)) < 14 &&
//           i.y > pr.y + 3 &&
//           i.y < pr.y + 18
//       );
//       if (d) s += d.s;
//       price = parseFloat(s);
//     }

//     const am = items.find(
//       (i) =>
//         /^\d+\.\d+$/.test(i.s) &&
//         i.x >= pcs.x + 45 &&
//         i.x < pcs.x + 120 &&
//         Math.abs(i.y - pcs.y) < 12
//     );
//     const amount = am ? parseFloat(am.s) : null;

//     const sec = items.filter((i) => i.y > tl.y + 3 && i.y < stop);
//     const secLines = groupLines(sec);
//     const qtyHdrLine = secLines.find((l) => l.its.some((i) => /^quanti\s*ty$/i.test(i.s)));
//     let sizeLine = secLines.find(
//       (l) =>
//         l.its.filter((i) => /^\[[^\s\]]+\]$/.test(i.s)).length > 0 &&
//         (!qtyHdrLine || l.y < qtyHdrLine.y - 4)
//     );
//     let generic = false;
//     if (!sizeLine) {
//       sizeLine = qtyHdrLine;
//       generic = true;
//     }
//     if (!sizeLine) return;

//     const sizes = generic
//       ? sizeLine.its
//           .filter((i) => /^quanti\s*ty$/i.test(i.s))
//           .map((i) => ({ label: '', c: cx(i) }))
//       : sizeLine.its
//           .filter((i) => /^\[[^\s\]]+\]$/.test(i.s))
//           .map((i) => ({ label: i.s, c: cx(i) }));

//     const sp = sizes.length > 1 ? (sizes[sizes.length - 1].c - sizes[0].c) / (sizes.length - 1) : 65;
//     const cols = generic ? [...sizes] : [...sizes, { label: '__total', c: sizes[sizes.length - 1].c + sp }];
//     const sy = sizeLine.y;
//     const firstC = sizes[0].c;

//     const hdr = sec.filter(
//       (i) => i.y <= sy + 30 && i.x < firstC && /^(Color matching|Confirmat)/i.test(i.s)
//     );
//     const limit = hdr.length ? Math.min(...hdr.map((i) => i.x)) - 1 : firstC - 70;

//     const nums = groupLines(sec.filter((i) => i.y > sy + 3 && /^\d+$/.test(i.s) && cx(i) >= firstC - 30));
//     const totalYs = sec.filter((i) => /^total$/i.test(i.s) && i.y > sy + 10).map((i) => i.y);

//     const dataRows = nums
//       .filter((l) => !totalYs.some((y) => Math.abs(y - l.y) < 8))
//       .map((l) => {
//         const cells = {};
//         let tot = null;
//         for (const it of l.its) {
//           const col = cols.reduce((b, c) => (Math.abs(c.c - cx(it)) < Math.abs(b.c - cx(it)) ? c : b));
//           if (col.label === '__total') tot = +it.s;
//           else cells[col.label] = +it.s;
//         }
//         return { y: l.y, cells, tot, frag: [] };
//       });

//     sec
//       .filter((i) => i.y > sy + (generic ? 15 : 4) && i.x < limit && !/^(Body color|total)$/i.test(i.s))
//       .forEach((f) => {
//         if (!dataRows.length) return;
//         dataRows.reduce((b, r) => (Math.abs(r.y - f.y) < Math.abs(b.y - f.y) ? r : b)).frag.push(f);
//       });

//     const pid = 'p_' + ti;
//     for (const r of dataRows) {
//       r.frag.sort((a, b) => a.y - b.y || a.x - b.x);
//       const colHdr = generic ? sec.find((i) => /\bcolou?r\b/i.test(i.s) && i.y <= sy + 30) : null;
//       const colX = generic ? (colHdr ? colHdr.x - 1 : 1e9) : 1e9;
//       const spec = r.frag
//         .filter((f) => f.x < colX)
//         .map((f) => f.s)
//         .join(' ');
//       const color = generic
//         ? colHdr
//           ? r.frag
//               .filter((f) => f.x >= colX)
//               .map((f) => f.s)
//               .join(' ')
//           : ''
//         : r.frag.map((f) => f.s).join(' ');
//       const sum = Object.values(r.cells).reduce((a, b) => a + b, 0);
//       const bad = r.tot != null && r.tot !== sum;
//       if (bad) warn++;

//       for (const s of sizes) {
//         if (s.label in r.cells) {
//           rows.push({
//             id: `${pid}_${rows.length}_${Math.random().toString(36).slice(2, 7)}`,
//             pid,
//             ti,
//             sno: '',
//             color,
//             order,
//             size: generic ? spec : s.label,
//             item: name,
//             qty: r.cells[s.label],
//             base: defaultBase,
//             price,
//             punit: defaultPunit,
//             bad,
//             psrc: 'pdf',
//             pflag: false,
//           });
//         }
//       }
//     }

//     const mine = rows.filter((r) => r.pid === pid);
//     const q = mine.reduce((a, r) => a + r.qty, 0);
//     let psrc = 'pdf';
//     let pflag = false;
//     if (price == null && amount && q) {
//       price = +(amount / q).toFixed(5);
//       psrc = 'calc';
//     } else if (price != null && amount && q && Math.abs(price * q - amount) / amount > 0.03) {
//       pflag = true;
//     }
//     mine.forEach((r) => {
//       r.price = price;
//       r.psrc = psrc;
//       r.pflag = pflag;
//     });
//     if (mine.length) {
//       portions.push({ pid, index: portions.length + 1, origItem: name, psrc, pflag });
//     }
//   });

//   return { rows, portions, warn };
// }

// export default function HandaGOffsetTool() {
//   const fileInputRef = useRef(null);
//   const [dragOver, setDragOver] = useState(false);
//   const [status, setStatus] = useState({ type: 'neutral', text: '' });

//   const [rows, setRows] = useState([]);
//   const [portions, setPortions] = useState([]);
//   const [snoGroups, setSnoGroups] = useState([]);
//   const [warnCount, setWarnCount] = useState(0);

//   const [globalBase, setGlobalBase] = useState('PC');
//   const [globalPunit, setGlobalPunit] = useState('/DZ');
//   const [showAdvanced, setShowAdvanced] = useState(false);

//   const [colMap, setColMap] = useState(() => {
//     const initial = {};
//     FIELDS.forEach(([k, , defIdx]) => {
//       initial[k] = defIdx;
//     });
//     try {
//       const saved = JSON.parse(localStorage.getItem('gmap') || 'null');
//       if (saved) {
//         for (const k in saved) {
//           if (k in initial && Number.isInteger(saved[k]) && saved[k] >= -1 && saved[k] < 23) {
//             initial[k] = saved[k];
//           }
//         }
//       }
//     } catch {
//       // ignore storage errors
//     }
//     return initial;
//   });

//   const [skipCols, setSkipCols] = useState(() => {
//     const init = {};
//     FIELDS.forEach(([k]) => {
//       init[k] = false;
//     });
//     return init;
//   });

//   const [colWidths, setColWidths] = useState(() => {
//     const init = { ...DEFAULT_COL_W };
//     try {
//       const saved = JSON.parse(localStorage.getItem('gcolw') || 'null');
//       if (saved) {
//         for (const k in saved) {
//           if (k in init && typeof saved[k] === 'number' && saved[k] >= 54) {
//             init[k] = saved[k];
//           }
//         }
//       }
//     } catch {
//       // ignore storage errors
//     }
//     return init;
//   });

//   // Group items by price helper
//   const buildPriceGroups = (targetPortions, targetRows) => {
//     const byPrice = new Map();
//     targetPortions.forEach((p) => {
//       const r = targetRows.find((x) => x.pid === p.pid);
//       const key = r && r.price != null ? String(r.price) : 'none';
//       if (!byPrice.has(key)) byPrice.set(key, []);
//       byPrice.get(key).push(p.pid);
//     });
//     const groups = [];
//     let idx = 1;
//     byPrice.forEach((pids) => {
//       groups.push({ id: `sg_${idx++}_${Date.now()}`, sno: '', pids: [...pids] });
//     });
//     if (!groups.length) {
//       groups.push({ id: `sg_1_${Date.now()}`, sno: '', pids: [] });
//     }
//     return groups;
//   };

//   // Row color map keyed by (SampleNo + Price)
//   const colorMap = useMemo(() => {
//     const keys = [];
//     rows.forEach((r) => {
//       const sno = (r.sno || '').trim();
//       const pr = r.price !== null && r.price !== undefined && r.price !== '' ? String(r.price) : '';
//       const k = `${sno}||${pr}`;
//       if (!keys.includes(k)) keys.push(k);
//     });
//     const map = new Map();
//     keys.forEach((k, idx) => {
//       map.set(k, { pal: PALETTE[idx % PALETTE.length], idx });
//     });
//     return map;
//   }, [rows]);

//   // Duplicate column warning check
//   const duplicateMapWarning = useMemo(() => {
//     const used = {};
//     FIELDS.forEach(([k, lab]) => {
//       if (!skipCols[k] && colMap[k] >= 0) {
//         (used[colMap[k]] = used[colMap[k]] || []).push(lab);
//       }
//     });
//     const dupes = Object.values(used).filter((a) => a.length > 1);
//     return dupes.length
//       ? `Two fields share one column (${dupes.map((a) => a.join(' + ')).join('; ')}). The later one overwrites the earlier.`
//       : '';
//   }, [colMap, skipCols]);

//   // Summary metrics
//   const summaryStats = useMemo(() => {
//     const totalQty = rows.reduce((a, r) => a + (Number(r.qty) || 0), 0);
//     const uniqueItems = new Set(rows.map((r) => r.item).filter(Boolean)).size;
//     return { totalRows: rows.length, uniqueItems, totalQty };
//   }, [rows]);

//   // Handle PDF file upload
//   const handleFile = async (file) => {
//     if (!file) return;
//     setStatus({ type: 'neutral', text: `Reading ${file.name}…` });
//     try {
//       const buf = await file.arrayBuffer();
//       const items = await extractPdfItems(buf);
//       const parsed = parseContractPdf(items, globalBase, globalPunit);
//       if (!parsed.rows.length) {
//         setStatus({
//           type: 'warn',
//           text: 'No size tables found. Check this is the purchase contract PDF.',
//         });
//         setRows([]);
//         setPortions([]);
//         setSnoGroups([]);
//         return;
//       }
//       setRows(parsed.rows);
//       setPortions(parsed.portions);
//       setWarnCount(parsed.warn);
//       setSnoGroups(buildPriceGroups(parsed.portions, parsed.rows));
//       setStatus({ type: 'ok', text: `${file.name} parsed successfully.` });
//     } catch (err) {
//       setStatus({ type: 'warn', text: `Could not read this PDF: ${err.message}` });
//     }
//   };

//   // SampleNo Group handlers
//   const handleSnoCountChange = (val) => {
//     const target = Math.max(1, Math.min(50, parseInt(val, 10) || 1));
//     setSnoGroups((prev) => {
//       const next = [...prev];
//       while (next.length < target) {
//         next.push({ id: `sg_${Date.now()}_${Math.random()}`, sno: '', pids: [] });
//       }
//       const removedPids = new Set();
//       while (next.length > target) {
//         const removed = next.pop();
//         removed.pids.forEach((pid) => removedPids.add(pid));
//       }
//       if (removedPids.size) {
//         setRows((rPrev) =>
//           rPrev.map((r) => (removedPids.has(r.pid) ? { ...r, sno: '' } : r))
//         );
//       }
//       return next;
//     });
//   };

//   const handleGroupSnoInput = (groupId, newSno) => {
//     let targetPids = [];
//     setSnoGroups((prev) =>
//       prev.map((g) => {
//         if (g.id === groupId) {
//           targetPids = g.pids;
//           return { ...g, sno: newSno };
//         }
//         return g;
//       })
//     );
//     const pidSet = new Set(targetPids);
//     setRows((prev) => prev.map((r) => (pidSet.has(r.pid) ? { ...r, sno: newSno } : r)));
//   };

//   const handleRemoveGroup = (groupId) => {
//     const grp = snoGroups.find((g) => g.id === groupId);
//     if (!grp) return;
//     const pidSet = new Set(grp.pids);
//     setSnoGroups((prev) => prev.filter((g) => g.id !== groupId));
//     setRows((prev) => prev.map((r) => (pidSet.has(r.pid) ? { ...r, sno: '' } : r)));
//   };

//   const handleTogglePortionInGroup = (groupId, pid, checked) => {
//     const targetGroup = snoGroups.find((g) => g.id === groupId);
//     if (!targetGroup) return;

//     setSnoGroups((prev) =>
//       prev.map((g) => {
//         const filtered = g.pids.filter((id) => id !== pid);
//         if (g.id === groupId && checked) {
//           return { ...g, pids: [...filtered, pid] };
//         }
//         return { ...g, pids: filtered };
//       })
//     );

//     setRows((prev) =>
//       prev.map((r) => (r.pid === pid ? { ...r, sno: checked ? targetGroup.sno : '' } : r))
//     );
//   };

//   const handleSelectAllForGroup = (groupId) => {
//     const targetGroup = snoGroups.find((g) => g.id === groupId);
//     if (!targetGroup) return;
//     const allPids = portions.map((p) => p.pid);

//     setSnoGroups((prev) =>
//       prev.map((g) => (g.id === groupId ? { ...g, pids: allPids } : { ...g, pids: [] }))
//     );
//     setRows((prev) => prev.map((r) => ({ ...r, sno: targetGroup.sno })));
//   };

//   const handleSelectUnassignedForGroup = (groupId) => {
//     const targetGroup = snoGroups.find((g) => g.id === groupId);
//     if (!targetGroup) return;
//     const assignedElsewhere = new Set();
//     snoGroups.forEach((g) => {
//       if (g.id !== groupId) g.pids.forEach((id) => assignedElsewhere.add(id));
//     });
//     const toAssign = portions.filter((p) => !assignedElsewhere.has(p.pid)).map((p) => p.pid);
//     const toAssignSet = new Set(toAssign);

//     setSnoGroups((prev) =>
//       prev.map((g) => (g.id === groupId ? { ...g, pids: toAssign } : g))
//     );
//     setRows((prev) =>
//       prev.map((r) => (toAssignSet.has(r.pid) ? { ...r, sno: targetGroup.sno } : r))
//     );
//   };

//   const handleClearPicksForGroup = (groupId) => {
//     const targetGroup = snoGroups.find((g) => g.id === groupId);
//     if (!targetGroup) return;
//     const pidSet = new Set(targetGroup.pids);

//     setSnoGroups((prev) =>
//       prev.map((g) => (g.id === groupId ? { ...g, pids: [] } : g))
//     );
//     setRows((prev) => prev.map((r) => (pidSet.has(r.pid) ? { ...r, sno: '' } : r)));
//   };

//   const handleAutoGroupByPrice = () => {
//     setSnoGroups(buildPriceGroups(portions, rows));
//     setRows((prev) => prev.map((r) => ({ ...r, sno: '' })));
//   };

//   // Portion bulk edit
//   const handlePortionBulkChange = (pid, fieldKey, rawVal, isNum = false) => {
//     const val = isNum ? (rawVal === '' ? null : parseFloat(rawVal)) : rawVal;
//     setRows((prev) => prev.map((r) => (r.pid === pid ? { ...r, [fieldKey]: val } : r)));
//   };

//   // Global Base & Price Unit
//   const handleGlobalBaseChange = (val) => {
//     setGlobalBase(val);
//     setRows((prev) => prev.map((r) => ({ ...r, base: val })));
//   };

//   const handleGlobalPunitChange = (val) => {
//     setGlobalPunit(val);
//     setRows((prev) => prev.map((r) => ({ ...r, punit: val })));
//   };

//   // Column actions
//   const handleClearColumn = (key) => {
//     setRows((prev) =>
//       prev.map((r) => ({
//         ...r,
//         [key]: key === 'qty' || key === 'price' ? null : '',
//       }))
//     );
//     if (key === 'base') setGlobalBase('');
//     if (key === 'punit') setGlobalPunit('');
//     if (key === 'sno') {
//       setSnoGroups((prev) => prev.map((g) => ({ ...g, sno: '' })));
//     }
//   };

//   const handleToggleSkipColumn = (key) => {
//     setSkipCols((prev) => ({ ...prev, [key]: !prev[key] }));
//   };

//   const handleMapChange = (key, newIdx) => {
//     setColMap((prev) => {
//       const next = { ...prev, [key]: newIdx };
//       try {
//         localStorage.setItem('gmap', JSON.stringify(next));
//       } catch {
//         // ignore
//       }
//       return next;
//     });
//     setSkipCols((prev) => ({ ...prev, [key]: newIdx === -1 }));
//   };

//   // Column Resizer
//   const startResize = (e, key) => {
//     e.preventDefault();
//     e.stopPropagation();
//     const startX = e.clientX;
//     const startW = colWidths[key] || 130;

//     const onMove = (ev) => {
//       const nextW = Math.max(54, Math.round(startW + (ev.clientX - startX)));
//       setColWidths((prev) => ({ ...prev, [key]: nextW }));
//     };

//     const onUp = () => {
//       window.removeEventListener('pointermove', onMove);
//       window.removeEventListener('pointerup', onUp);
//       setColWidths((latest) => {
//         try {
//           localStorage.setItem('gcolw', JSON.stringify(latest));
//         } catch {
//           // ignore
//         }
//         return latest;
//       });
//     };

//     window.addEventListener('pointermove', onMove);
//     window.addEventListener('pointerup', onUp);
//   };

//   const resetColWidth = (key) => {
//     const def = DEFAULT_COL_W[key] || 130;
//     setColWidths((prev) => {
//       const next = { ...prev, [key]: def };
//       try {
//         localStorage.setItem('gcolw', JSON.stringify(next));
//       } catch {
//         // ignore
//       }
//       return next;
//     });
//   };

//   // Row cell edit & add/delete
//   const handleCellChange = (rowId, key, rawVal, isNum) => {
//     const val = isNum ? (rawVal === '' ? null : parseFloat(rawVal)) : rawVal;
//     setRows((prev) => prev.map((r) => (r.id === rowId ? { ...r, [key]: val } : r)));
//   };

//   const handleAddRow = () => {
//     const last = rows[rows.length - 1] || {};
//     setRows((prev) => [
//       ...prev,
//       {
//         id: `row_${Date.now()}_${Math.random().toString(36).slice(2, 7)}`,
//         pid: last.pid || '',
//         sno: last.sno || '',
//         color: last.color || '',
//         order: last.order || '',
//         size: '',
//         item: last.item || '',
//         qty: 0,
//         base: globalBase,
//         price: last.price ?? null,
//         punit: globalPunit,
//         bad: false,
//       },
//     ]);
//   };

//   const handleDeleteRow = (rowId) => {
//     setRows((prev) => prev.filter((r) => r.id !== rowId));
//   };

//   // Excel Download (Sheet1 + Sheet2 preserving exact G-offset template structure)
//   const handleDownloadExcel = () => {
//     const aoa = [H1, new Array(23).fill(null)]; // Row 2 stays blank
//     for (const r of rows) {
//       const a = new Array(23).fill(null);
//       const vals = {
//         sno: (r.sno || '').trim() || null,
//         color: r.color || '',
//         order: (r.order || '').trim() || null,
//         size: r.size || '',
//         item: r.item || '',
//         qty: r.qty,
//         base: r.base || '',
//         price: r.price,
//         punit: r.punit || '',
//       };
//       FIELDS.forEach(([k]) => {
//         if (!skipCols[k] && colMap[k] >= 0) {
//           a[colMap[k]] = vals[k];
//         }
//       });
//       aoa.push(a);
//     }

//     const wb = XLSX.utils.book_new();
//     const ws1 = XLSX.utils.aoa_to_sheet(aoa);
//     ws1['!rows'] = [{}, { hpt: 21 }];

//     // Highlight red template cells in Row 2: K (10), M (12), P (15), R (17), T (19)
//     [10, 12, 15, 17, 19].forEach((colIdx) => {
//       const cellRef = XLSX.utils.encode_cell({ r: 1, c: colIdx });
//       if (!ws1[cellRef]) ws1[cellRef] = { t: 's', v: '' };
//       ws1[cellRef].s = {
//         fill: { patternType: 'solid', fgColor: { rgb: 'FFFF0000' } },
//       };
//     });

//     const ws2 = XLSX.utils.aoa_to_sheet([H2]);

//     XLSX.utils.book_append_sheet(wb, ws1, 'Sheet1');
//     XLSX.utils.book_append_sheet(wb, ws2, 'Sheet2');
//     XLSX.writeFile(wb, 'G-offset.xlsx');
//   };

//   return (
//     <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased">
//       <div className="max-w-[1400px] mx-auto px-4 sm:px-6 lg:px-8 py-6 sm:py-8 space-y-6">
//         {/* Hero Header */}
//         <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
//           <div className="flex flex-col sm:flex-row sm:items-center sm:justify-between gap-4">
//             <div className="space-y-2">
//               <Link
//                 to="/buyer/handa"
//                 className="inline-flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wider text-indigo-300 hover:text-white transition-colors"
//               >
//                 <ArrowLeft className="w-3.5 h-3.5" />
//                 Back to Handa Tools
//               </Link>
//               <h1 className="text-2xl sm:text-3xl font-extrabold tracking-tight">
//                 Handa G-Offset Generator
//               </h1>
//               <p className="text-sm sm:text-base text-slate-300 max-w-2xl">
//                 Drop a purchase contract PDF to parse multi-size &amp; single-quantity tables, group by SampleNo, bulk-edit portions, and export your G-offset workbook.
//               </p>
//             </div>
//             <div className="flex items-center gap-2 self-start sm:self-center bg-white/10 border border-white/15 backdrop-blur-xs px-3.5 py-2 rounded-2xl text-xs font-semibold text-indigo-100">
//               <Sparkles className="w-4 h-4 text-emerald-400" />
//               <span>G-Offset ERP Format</span>
//             </div>
//           </div>
//         </div>

//         {/* Upload Dropzone Card */}
//         <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
//           <div
//             role="button"
//             tabIndex={0}
//             onClick={() => fileInputRef.current?.click()}
//             onKeyDown={(e) => {
//               if (e.key === 'Enter' || e.key === ' ') {
//                 e.preventDefault();
//                 fileInputRef.current?.click();
//               }
//             }}
//             onDragOver={(e) => {
//               e.preventDefault();
//               setDragOver(true);
//             }}
//             onDragLeave={() => setDragOver(false)}
//             onDrop={(e) => {
//               e.preventDefault();
//               setDragOver(false);
//               if (e.dataTransfer.files[0]) handleFile(e.dataTransfer.files[0]);
//             }}
//             className={`border-2 border-dashed rounded-2xl p-8 text-center cursor-pointer transition-all ${
//               dragOver
//                 ? 'border-indigo-600 bg-indigo-50/70 scale-[0.995]'
//                 : 'border-indigo-300/80 bg-slate-50/70 hover:border-indigo-500 hover:bg-indigo-50/40'
//             }`}
//           >
//             <div className="mx-auto w-12 h-12 rounded-2xl bg-indigo-100 text-indigo-600 flex items-center justify-center mb-3">
//               <Upload className="w-6 h-6" />
//             </div>
//             <p className="text-base font-bold text-slate-900">
//               Drop the purchase contract PDF here, or click to choose
//             </p>
//             <p className="text-sm text-slate-500 mt-1">
//               Supports multi-size tables and single-quantity tables automatically
//             </p>
//             <input
//               ref={fileInputRef}
//               type="file"
//               accept="application/pdf"
//               className="hidden"
//               onChange={(e) => e.target.files?.[0] && handleFile(e.target.files[0])}
//             />
//           </div>

//           {status.text && (
//             <div
//               className={`mt-4 flex items-center gap-2 text-sm font-semibold px-4 py-2.5 rounded-xl border ${
//                 status.type === 'warn'
//                   ? 'bg-rose-50 border-rose-200 text-rose-700'
//                   : status.type === 'ok'
//                   ? 'bg-emerald-50 border-emerald-200 text-emerald-700'
//                   : 'bg-slate-50 border-slate-200 text-slate-700'
//               }`}
//             >
//               {status.type === 'warn' ? (
//                 <AlertTriangle className="w-4 h-4 shrink-0" />
//               ) : (
//                 <CheckCircle2 className="w-4 h-4 shrink-0" />
//               )}
//               <span>{status.text}</span>
//             </div>
//           )}
//         </div>

//         {/* Workspace Output */}
//         {rows.length > 0 && (
//           <div className="space-y-6">
//             {/* 1. SampleNo Groups */}
//             <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-5">
//               <div className="flex flex-wrap items-center justify-between gap-3 pb-4 border-b border-slate-100">
//                 <div className="flex items-center gap-2.5">
//                   <div className="w-8 h-8 rounded-xl bg-indigo-100 text-indigo-600 flex items-center justify-center">
//                     <Layers className="w-4 h-4" />
//                   </div>
//                   <div>
//                     <h2 className="text-base font-bold text-slate-900">1. SampleNo Groups</h2>
//                     <p className="text-xs text-slate-500">
//                       Assign items that share the same SampleNo
//                     </p>
//                   </div>
//                 </div>

//                 <div className="flex flex-wrap items-center gap-2.5">
//                   <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-600 bg-slate-50 border border-slate-200 rounded-xl px-3 py-1.5">
//                     <span>Groups:</span>
//                     <input
//                       type="number"
//                       min={1}
//                       max={50}
//                       value={snoGroups.length}
//                       onChange={(e) => handleSnoCountChange(e.target.value)}
//                       className="w-14 text-center font-mono font-bold text-slate-900 bg-white border border-slate-200 rounded-lg py-0.5 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                     />
//                   </label>
//                   <button
//                     type="button"
//                     onClick={() => handleSnoCountChange(snoGroups.length + 1)}
//                     className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition-colors"
//                   >
//                     <Plus className="w-3.5 h-3.5" />
//                     Add SampleNo
//                   </button>
//                   <button
//                     type="button"
//                     onClick={handleAutoGroupByPrice}
//                     title="Group items automatically by unit price"
//                     className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-xl text-xs font-semibold bg-slate-100 hover:bg-slate-200 text-slate-700 border border-slate-200 transition-colors"
//                   >
//                     <RotateCcw className="w-3.5 h-3.5" />
//                     Group by price
//                   </button>
//                 </div>
//               </div>

//               <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
//                 {snoGroups.map((grp, gIdx) => {
//                   const pal = PALETTE[gIdx % PALETTE.length];
//                   const pidSet = new Set(grp.pids);
//                   const selRows = rows.filter((r) => pidSet.has(r.pid));
//                   const selQty = selRows.reduce((a, r) => a + (Number(r.qty) || 0), 0);

//                   return (
//                     <div
//                       key={grp.id}
//                       style={{ borderLeftColor: pal.border, borderLeftWidth: '5px' }}
//                       className="rounded-xl bg-slate-50/70 border border-slate-200 p-4 flex flex-col gap-3"
//                     >
//                       <div className="flex items-center justify-between gap-2">
//                         <span className="text-sm font-extrabold" style={{ color: pal.border }}>
//                           SampleNo #{gIdx + 1}
//                         </span>
//                         <span className="text-xs font-mono font-semibold px-2.5 py-0.5 rounded-full bg-white border border-slate-200 text-slate-600">
//                           <strong className="text-slate-900">{grp.pids.length}</strong> item
//                           {grp.pids.length === 1 ? '' : 's'} ·{' '}
//                           <strong className="text-slate-900">{selQty.toLocaleString()}</strong> pcs
//                         </span>
//                       </div>

//                       <div className="flex items-center gap-2">
//                         <input
//                           type="text"
//                           placeholder="Enter SampleNo (e.g. OFF002982)"
//                           value={grp.sno}
//                           onChange={(e) => handleGroupSnoInput(grp.id, e.target.value)}
//                           className="flex-1 rounded-xl bg-white border border-slate-200 px-3 py-2 text-sm font-mono font-bold text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                         />
//                         {snoGroups.length > 1 && (
//                           <button
//                             type="button"
//                             onClick={() => handleRemoveGroup(grp.id)}
//                             title="Remove this SampleNo group"
//                             className="p-2 rounded-xl text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors"
//                           >
//                             <Trash2 className="w-4 h-4" />
//                           </button>
//                         )}
//                       </div>

//                       <div className="flex flex-wrap gap-1.5">
//                         <button
//                           type="button"
//                           onClick={() => handleSelectAllForGroup(grp.id)}
//                           className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-white border border-slate-200 text-slate-600 hover:border-indigo-400 hover:text-indigo-600 transition-colors"
//                         >
//                           Select all
//                         </button>
//                         <button
//                           type="button"
//                           onClick={() => handleSelectUnassignedForGroup(grp.id)}
//                           className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-white border border-slate-200 text-slate-600 hover:border-indigo-400 hover:text-indigo-600 transition-colors"
//                         >
//                           Select unassigned
//                         </button>
//                         <button
//                           type="button"
//                           onClick={() => handleClearPicksForGroup(grp.id)}
//                           className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-white border border-slate-200 text-slate-600 hover:border-rose-400 hover:text-rose-600 transition-colors"
//                         >
//                           Clear picks
//                         </button>
//                       </div>

//                       <div className="max-h-44 overflow-y-auto space-y-1.5 pr-1">
//                         {portions.map((p) => {
//                           const pRows = rows.filter((r) => r.pid === p.pid);
//                           const itemLabel = (pRows[0] && pRows[0].item) || p.origItem;
//                           const priceVal =
//                             pRows[0] && pRows[0].price != null ? pRows[0].price : '';
//                           const isChecked = pidSet.has(p.pid);
//                           const otherIdx = snoGroups.findIndex(
//                             (o, oi) => oi !== gIdx && o.pids.includes(p.pid)
//                           );

//                           return (
//                             <label
//                               key={p.pid}
//                               style={
//                                 isChecked
//                                   ? { borderColor: pal.border, backgroundColor: pal.bg }
//                                   : undefined
//                               }
//                               className={`flex items-center gap-2 px-2.5 py-1.5 rounded-lg border text-xs font-medium cursor-pointer select-none transition-colors ${
//                                 isChecked
//                                   ? 'text-slate-900 font-semibold'
//                                   : otherIdx >= 0
//                                   ? 'bg-white/60 border-slate-200 text-slate-400'
//                                   : 'bg-white border-slate-200 text-slate-700 hover:border-indigo-300'
//                               }`}
//                             >
//                               <input
//                                 type="checkbox"
//                                 checked={isChecked}
//                                 onChange={(e) =>
//                                   handleTogglePortionInGroup(grp.id, p.pid, e.target.checked)
//                                 }
//                                 style={{ accentColor: pal.border }}
//                                 className="w-3.5 h-3.5 rounded cursor-pointer"
//                               />
//                               <span className="flex-1 truncate" title={`${p.index}. ${itemLabel}`}>
//                                 {p.index}. {itemLabel}
//                               </span>
//                               <span className="font-mono text-[11px] text-slate-500 shrink-0">
//                                 {priceVal !== '' ? `$${priceVal} · ` : ''}
//                                 {pRows.length}r{otherIdx >= 0 ? ` (in #${otherIdx + 1})` : ''}
//                               </span>
//                             </label>
//                           );
//                         })}
//                       </div>
//                     </div>
//                   );
//                 })}
//               </div>
//             </div>

//             {/* 2. Portions Summary (Bulk Edit Each Item) */}
//             <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-5">
//               <div className="flex flex-wrap items-center justify-between gap-2 pb-4 border-b border-slate-100">
//                 <div>
//                   <h2 className="text-base font-bold text-slate-900">
//                     2. Portions Summary (Bulk Edit Each Item)
//                   </h2>
//                   <p className="text-xs text-slate-500">
//                     Edits in a card update every row in that item section
//                   </p>
//                 </div>
//               </div>

//               <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-4">
//                 {portions.map((p) => {
//                   const pRows = rows.filter((r) => r.pid === p.pid);
//                   const sampleRow = pRows[0] || {};
//                   const ck = `${(sampleRow.sno || '').trim()}||${
//                     sampleRow.price !== null &&
//                     sampleRow.price !== undefined &&
//                     sampleRow.price !== ''
//                       ? String(sampleRow.price)
//                       : ''
//                   }`;
//                   const cInfo = colorMap.get(ck);
//                   const pal = cInfo ? cInfo.pal : PALETTE[0];
//                   const currentItem = (pRows[0] && pRows[0].item) || p.origItem;
//                   const totQty = pRows.reduce((a, r) => a + (Number(r.qty) || 0), 0);

//                   const getCommonVal = (fieldKey) => {
//                     const vals = [...new Set(pRows.map((r) => r[fieldKey] ?? ''))];
//                     return vals.length === 1 ? vals[0] : '';
//                   };

//                   return (
//                     <div
//                       key={p.pid}
//                       style={{ borderTopColor: pal.border, borderTopWidth: '4px' }}
//                       className="rounded-xl bg-slate-50/70 border border-slate-200 p-4 space-y-3"
//                     >
//                       <div className="flex items-start justify-between gap-2 pb-2.5 border-b border-slate-200/80">
//                         <div className="text-sm font-bold text-slate-900 break-words">
//                           {p.index}. {currentItem}
//                         </div>
//                         <span
//                           style={{ borderColor: pal.border }}
//                           className="shrink-0 text-xs font-mono font-semibold px-2.5 py-0.5 rounded-full bg-white border text-slate-600"
//                         >
//                           <strong className="text-slate-900">{pRows.length}</strong> rows ·{' '}
//                           <strong className="text-slate-900">{totQty.toLocaleString()}</strong> pcs
//                         </span>
//                       </div>

//                       {(p.psrc === 'calc' || p.pflag) && (
//                         <div className="text-xs font-semibold text-rose-700 bg-rose-50 border border-rose-200 rounded-lg px-2.5 py-1.5">
//                           {p.psrc === 'calc'
//                             ? 'Price missing in PDF; calculated as amount ÷ qty. Check it.'
//                             : 'Price × qty differs from PDF amount. Check it.'}
//                         </div>
//                       )}

//                       <div className="grid grid-cols-2 gap-2.5">
//                         <label className="block text-[11px] font-semibold text-slate-600">
//                           Colour (all rows)
//                           <input
//                             type="text"
//                             placeholder="e.g. NAVY / BLACK"
//                             value={getCommonVal('color')}
//                             onChange={(e) =>
//                               handlePortionBulkChange(p.pid, 'color', e.target.value)
//                             }
//                             className="mt-1 w-full rounded-lg bg-white border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                           />
//                         </label>

//                         <label className="block text-[11px] font-semibold text-slate-600">
//                           SampleNo (all rows)
//                           <input
//                             type="text"
//                             placeholder="e.g. OFF002982"
//                             value={getCommonVal('sno')}
//                             onChange={(e) =>
//                               handlePortionBulkChange(p.pid, 'sno', e.target.value)
//                             }
//                             className="mt-1 w-full rounded-lg bg-white border border-slate-200 px-2.5 py-1.5 text-xs font-mono font-semibold text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                           />
//                         </label>

//                         <label className="block text-[11px] font-semibold text-slate-600">
//                           Item name
//                           <input
//                             type="text"
//                             placeholder={p.origItem}
//                             value={getCommonVal('item')}
//                             onChange={(e) =>
//                               handlePortionBulkChange(p.pid, 'item', e.target.value)
//                             }
//                             className="mt-1 w-full rounded-lg bg-white border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                           />
//                         </label>

//                         <label className="block text-[11px] font-semibold text-slate-600">
//                           Order number
//                           <input
//                             type="text"
//                             placeholder="e.g. BA05W00487-B07A"
//                             value={getCommonVal('order')}
//                             onChange={(e) =>
//                               handlePortionBulkChange(p.pid, 'order', e.target.value)
//                             }
//                             className="mt-1 w-full rounded-lg bg-white border border-slate-200 px-2.5 py-1.5 text-xs font-mono font-medium text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                           />
//                         </label>

//                         <label className="block text-[11px] font-semibold text-slate-600">
//                           Price
//                           <input
//                             type="number"
//                             step="any"
//                             placeholder="0.00"
//                             value={getCommonVal('price')}
//                             onChange={(e) =>
//                               handlePortionBulkChange(p.pid, 'price', e.target.value, true)
//                             }
//                             className="mt-1 w-full rounded-lg bg-white border border-slate-200 px-2.5 py-1.5 text-xs font-mono font-semibold text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                           />
//                         </label>

//                         <label className="block text-[11px] font-semibold text-slate-600">
//                           Size / spec (override all)
//                           <input
//                             type="text"
//                             placeholder="Keep sizes"
//                             value={getCommonVal('size')}
//                             onChange={(e) =>
//                               handlePortionBulkChange(p.pid, 'size', e.target.value)
//                             }
//                             className="mt-1 w-full rounded-lg bg-white border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                           />
//                         </label>
//                       </div>
//                     </div>
//                   );
//                 })}
//               </div>
//             </div>

//             {/* 3. Global Settings, Column Controls & Data Grid */}
//             <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-5">
//               {/* Global Base & Price Unit */}
//               <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
//                 <label className="block text-xs font-semibold text-slate-600">
//                   Base (apply to all rows)
//                   <input
//                     type="text"
//                     value={globalBase}
//                     onChange={(e) => handleGlobalBaseChange(e.target.value)}
//                     className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm font-mono font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                   />
//                 </label>
//                 <label className="block text-xs font-semibold text-slate-600">
//                   Price unit (apply to all rows)
//                   <input
//                     type="text"
//                     value={globalPunit}
//                     onChange={(e) => handleGlobalPunitChange(e.target.value)}
//                     className="mt-1 w-full rounded-xl bg-slate-50 border border-slate-200 px-3 py-2 text-sm font-mono font-semibold text-slate-900 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                   />
//                 </label>
//                 <div className="sm:col-span-2 flex items-end">
//                   <button
//                     type="button"
//                     onClick={() => setShowAdvanced((v) => !v)}
//                     className="inline-flex items-center gap-2 px-4 py-2 rounded-xl text-xs font-semibold bg-slate-100 hover:bg-slate-200 text-slate-700 border border-slate-200 transition-colors"
//                   >
//                     <SlidersHorizontal className="w-3.5 h-3.5" />
//                     {showAdvanced ? 'Hide' : 'Advanced:'} Excel Column Mapping
//                   </button>
//                 </div>
//               </div>

//               {/* Advanced Excel Column Mapper */}
//               {showAdvanced && (
//                 <div className="p-4 rounded-xl bg-slate-50 border border-slate-200 space-y-3">
//                   <p className="text-xs font-bold text-slate-700">
//                     Choose which Excel column (Sheet1) each field exports into:
//                   </p>
//                   <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 lg:grid-cols-5 gap-3">
//                     {FIELDS.map(([key, label]) => (
//                       <label key={key} className="block text-xs font-semibold text-slate-600">
//                         {label}
//                         <select
//                           value={colMap[key]}
//                           onChange={(e) => handleMapChange(key, Number(e.target.value))}
//                           className="mt-1 w-full rounded-xl bg-white border border-slate-200 px-2.5 py-1.5 text-xs font-medium text-slate-900 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
//                         >
//                           <option value={-1}>Don’t export</option>
//                           {H1.map((h, i) => (
//                             <option key={`${h}_${i}`} value={i}>
//                               {colLetter(i)} – {h}
//                             </option>
//                           ))}
//                         </select>
//                       </label>
//                     ))}
//                   </div>
//                   {duplicateMapWarning && (
//                     <p className="text-xs font-semibold text-rose-600">{duplicateMapWarning}</p>
//                   )}
//                 </div>
//               )}

//               {/* Column Actions Bar */}
//               <div className="flex flex-wrap items-center gap-2 p-3 rounded-xl bg-slate-50 border border-slate-200">
//                 <span className="text-xs font-bold text-slate-700 mr-1">Column actions:</span>
//                 {FIELDS.map(([key, label]) => (
//                   <div
//                     key={key}
//                     className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-white border border-slate-200 text-xs font-semibold ${
//                       skipCols[key] ? 'opacity-50 line-through' : 'text-slate-700'
//                     }`}
//                   >
//                     <span>{label}</span>
//                     <button
//                       type="button"
//                       onClick={() => handleClearColumn(key)}
//                       title={`Clear all values in ${label} column`}
//                       className="px-1.5 py-0.5 rounded bg-slate-100 hover:bg-rose-100 hover:text-rose-700 text-[10px] font-bold text-slate-600 transition-colors"
//                     >
//                       Clear
//                     </button>
//                     <button
//                       type="button"
//                       onClick={() => handleToggleSkipColumn(key)}
//                       title={
//                         skipCols[key]
//                           ? `Include ${label} in Excel export`
//                           : `Skip ${label} in Excel export`
//                       }
//                       className="px-1.5 py-0.5 rounded bg-slate-100 hover:bg-indigo-100 hover:text-indigo-700 text-[10px] font-bold text-slate-600 transition-colors"
//                     >
//                       {skipCols[key] ? 'Include' : 'Skip'}
//                     </button>
//                   </div>
//                 ))}
//               </div>

//               {/* Row Color Groups Legend */}
//               <div className="flex flex-wrap items-center gap-2 p-3 rounded-xl bg-slate-50 border border-slate-200 text-xs">
//                 <span className="font-bold text-slate-700">
//                   Row color groups (SampleNo + Price):
//                 </span>
//                 {[...colorMap.entries()].map(([key, info]) => {
//                   const [sno, pr] = key.split('||');
//                   const count = rows.filter(
//                     (r) =>
//                       `${(r.sno || '').trim()}||${
//                         r.price !== null && r.price !== undefined && r.price !== ''
//                           ? String(r.price)
//                           : ''
//                       }` === key
//                   ).length;
//                   return (
//                     <span
//                       key={key}
//                       style={{
//                         backgroundColor: info.pal.bg,
//                         borderColor: info.pal.border,
//                       }}
//                       className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full border font-semibold text-slate-800"
//                     >
//                       <span
//                         style={{ backgroundColor: info.pal.border }}
//                         className="w-2.5 h-2.5 rounded-full inline-block"
//                       />
//                       <span>
//                         {sno || 'No SampleNo'} · {pr !== '' ? `$${pr}` : 'No Price'} ({count} rows)
//                       </span>
//                     </span>
//                   );
//                 })}
//               </div>

//               {/* Summary & Action Buttons */}
//               <div className="flex flex-wrap items-center justify-between gap-4 pt-1">
//                 <div className="text-sm text-slate-600 font-medium">
//                   <strong className="font-mono text-slate-900">{summaryStats.totalRows}</strong>{' '}
//                   total rows ·{' '}
//                   <strong className="font-mono text-slate-900">{summaryStats.uniqueItems}</strong>{' '}
//                   items ·{' '}
//                   <strong className="font-mono text-slate-900">
//                     {summaryStats.totalQty.toLocaleString()}
//                   </strong>{' '}
//                   pcs ·{' '}
//                   {warnCount > 0 ? (
//                     <span className="text-rose-600 font-semibold">
//                       {warnCount} row total(s) differ from the PDF; check before using
//                     </span>
//                   ) : (
//                     <span className="text-emerald-600 font-semibold">
//                       row totals match the PDF
//                     </span>
//                   )}
//                 </div>

//                 <div className="flex flex-wrap items-center gap-2.5">
//                   <button
//                     type="button"
//                     onClick={handleAddRow}
//                     className="inline-flex items-center gap-1.5 px-4 py-2.5 rounded-xl text-sm font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition-colors"
//                   >
//                     <Plus className="w-4 h-4" />
//                     Add row
//                   </button>
//                   <button
//                     type="button"
//                     disabled={!rows.length}
//                     onClick={handleDownloadExcel}
//                     className="inline-flex items-center gap-2 px-5 py-2.5 rounded-xl text-sm font-bold bg-emerald-600 hover:bg-emerald-700 disabled:opacity-45 text-white shadow-sm transition-colors"
//                   >
//                     <FileSpreadsheet className="w-4 h-4" />
//                     Download G-offset.xlsx
//                   </button>
//                 </div>
//               </div>

//               {/* Editable Resizable Data Table */}
//               <div className="overflow-x-auto max-h-[580px] overflow-y-auto rounded-xl border border-slate-200">
//                 <table className="border-collapse table-fixed w-max min-w-full text-sm">
//                   <colgroup>
//                     {FIELDS.map(([key]) => (
//                       <col key={key} style={{ width: `${colWidths[key] || 130}px` }} />
//                     ))}
//                     <col style={{ width: '44px' }} />
//                   </colgroup>
//                   <thead>
//                     <tr className="bg-slate-50/95 border-b border-slate-200 text-slate-700">
//                       {FIELDS.map(([key, label]) => {
//                         const isSkipped = skipCols[key] || colMap[key] < 0;
//                         return (
//                           <th
//                             key={key}
//                             className="sticky top-0 z-10 bg-slate-100/95 backdrop-blur-xs px-2.5 py-2.5 text-left font-bold border-r border-slate-200 select-none"
//                           >
//                             <div className="flex items-center justify-between gap-1 overflow-hidden">
//                               <span className="truncate text-xs text-slate-900" title={label}>
//                                 {label}
//                               </span>
//                               <button
//                                 type="button"
//                                 onClick={() => handleClearColumn(key)}
//                                 title={`Clear entire ${label} column`}
//                                 className="px-1.5 py-0.5 rounded bg-white border border-slate-200 hover:border-rose-300 hover:text-rose-600 text-[10px] font-bold text-slate-500 shrink-0"
//                               >
//                                 Clear
//                               </button>
//                             </div>
//                             <div className="text-[11px] font-medium text-slate-500 mt-0.5 truncate">
//                               {isSkipped
//                                 ? 'Skipped (not exported)'
//                                 : `Excel col ${colLetter(colMap[key])}`}
//                             </div>
//                             <div
//                               onPointerDown={(e) => startResize(e, key)}
//                               onDoubleClick={(e) => {
//                                 e.stopPropagation();
//                                 resetColWidth(key);
//                               }}
//                               title="Drag to resize column (double-click to reset)"
//                               className="absolute top-0 right-0 w-1.5 h-full cursor-col-resize hover:bg-indigo-500/70"
//                             />
//                           </th>
//                         );
//                       })}
//                       <th className="sticky top-0 z-10 bg-slate-100/95 px-2 py-2.5" />
//                     </tr>
//                   </thead>
//                   <tbody className="divide-y divide-slate-200/80">
//                     {rows.map((r, idx) => {
//                       const ck = `${(r.sno || '').trim()}||${
//                         r.price !== null && r.price !== undefined && r.price !== ''
//                           ? String(r.price)
//                           : ''
//                       }`;
//                       const info = colorMap.get(ck);
//                       const stripeColor = info ? info.pal.border : 'transparent';
//                       const rowBg = info ? info.pal.bg : undefined;

//                       const cellConfigs = [
//                         ['sno', r.sno ?? '', false],
//                         ['color', (r.color ?? '').replace(/\n/g, ' '), false],
//                         ['order', r.order ?? '', false],
//                         ['size', r.size ?? '', false],
//                         ['item', r.item ?? '', false],
//                         ['qty', r.qty ?? '', true],
//                         ['base', r.base ?? '', false],
//                         ['price', r.price ?? '', true],
//                         ['punit', r.punit ?? '', false],
//                       ];

//                       return (
//                         <tr
//                           key={r.id}
//                           style={{ backgroundColor: rowBg }}
//                           className="hover:brightness-[0.98] transition-all"
//                         >
//                           {cellConfigs.map(([key, val, isNum], cIdx) => {
//                             const isSkipped = skipCols[key] || colMap[key] < 0;
//                             return (
//                               <td
//                                 key={key}
//                                 style={
//                                   cIdx === 0
//                                     ? { borderLeft: `5px solid ${stripeColor}` }
//                                     : undefined
//                                 }
//                                 className={`px-1.5 py-1 border-r border-slate-200/80 ${
//                                   isSkipped ? 'opacity-40' : ''
//                                 }`}
//                               >
//                                 <input
//                                   type={isNum ? 'number' : 'text'}
//                                   step={isNum ? 'any' : undefined}
//                                   value={val}
//                                   aria-label={`${key} row ${idx + 1}`}
//                                   onChange={(e) =>
//                                     handleCellChange(r.id, key, e.target.value, isNum)
//                                   }
//                                   className={`w-full min-w-0 px-2 py-1 rounded-md bg-transparent hover:bg-white/70 focus:bg-white border border-transparent hover:border-indigo-300/60 focus:border-indigo-500 text-sm font-semibold text-slate-900 focus:outline-none ${
//                                     isNum || key === 'sno' || key === 'order' ? 'font-mono' : ''
//                                   } ${isNum ? 'text-right' : ''}`}
//                                 />
//                               </td>
//                             );
//                           })}
//                           <td className="px-1.5 py-1 text-center">
//                             <button
//                               type="button"
//                               onClick={() => handleDeleteRow(r.id)}
//                               title="Delete row"
//                               className="p-1 rounded-md text-slate-400 hover:text-rose-600 hover:bg-rose-50 transition-colors"
//                             >
//                               <Trash2 className="w-4 h-4" />
//                             </button>
//                           </td>
//                         </tr>
//                       );
//                     })}
//                   </tbody>
//                 </table>
//               </div>
//             </div>
//           </div>
//         )}
//       </div>
//     </div>
//   );
// }

// export const TOOL_META = {
//   paths: ['/tools/handa-g-offset'],
// };


import React, { useState, useEffect, useMemo, useRef } from 'react';
import { Link } from 'react-router-dom';
import {
  ArrowLeft,
  Upload,
  FileSpreadsheet,
  Plus,
  Trash2,
  SlidersHorizontal,
  Layers,
  Sparkles,
  CheckCircle2,
  AlertTriangle,
  Package,
} from 'lucide-react';
import * as pdfjsLib from 'pdfjs-dist';
import pdfWorker from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import ExcelJS from 'exceljs';

pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorker;

const PALETTE = [
  { bg: 'rgba(79, 70, 229, 0.08)', border: '#4f46e5', badgeBg: 'bg-indigo-50', badgeText: 'text-indigo-700' },
  { bg: 'rgba(13, 148, 136, 0.09)', border: '#0d9488', badgeBg: 'bg-teal-50', badgeText: 'text-teal-700' },
  { bg: 'rgba(217, 119, 6, 0.10)', border: '#d97706', badgeBg: 'bg-amber-50', badgeText: 'text-amber-700' },
  { bg: 'rgba(219, 39, 119, 0.08)', border: '#db2777', badgeBg: 'bg-pink-50', badgeText: 'text-pink-700' },
  { bg: 'rgba(2, 132, 199, 0.09)', border: '#0284c9', badgeBg: 'bg-sky-50', badgeText: 'text-sky-700' },
  { bg: 'rgba(124, 58, 237, 0.08)', border: '#7c3aed', badgeBg: 'bg-violet-50', badgeText: 'text-violet-700' },
  { bg: 'rgba(22, 163, 74, 0.09)', border: '#16a34a', badgeBg: 'bg-emerald-50', badgeText: 'text-emerald-700' },
  { bg: 'rgba(234, 88, 12, 0.09)', border: '#ea580c', badgeBg: 'bg-orange-50', badgeText: 'text-orange-700' },
  { bg: 'rgba(192, 38, 211, 0.08)', border: '#c026d3', badgeBg: 'bg-fuchsia-50', badgeText: 'text-fuchsia-700' },
  { bg: 'rgba(8, 145, 178, 0.09)', border: '#0891b2', badgeBg: 'bg-cyan-50', badgeText: 'text-cyan-700' },
];

const H1 = [
  'CompanyName', 'CustomerName', 'Production', 'BuyerName', 'BrandName',
  'ProductCategoryName', 'ProductSubCategoryName', 'CustomerReferenceNo',
  'SampleName', 'SampleNo', 'KeyEntry1', 'KeyEntry2', 'KeyEntry3',
  'KeyEntry4', 'KeyEntry5', 'KeyEntry6', 'KeyEntry7', 'KeyEntry8',
  'KeyEntry9', 'BreakDownQTY', 'Base', 'Price', 'Price',
];

const H2 = [
  'CompanyName', 'CustomerName', 'BuyerName', 'BrandName',
  'ProductCategoryName', 'ProductSubCategoryName', 'CustomerReferenceNo',
  'SampleName', 'Length', 'Height', 'Width', 'MesurmentUnit',
  'KeyEntryName1', 'KeyEntryName2', 'KeyEntryName3', 'KeyEntryName4',
  'KeyEntryName5', 'KeyEntryName6', 'KeyEntryName7', 'KeyEntryName8',
  'KeyEntryName9',
];

const FIELDS = [
  ['sno', 'SampleNo', 9],
  ['color', 'Colour', 11],
  ['order', 'Order number', 13],
  ['size', 'Size / specification', 15],
  ['item', 'Item name', 18],
  ['qty', 'Quantity', 19],
  ['base', 'Base unit', 20],
  ['price', 'Price', 21],
  ['punit', 'Price unit', 22],
];

const DEFAULT_COL_W = {
  sno: 140,
  color: 155,
  order: 160,
  size: 150,
  item: 240,
  qty: 105,
  base: 95,
  price: 105,
  punit: 100,
};

const colLetter = (i) => String.fromCharCode(65 + i);
const cx = (i) => i.x + i.w / 2;

async function extractPdfItems(buf) {
  const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
  const out = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const pg = await pdf.getPage(p);
    const vp = pg.getViewport({ scale: 1 });
    const tc = await pg.getTextContent();
    for (const it of tc.items) {
      const s = it.str.trim();
      if (!s) continue;
      out.push({
        s,
        x: it.transform[4],
        w: it.width,
        y: p * 10000 + (vp.height - it.transform[5]),
      });
    }
  }
  return out;
}

function groupLines(items) {
  const sorted = [...items].sort((a, b) => a.y - b.y || a.x - b.x);
  const lines = [];
  for (const it of sorted) {
    const l = lines[lines.length - 1];
    if (l && Math.abs(it.y - l.y) <= 3) {
      l.its.push(it);
    } else {
      lines.push({ y: it.y, its: [it] });
    }
  }
  for (const l of lines) {
    l.its.sort((a, b) => a.x - b.x);
    l.t = l.its.reduce((t, it, i) => {
      const p = l.its[i - 1];
      return i ? t + (it.x - (p.x + p.w) > 1.5 ? ' ' : '') + it.s : it.s;
    }, '');
  }
  return lines;
}

function parseContractPdf(items, defaultBase, defaultPunit) {
  const lines = groupLines(items).filter((l) => !/^Page \d+ of \d+/.test(l.t));
  const titles = lines.filter((l) => l.its.some((i) => /^PCS?\b/i.test(i.s) && i.x > 300));
  const endY = (lines.find((l) => /^amounttot/i.test(l.t)) || { y: 1e9 }).y;
  const rows = [];
  const portions = [];
  let warn = 0;

  titles.forEach((tl, ti) => {
    const name = (tl.t.match(/^\d*\s*(.*?)\s*PCS?\b/) || [])[1];
    if (!name) return;
    const order = (tl.t.match(/\b[A-Z]{2}\d{2}[A-Z]\d{5}-[A-Z]\d{2}[A-Z]\b/) || [''])[0];
    const stop = Math.min(endY, ti + 1 < titles.length ? titles[ti + 1].y : 1e9);

    let price = null;
    const pcs = tl.its.find((i) => /^PCS?\b/i.test(i.s) && i.x > 300);
    const pcsInlinePr = pcs ? pcs.s.match(/^PCS?\s*(\d*\.\d+)$/i) : null;
    if (pcsInlinePr) {
      price = parseFloat(pcsInlinePr[1]);
    } else if (pcs) {
      const pr = items.find(
        (i) => /^\d*\.\d+$/.test(i.s) && i.x > pcs.x + 5 && i.x < pcs.x + 45 && Math.abs(i.y - pcs.y) < 12
      );
      if (pr) {
        let s = pr.s;
        const d = items.find(
          (i) => /^\d{1,3}$/.test(i.s) && Math.abs(cx(i) - cx(pr)) < 14 && i.y > pr.y + 3 && i.y < pr.y + 18
        );
        if (d) s += d.s;
        price = parseFloat(s);
      }
    }

    const am = pcs
      ? items.find(
          (i) => /^\d+\.\d+$/.test(i.s) && i.x >= pcs.x + 45 && i.x < pcs.x + 120 && Math.abs(i.y - pcs.y) < 12
        )
      : null;
    const amount = am ? parseFloat(am.s) : null;

    const sec = items.filter((i) => i.y > tl.y + 3 && i.y < stop);
    const secLines = groupLines(sec);
    const qtyHdrLine = secLines.find((l) => l.its.some((i) => /^quanti\s*ty$/i.test(i.s)));
    const specHdrLine = secLines.find((l) => l.its.some((i) => /^specificat/i.test(i.s)));
    const isSpecLayout = !!(
      qtyHdrLine &&
      specHdrLine &&
      Math.abs(qtyHdrLine.y - specHdrLine.y) < 15 &&
      specHdrLine.its.find((i) => /^specificat/i.test(i.s)).x <
        qtyHdrLine.its.find((i) => /^quanti\s*ty$/i.test(i.s)).x
    );

    let sizeLine = isSpecLayout
      ? null
      : secLines.find(
          (l) =>
            l.its.filter((i) => /^\[[^\s\]]+\]$/.test(i.s)).length > 0 &&
            (!qtyHdrLine || l.y < qtyHdrLine.y - 4)
        );
    let generic = false;
    if (!sizeLine) {
      sizeLine = qtyHdrLine;
      generic = true;
    }
    if (!sizeLine) return;

    const sizes = generic
      ? sizeLine.its.filter((i) => /^quanti\s*ty$/i.test(i.s)).map((i) => ({ label: '', c: cx(i) }))
      : sizeLine.its.filter((i) => /^\[[^\s\]]+\]$/.test(i.s)).map((i) => ({ label: i.s, c: cx(i) }));

    const sp = sizes.length > 1 ? (sizes[sizes.length - 1].c - sizes[0].c) / (sizes.length - 1) : 65;
    const cols = generic ? [...sizes] : [...sizes, { label: '__total', c: sizes[sizes.length - 1].c + sp }];
    const sy = sizeLine.y;
    const firstC = sizes[0].c;

    const hdr = sec.filter((i) => i.y <= sy + 30 && i.x < firstC && /^(Color matching|Confirmat)/i.test(i.s));
    const limit = isSpecLayout
      ? sizes[0].c - 18
      : hdr.length
      ? Math.min(...hdr.map((i) => i.x)) - 1
      : firstC - 70;

    const nums = groupLines(sec.filter((i) => i.y > sy + 3 && /^\d+$/.test(i.s) && cx(i) >= firstC - 30));
    const totalYs = sec.filter((i) => /^total$/i.test(i.s) && i.y > sy + 10).map((i) => i.y);

    const dataRows = nums
      .filter((l) => !totalYs.some((y) => Math.abs(y - l.y) < 8))
      .map((l) => {
        const cells = {};
        let tot = null;
        for (const it of l.its) {
          const col = cols.reduce((b, c) => (Math.abs(c.c - cx(it)) < Math.abs(b.c - cx(it)) ? c : b));
          if (col.label === '__total') tot = +it.s;
          else cells[col.label] = +it.s;
        }
        return { y: l.y, cells, tot, frag: [] };
      });

    const hdrStopY = isSpecLayout ? sy + 14 : sy + (generic ? 15 : 4);
    sec
      .filter((i) => i.y > hdrStopY && i.x < limit && !/^(Body color|total)$/i.test(i.s))
      .forEach((f) => {
        if (!dataRows.length) return;
        dataRows.reduce((b, r) => (Math.abs(r.y - f.y) < Math.abs(b.y - f.y) ? r : b)).frag.push(f);
      });

    const pid = 'p_' + ti;
    for (const r of dataRows) {
      r.frag.sort((a, b) => a.y - b.y || a.x - b.x);
      const colHdr = generic ? sec.find((i) => /\bcolou?r\b/i.test(i.s) && i.y <= sy + 30) : null;
      const confHdr = isSpecLayout ? sec.find((i) => /^Confirmat/i.test(i.s) && i.y <= sy + 30) : null;
      const colX = generic ? (colHdr ? colHdr.x - 1 : 1e9) : 1e9;
      const confX = confHdr ? confHdr.x - 1 : 1e9;
      const spec = r.frag.filter((f) => f.x < Math.min(colX, confX)).map((f) => f.s).join(' ');
      const color = generic
        ? colHdr
          ? r.frag.filter((f) => f.x >= colX && f.x < confX).map((f) => f.s).join(' ')
          : ''
        : r.frag.map((f) => f.s).join(' ');

      const sum = Object.values(r.cells).reduce((a, b) => a + b, 0);
      const bad = r.tot != null && r.tot !== sum;
      if (bad) warn++;

      for (const s of sizes) {
        if (s.label in r.cells) {
          rows.push({
            id: `row_${ti}_${rows.length}_${Math.random().toString(36).slice(2, 7)}`,
            pid,
            ti,
            sno: '',
            color,
            order,
            size: generic ? spec : s.label,
            item: name,
            qty: r.cells[s.label],
            base: defaultBase,
            price,
            punit: defaultPunit,
            bad,
          });
        }
      }
    }

    const mine = rows.filter((r) => r.pid === pid);
    const q = mine.reduce((a, r) => a + r.qty, 0);
    let psrc = 'pdf';
    let pflag = false;
    if (price == null && amount && q) {
      price = +(amount / q).toFixed(5);
      psrc = 'calc';
    } else if (price != null && amount && q && Math.abs(price * q - amount) / amount > 0.03) {
      pflag = true;
    }

    mine.forEach((r) => {
      r.price = price;
      r.psrc = psrc;
      r.pflag = pflag;
    });

    if (mine.length) {
      portions.push({ pid, index: portions.length + 1, origItem: name, psrc, pflag });
    }
  });

  return { rows, portions, warn };
}

export default function HandaGOffsetTool() {
  const [rows, setRows] = useState([]);
  const [portions, setPortions] = useState([]);
  const [snoGroups, setSnoGroups] = useState([]);
  const [warnCount, setWarnCount] = useState(0);

  const [defaultBase, setDefaultBase] = useState('PC');
  const [defaultPunit, setDefaultPunit] = useState('/PC');

  const [colMap, setColMap] = useState(() => {
    const init = {};
    FIELDS.forEach(([k, , def]) => {
      init[k] = def;
    });
    try {
      const saved = JSON.parse(localStorage.getItem('handa_gmap') || 'null');
      if (saved) {
        for (const k in saved) {
          if (k in init && Number.isInteger(saved[k]) && saved[k] >= -1 && saved[k] < 23) {
            init[k] = saved[k];
          }
        }
      }
    } catch {}
    return init;
  });

  const [skipCols, setSkipCols] = useState(() => {
    const init = {};
    FIELDS.forEach(([k]) => {
      init[k] = false;
    });
    return init;
  });

  const [colWidths, setColWidths] = useState(() => {
    const init = { ...DEFAULT_COL_W };
    try {
      const saved = JSON.parse(localStorage.getItem('handa_gcolw') || 'null');
      if (saved) {
        for (const k in saved) {
          if (k in init && typeof saved[k] === 'number' && saved[k] >= 54) {
            init[k] = saved[k];
          }
        }
      }
    } catch {}
    return init;
  });

  const [status, setStatus] = useState({ type: 'idle', text: '' });
  const [isDragging, setIsDragging] = useState(false);
  const [showAdvanced, setShowAdvanced] = useState(false);

  const fileInputRef = useRef(null);

  useEffect(() => {
    try {
      localStorage.setItem('handa_gmap', JSON.stringify(colMap));
    } catch {}
  }, [colMap]);

  useEffect(() => {
    try {
      localStorage.setItem('handa_gcolw', JSON.stringify(colWidths));
    } catch {}
  }, [colWidths]);

  const buildGroupsByPrice = (targetRows, targetPortions) => {
    const byPrice = new Map();
    targetPortions.forEach((p) => {
      const r = targetRows.find((x) => x.pid === p.pid);
      const key = r && r.price != null ? String(r.price) : 'none';
      if (!byPrice.has(key)) byPrice.set(key, []);
      byPrice.get(key).push(p.pid);
    });
    const groups = [];
    let idx = 1;
    byPrice.forEach((pids) => {
      groups.push({ id: `sg_${Date.now()}_${idx++}`, sno: '', pids: [...pids] });
    });
    if (!groups.length) {
      groups.push({ id: `sg_${Date.now()}_1`, sno: '', pids: [] });
    }
    return groups;
  };

  const handleFile = async (file) => {
    if (!file) return;
    setStatus({ type: 'loading', text: `Reading ${file.name}…` });
    try {
      const buf = await file.arrayBuffer();
      const items = await extractPdfItems(buf);
      const parsed = parseContractPdf(items, defaultBase, defaultPunit);
      if (!parsed.rows.length) {
        setStatus({
          type: 'warn',
          text: 'No size tables found. Check that this is a Handa purchase contract PDF.',
        });
        setRows([]);
        setPortions([]);
        setSnoGroups([]);
        return;
      }
      setRows(parsed.rows);
      setPortions(parsed.portions);
      setWarnCount(parsed.warn);
      setSnoGroups(buildGroupsByPrice(parsed.rows, parsed.portions));
      setStatus({ type: 'ok', text: `${file.name} parsed successfully.` });
    } catch (e) {
      setStatus({ type: 'warn', text: `Could not read this PDF: ${e.message}` });
    }
  };

  // Color map keyed by (SampleNo || Price)
  const colorMap = useMemo(() => {
    const keys = [];
    rows.forEach((r) => {
      const sno = (r.sno || '').trim();
      const pr = r.price !== null && r.price !== undefined && r.price !== '' ? String(r.price) : '';
      const k = `${sno}||${pr}`;
      if (!keys.includes(k)) keys.push(k);
    });
    const map = new Map();
    keys.forEach((k, idx) => {
      map.set(k, { pal: PALETTE[idx % PALETTE.length], idx });
    });
    return map;
  }, [rows]);

  // Duplicate column warning check
  const duplicateMapWarning = useMemo(() => {
    const used = {};
    FIELDS.forEach(([k, lab]) => {
      if (!skipCols[k] && colMap[k] >= 0) {
        (used[colMap[k]] = used[colMap[k]] || []).push(lab);
      }
    });
    const dupes = Object.values(used).filter((a) => a.length > 1);
    return dupes.length
      ? `Two fields share one column (${dupes.map((a) => a.join(' + ')).join('; ')}). The later one overwrites the earlier.`
      : '';
  }, [colMap, skipCols]);

  // SampleNo Group handlers
  const setGroupCount = (val) => {
    const target = Math.max(1, Math.min(50, parseInt(val, 10) || 1));
    setSnoGroups((prev) => {
      const next = [...prev];
      while (next.length < target) {
        next.push({ id: `sg_${Date.now()}_${Math.random()}`, sno: '', pids: [] });
      }
      if (next.length > target) {
        const removedPids = new Set();
        while (next.length > target) {
          const rem = next.pop();
          rem.pids.forEach((pid) => removedPids.add(pid));
        }
        if (removedPids.size) {
          setRows((rPrev) => rPrev.map((r) => (removedPids.has(r.pid) ? { ...r, sno: '' } : r)));
        }
      }
      return next;
    });
  };

  const updateGroupSno = (grpId, newSno) => {
    const targetGrp = snoGroups.find((g) => g.id === grpId);
    const pidSet = new Set(targetGrp ? targetGrp.pids : []);
    setSnoGroups((prev) => prev.map((g) => (g.id === grpId ? { ...g, sno: newSno } : g)));
    setRows((prev) => prev.map((r) => (pidSet.has(r.pid) ? { ...r, sno: newSno } : r)));
  };

  const removeGroup = (grpId) => {
    const targetGrp = snoGroups.find((g) => g.id === grpId);
    const pidSet = new Set(targetGrp ? targetGrp.pids : []);
    setSnoGroups((prev) => prev.filter((g) => g.id !== grpId));
    setRows((prev) => prev.map((r) => (pidSet.has(r.pid) ? { ...r, sno: '' } : r)));
  };

  const togglePidInGroup = (grpId, pid, checked) => {
    const targetGrp = snoGroups.find((g) => g.id === grpId);
    const grpSno = targetGrp ? targetGrp.sno : '';
    setSnoGroups((prev) =>
      prev.map((g) => {
        if (g.id === grpId) {
          const nextPids = checked ? [...new Set([...g.pids, pid])] : g.pids.filter((id) => id !== pid);
          return { ...g, pids: nextPids };
        }
        return checked ? { ...g, pids: g.pids.filter((id) => id !== pid) } : g;
      })
    );
    setRows((prev) =>
      prev.map((r) => (r.pid === pid ? { ...r, sno: checked ? grpSno : '' } : r))
    );
  };

  const selectAllInGroup = (grpId) => {
    const allPids = portions.map((p) => p.pid);
    const targetGrp = snoGroups.find((g) => g.id === grpId);
    const grpSno = targetGrp ? targetGrp.sno : '';
    setSnoGroups((prev) =>
      prev.map((g) => (g.id === grpId ? { ...g, pids: allPids } : { ...g, pids: [] }))
    );
    setRows((prev) => prev.map((r) => ({ ...r, sno: grpSno })));
  };

  const selectUnassignedInGroup = (grpId) => {
    const assignedElsewhere = new Set();
    snoGroups.forEach((g) => {
      if (g.id !== grpId) g.pids.forEach((id) => assignedElsewhere.add(id));
    });
    const targetGrp = snoGroups.find((g) => g.id === grpId);
    const grpSno = targetGrp ? targetGrp.sno : '';
    const nextPids = portions.filter((p) => !assignedElsewhere.has(p.pid)).map((p) => p.pid);
    const pidSet = new Set(nextPids);

    setSnoGroups((prev) => prev.map((g) => (g.id === grpId ? { ...g, pids: nextPids } : g)));
    setRows((prev) => prev.map((r) => (pidSet.has(r.pid) ? { ...r, sno: grpSno } : r)));
  };

  const clearPicksInGroup = (grpId) => {
    const targetGrp = snoGroups.find((g) => g.id === grpId);
    const pidSet = new Set(targetGrp ? targetGrp.pids : []);
    setSnoGroups((prev) => prev.map((g) => (g.id === grpId ? { ...g, pids: [] } : g)));
    setRows((prev) => prev.map((r) => (pidSet.has(r.pid) ? { ...r, sno: '' } : r)));
  };

  const handleAutoGroupByPrice = () => {
    setSnoGroups(buildGroupsByPrice(rows, portions));
    setRows((prev) => prev.map((r) => ({ ...r, sno: '' })));
  };

  // Bulk portion update
  const updatePortionField = (pid, fieldKey, rawValue, isNum = false) => {
    const val = isNum ? (rawValue === '' ? null : parseFloat(rawValue)) : rawValue;
    setRows((prev) => prev.map((r) => (r.pid === pid ? { ...r, [fieldKey]: val } : r)));
  };

  // Column clear
  const clearColumn = (key) => {
    setRows((prev) =>
      prev.map((r) => ({
        ...r,
        [key]: key === 'qty' || key === 'price' ? null : '',
      }))
    );
    if (key === 'base') setDefaultBase('');
    if (key === 'punit') setDefaultPunit('');
    if (key === 'sno') {
      setSnoGroups((prev) => prev.map((g) => ({ ...g, sno: '' })));
    }
  };

  // Table row edit & delete
  const updateRowCell = (rowId, key, rawVal) => {
    setRows((prev) =>
      prev.map((r) => {
        if (r.id !== rowId) return r;
        const val =
          key === 'qty' || key === 'price' ? (rawVal === '' ? null : parseFloat(rawVal)) : rawVal;
        return { ...r, [key]: val };
      })
    );
  };

  const deleteRow = (rowId) => {
    setRows((prev) => prev.filter((r) => r.id !== rowId));
  };

  const addRow = () => {
    const last = rows[rows.length - 1] || {};
    setRows((prev) => [
      ...prev,
      {
        id: `row_custom_${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
        pid: last.pid || '',
        sno: last.sno || '',
        color: last.color || '',
        order: last.order || '',
        size: '',
        item: last.item || '',
        qty: 0,
        base: defaultBase,
        price: last.price ?? null,
        punit: defaultPunit,
      },
    ]);
  };

  // Column resizing
  const startResize = (e, key) => {
    e.preventDefault();
    e.stopPropagation();
    const startX = e.clientX;
    const startW = colWidths[key] || 130;

    const onMove = (ev) => {
      const nextW = Math.max(54, Math.round(startW + (ev.clientX - startX)));
      setColWidths((prev) => ({ ...prev, [key]: nextW }));
    };

    const onUp = () => {
      window.removeEventListener('pointermove', onMove);
      window.removeEventListener('pointerup', onUp);
    };

    window.addEventListener('pointermove', onMove);
    window.addEventListener('pointerup', onUp);
  };

  // ExcelJS Export
  const handleDownloadExcel = async () => {
    const aoa = [H1, []]; // Row 2 stays blank
    for (const r of rows) {
      const a = new Array(23).fill(null);
      const vals = {
        sno: (r.sno || '').trim() || null,
        color: r.color || '',
        order: (r.order || '').trim() || null,
        size: r.size || '',
        item: r.item || '',
        qty: r.qty,
        base: r.base || '',
        price: r.price,
        punit: r.punit || '',
      };
      FIELDS.forEach(([k]) => {
        if (!skipCols[k] && colMap[k] >= 0) {
          a[colMap[k]] = vals[k];
        }
      });
      aoa.push(a);
    }

    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet('Sheet1');
    aoa.forEach((r) => ws.addRow(r));
    wb.addWorksheet('Sheet2').addRow(H2);

    // Row 2: blank with red cells in K, M, P, R, T (columns 11, 13, 16, 18, 20)
    ws.getRow(2).height = 21;
    [11, 13, 16, 18, 20].forEach((c) => {
      ws.getCell(2, c).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: 'FFFF0000' },
      };
    });

    const buffer = await wb.xlsx.writeBuffer();
    const blob = new Blob([buffer], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'G-offset.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  };

  const totalQty = useMemo(
    () => rows.reduce((acc, r) => acc + (Number(r.qty) || 0), 0),
    [rows]
  );
  const uniqueItemCount = useMemo(
    () => new Set(rows.map((r) => r.item).filter(Boolean)).size,
    [rows]
  );

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans antialiased pb-16">
      <div className="max-w-7xl mx-auto px-4 sm:px-6 pt-6 space-y-6">
        {/* Hero Header Card */}
        <div className="rounded-3xl bg-gradient-to-br from-slate-900 via-indigo-950 to-slate-900 text-white p-6 sm:p-8 shadow-xl">
          <div className="flex flex-wrap items-center justify-between gap-4">
            <div className="space-y-2">
              <Link
                to="/buyer/handa"
                className="inline-flex items-center gap-1.5 text-xs font-semibold uppercase tracking-wider text-indigo-300 hover:text-white transition-colors"
              >
                <ArrowLeft className="w-3.5 h-3.5" />
                Back to Handa Workspace
              </Link>
              <h1 className="text-2xl sm:text-3xl font-bold tracking-tight">
                Handa G-Offset Generator
              </h1>
              <p className="text-slate-300 text-sm sm:text-base max-w-2xl">
                Drop a Handa purchase contract PDF to parse multi-size &amp; single-quantity tables,
                group SampleNos, bulk-edit portions, and export a formatted G-offset Excel workbook.
              </p>
            </div>
            <div className="flex items-center gap-2.5 bg-white/10 border border-white/15 backdrop-blur-xs px-4 py-2 rounded-full text-xs font-semibold text-indigo-100">
              <FileSpreadsheet className="w-4 h-4 text-emerald-400" />
              Offset &amp; Labels
            </div>
          </div>
        </div>

        {/* Upload Card */}
        <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs">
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
              if (e.dataTransfer.files?.[0]) handleFile(e.dataTransfer.files[0]);
            }}
            className={`border-2 border-dashed rounded-2xl p-8 text-center cursor-pointer transition-all ${
              isDragging
                ? 'border-indigo-600 bg-indigo-50/70 scale-[0.995]'
                : 'border-indigo-300/80 bg-slate-50/70 hover:border-indigo-500 hover:bg-indigo-50/40'
            }`}
          >
            <input
              ref={fileInputRef}
              type="file"
              accept="application/pdf"
              hidden
              onChange={(e) => e.target.files?.[0] && handleFile(e.target.files[0])}
            />
            <div className="mx-auto w-12 h-12 rounded-2xl bg-indigo-100 text-indigo-600 flex items-center justify-center mb-3">
              <Upload className="w-6 h-6" />
            </div>
            <p className="text-base font-bold text-slate-900">
              Drop the purchase contract PDF here, or click to choose
            </p>
            <p className="text-xs sm:text-sm text-slate-500 mt-1">
              Supports multi-size tables and single-quantity tables automatically
            </p>
          </div>

          {status.text && (
            <div
              className={`mt-4 flex items-center gap-2 text-sm font-medium ${
                status.type === 'warn'
                  ? 'text-rose-600'
                  : status.type === 'ok'
                  ? 'text-emerald-600'
                  : 'text-slate-600'
              }`}
            >
              {status.type === 'warn' && <AlertTriangle className="w-4 h-4 shrink-0" />}
              {status.type === 'ok' && <CheckCircle2 className="w-4 h-4 shrink-0" />}
              <span>{status.text}</span>
            </div>
          )}
        </div>

        {/* Main Workspace (shown once PDF rows exist) */}
        {rows.length > 0 && (
          <>
            {/* 1. SampleNo Groups */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-5">
              <div className="flex flex-wrap items-center justify-between gap-3 pb-4 border-b border-slate-100">
                <div className="flex items-center gap-2.5">
                  <div className="w-8 h-8 rounded-lg bg-indigo-50 text-indigo-600 flex items-center justify-center">
                    <Layers className="w-4 h-4" />
                  </div>
                  <div>
                    <h2 className="text-base font-bold text-slate-900">1. SampleNo Groups</h2>
                    <p className="text-xs text-slate-500">
                      Assign which contract items share each SampleNo.
                    </p>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2.5">
                  <label className="inline-flex items-center gap-2 text-xs font-semibold text-slate-600 bg-slate-50 border border-slate-200 px-3 py-1.5 rounded-xl">
                    <span>How many SampleNo:</span>
                    <input
                      type="number"
                      min={1}
                      max={50}
                      value={snoGroups.length}
                      onChange={(e) => setGroupCount(e.target.value)}
                      className="w-16 px-2 py-1 text-center font-mono font-bold text-slate-900 bg-white border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                    />
                  </label>
                  <button
                    type="button"
                    onClick={() => setGroupCount(snoGroups.length + 1)}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition-colors"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Add SampleNo
                  </button>
                  <button
                    type="button"
                    onClick={handleAutoGroupByPrice}
                    title="Group items automatically by unit price"
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-indigo-50 hover:bg-indigo-100 text-indigo-700 border border-indigo-200/80 transition-colors"
                  >
                    <Sparkles className="w-3.5 h-3.5" />
                    Group by price
                  </button>
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                {snoGroups.map((grp, gIdx) => {
                  const pal = PALETTE[gIdx % PALETTE.length];
                  const selRows = rows.filter((r) => grp.pids.includes(r.pid));
                  const selQty = selRows.reduce((a, r) => a + (Number(r.qty) || 0), 0);

                  return (
                    <div
                      key={grp.id}
                      style={{ borderLeftColor: pal.border }}
                      className="rounded-xl bg-slate-50/70 border border-slate-200 border-l-4 p-4 flex flex-col gap-3"
                    >
                      <div className="flex items-center justify-between gap-2">
                        <span className="text-sm font-bold" style={{ color: pal.border }}>
                          SampleNo #{gIdx + 1}
                        </span>
                        <span className="text-xs font-mono font-semibold bg-white border border-slate-200 text-slate-600 px-2.5 py-0.5 rounded-full">
                          <strong className="text-slate-900">{grp.pids.length}</strong> item
                          {grp.pids.length === 1 ? '' : 's'} ·{' '}
                          <strong className="text-slate-900">{selQty.toLocaleString()}</strong> pcs
                        </span>
                      </div>

                      <div className="flex items-center gap-2">
                        <input
                          type="text"
                          placeholder="Enter SampleNo (e.g. OFF002982)"
                          value={grp.sno}
                          onChange={(e) => updateGroupSno(grp.id, e.target.value)}
                          className="flex-1 px-3 py-2 text-sm font-mono font-semibold rounded-xl bg-white border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                        />
                        {snoGroups.length > 1 && (
                          <button
                            type="button"
                            onClick={() => removeGroup(grp.id)}
                            title="Remove this SampleNo group"
                            className="p-2 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded-lg transition-colors"
                          >
                            <Trash2 className="w-4 h-4" />
                          </button>
                        )}
                      </div>

                      <div className="flex flex-wrap gap-1.5">
                        <button
                          type="button"
                          onClick={() => selectAllInGroup(grp.id)}
                          className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-white border border-slate-200 text-slate-600 hover:border-indigo-400 hover:text-indigo-600 transition-colors"
                        >
                          Select all
                        </button>
                        <button
                          type="button"
                          onClick={() => selectUnassignedInGroup(grp.id)}
                          className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-white border border-slate-200 text-slate-600 hover:border-indigo-400 hover:text-indigo-600 transition-colors"
                        >
                          Select unassigned
                        </button>
                        <button
                          type="button"
                          onClick={() => clearPicksInGroup(grp.id)}
                          className="px-2.5 py-1 rounded-lg text-[11px] font-semibold bg-white border border-slate-200 text-slate-600 hover:border-indigo-400 hover:text-indigo-600 transition-colors"
                        >
                          Clear picks
                        </button>
                      </div>

                      <div className="space-y-1.5 max-h-48 overflow-y-auto pr-1">
                        {portions.map((p) => {
                          const pRows = rows.filter((r) => r.pid === p.pid);
                          const itemLabel = (pRows[0] && pRows[0].item) || p.origItem;
                          const priceVal =
                            pRows[0] && pRows[0].price != null ? pRows[0].price : '';
                          const isChecked = grp.pids.includes(p.pid);
                          const otherIdx = snoGroups.findIndex(
                            (o, oi) => oi !== gIdx && o.pids.includes(p.pid)
                          );

                          return (
                            <label
                              key={p.pid}
                              style={
                                isChecked
                                  ? { borderColor: pal.border, backgroundColor: pal.bg }
                                  : undefined
                              }
                              className={`flex items-center gap-2.5 px-2.5 py-2 rounded-lg border text-xs font-medium cursor-pointer select-none transition-colors ${
                                isChecked
                                  ? 'text-slate-900 font-semibold'
                                  : otherIdx >= 0
                                  ? 'bg-white/60 border-slate-200 text-slate-400'
                                  : 'bg-white border-slate-200 text-slate-700 hover:border-indigo-300'
                              }`}
                            >
                              <input
                                type="checkbox"
                                checked={isChecked}
                                onChange={(e) => togglePidInGroup(grp.id, p.pid, e.target.checked)}
                                style={{ accentColor: pal.border }}
                                className="w-4 h-4 rounded cursor-pointer"
                              />
                              <span className="flex-1 truncate" title={`${p.index}. ${itemLabel}`}>
                                {p.index}. {itemLabel}
                              </span>
                              <span className="font-mono text-[11px] text-slate-500 shrink-0">
                                {priceVal !== '' ? `$${priceVal} · ` : ''}
                                {pRows.length}r{otherIdx >= 0 ? ` (#${otherIdx + 1})` : ''}
                              </span>
                            </label>
                          );
                        })}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* 2. Portions Summary (Bulk Edit Each Item) */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-5">
              <div className="flex flex-wrap items-center justify-between gap-2 pb-4 border-b border-slate-100">
                <div className="flex items-center gap-2.5">
                  <div className="w-8 h-8 rounded-lg bg-emerald-50 text-emerald-600 flex items-center justify-center">
                    <Package className="w-4 h-4" />
                  </div>
                  <div>
                    <h2 className="text-base font-bold text-slate-900">
                      2. Portions Summary (Bulk Edit Each Item)
                    </h2>
                    <p className="text-xs text-slate-500">
                      Edits in any card immediately update every row in that item section.
                    </p>
                  </div>
                </div>
              </div>

              <div className="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-4">
                {portions.map((p) => {
                  const pRows = rows.filter((r) => r.pid === p.pid);
                  const sampleRow = pRows[0] || {};
                  const ck = `${(sampleRow.sno || '').trim()}||${
                    sampleRow.price !== null &&
                    sampleRow.price !== undefined &&
                    sampleRow.price !== ''
                      ? String(sampleRow.price)
                      : ''
                  }`;
                  const cInfo = colorMap.get(ck);
                  const pal = cInfo ? cInfo.pal : PALETTE[0];
                  const currentItem = sampleRow.item || p.origItem;
                  const totQty = pRows.reduce((a, r) => a + (Number(r.qty) || 0), 0);

                  const getUniformVal = (key) => {
                    const vals = [...new Set(pRows.map((r) => r[key] ?? ''))];
                    return vals.length === 1 ? vals[0] : '';
                  };

                  return (
                    <div
                      key={p.pid}
                      style={{ borderTopColor: pal.border }}
                      className="rounded-xl bg-slate-50/70 border border-slate-200 border-t-4 p-4 space-y-3"
                    >
                      <div className="flex items-start justify-between gap-2 pb-2.5 border-b border-slate-200/80">
                        <div className="text-sm font-bold text-slate-900 break-words">
                          {p.index}. {currentItem}
                        </div>
                        <span
                          style={{ borderColor: pal.border }}
                          className="text-xs font-mono font-semibold bg-white border px-2.5 py-0.5 rounded-full text-slate-600 shrink-0"
                        >
                          <strong className="text-slate-900">{pRows.length}</strong> rows ·{' '}
                          <strong className="text-slate-900">{totQty.toLocaleString()}</strong> pcs
                        </span>
                      </div>

                      {(p.psrc === 'calc' || p.pflag) && (
                        <div className="text-xs font-semibold text-rose-600 bg-rose-50 border border-rose-200 rounded-lg px-2.5 py-1.5">
                          {p.psrc === 'calc'
                            ? 'Price missing in PDF; calculated as amount ÷ qty. Verify value.'
                            : 'Price × qty differs from PDF amount. Verify value.'}
                        </div>
                      )}

                      <div className="grid grid-cols-2 gap-2.5">
                        <label className="block text-[11px] font-semibold text-slate-600">
                          Colour (all rows)
                          <input
                            type="text"
                            placeholder="e.g. NAVY / BLACK"
                            value={getUniformVal('color')}
                            onChange={(e) => updatePortionField(p.pid, 'color', e.target.value)}
                            className="mt-1 w-full px-2.5 py-1.5 text-xs rounded-lg bg-white border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </label>

                        <label className="block text-[11px] font-semibold text-slate-600">
                          SampleNo (all rows)
                          <input
                            type="text"
                            placeholder="e.g. OFF002982"
                            value={getUniformVal('sno')}
                            onChange={(e) => updatePortionField(p.pid, 'sno', e.target.value)}
                            className="mt-1 w-full px-2.5 py-1.5 text-xs font-mono rounded-lg bg-white border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </label>

                        <label className="block text-[11px] font-semibold text-slate-600">
                          Item name
                          <input
                            type="text"
                            placeholder={p.origItem}
                            value={getUniformVal('item')}
                            onChange={(e) => updatePortionField(p.pid, 'item', e.target.value)}
                            className="mt-1 w-full px-2.5 py-1.5 text-xs rounded-lg bg-white border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </label>

                        <label className="block text-[11px] font-semibold text-slate-600">
                          Order number
                          <input
                            type="text"
                            placeholder="e.g. BA05W00487-B07A"
                            value={getUniformVal('order')}
                            onChange={(e) => updatePortionField(p.pid, 'order', e.target.value)}
                            className="mt-1 w-full px-2.5 py-1.5 text-xs font-mono rounded-lg bg-white border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </label>

                        <label className="block text-[11px] font-semibold text-slate-600">
                          Price
                          <input
                            type="number"
                            step="any"
                            placeholder="0.00"
                            value={getUniformVal('price')}
                            onChange={(e) =>
                              updatePortionField(p.pid, 'price', e.target.value, true)
                            }
                            className="mt-1 w-full px-2.5 py-1.5 text-xs font-mono rounded-lg bg-white border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </label>

                        <label className="block text-[11px] font-semibold text-slate-600">
                          Size / spec (override)
                          <input
                            type="text"
                            placeholder="Keep existing sizes"
                            value={getUniformVal('size')}
                            onChange={(e) => updatePortionField(p.pid, 'size', e.target.value)}
                            className="mt-1 w-full px-2.5 py-1.5 text-xs rounded-lg bg-white border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          />
                        </label>
                      </div>
                    </div>
                  );
                })}
              </div>

              {/* Global Base & Price Unit */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-4 pt-2">
                <label className="block text-xs font-semibold text-slate-600">
                  Base unit (apply to all rows)
                  <input
                    type="text"
                    value={defaultBase}
                    onChange={(e) => {
                      const val = e.target.value;
                      setDefaultBase(val);
                      setRows((prev) => prev.map((r) => ({ ...r, base: val })));
                    }}
                    className="mt-1.5 w-full px-3.5 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </label>

                <label className="block text-xs font-semibold text-slate-600">
                  Price unit (apply to all rows)
                  <input
                    type="text"
                    value={defaultPunit}
                    onChange={(e) => {
                      const val = e.target.value;
                      setDefaultPunit(val);
                      setRows((prev) => prev.map((r) => ({ ...r, punit: val })));
                    }}
                    className="mt-1.5 w-full px-3.5 py-2 text-sm font-mono rounded-xl bg-slate-50 border border-slate-200 focus:bg-white focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                  />
                </label>
              </div>
            </div>

            {/* 3. Data Grid, Column Controls & Excel Export */}
            <div className="bg-white rounded-2xl border border-slate-200/90 p-5 sm:p-6 shadow-xs space-y-4">
              {/* Advanced Excel Column Mapping */}
              <div className="border border-slate-200/80 rounded-xl bg-slate-50/60 p-3.5">
                <button
                  type="button"
                  onClick={() => setShowAdvanced((v) => !v)}
                  className="flex items-center gap-2 text-xs font-bold text-slate-700 hover:text-indigo-600 transition-colors"
                >
                  <SlidersHorizontal className="w-3.5 h-3.5" />
                  <span>
                    {showAdvanced ? 'Hide' : 'Show'} Advanced: Choose which Excel column each field
                    goes into
                  </span>
                </button>

                {showAdvanced && (
                  <div className="mt-3 pt-3 border-t border-slate-200/80 space-y-3">
                    <div className="grid grid-cols-1 sm:grid-cols-2 md:grid-cols-3 gap-3">
                      {FIELDS.map(([k, lab]) => (
                        <label key={k} className="block text-xs font-semibold text-slate-600">
                          {lab}
                          <select
                            value={colMap[k]}
                            onChange={(e) => {
                              const nextVal = +e.target.value;
                              setColMap((prev) => ({ ...prev, [k]: nextVal }));
                              setSkipCols((prev) => ({ ...prev, [k]: nextVal === -1 }));
                            }}
                            className="mt-1 w-full px-3 py-1.5 text-xs font-mono rounded-xl bg-white border border-slate-200 focus:outline-none focus:ring-2 focus:ring-indigo-500/30"
                          >
                            <option value={-1}>Don’t export</option>
                            {H1.map((h, i) => (
                              <option key={`${h}_${i}`} value={i}>
                                {colLetter(i)} – {h}
                              </option>
                            ))}
                          </select>
                        </label>
                      ))}
                    </div>
                    {duplicateMapWarning && (
                      <p className="text-xs font-semibold text-rose-600">{duplicateMapWarning}</p>
                    )}
                  </div>
                )}
              </div>

              {/* Column Actions Bar */}
              <div className="flex flex-wrap items-center gap-2 p-3 rounded-xl bg-slate-50 border border-slate-200/80">
                <span className="text-xs font-bold text-slate-700 mr-1">Column actions:</span>
                {FIELDS.map(([key, label]) => {
                  const skipped = skipCols[key];
                  return (
                    <div
                      key={key}
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1 rounded-lg bg-white border border-slate-200 text-xs font-semibold ${
                        skipped ? 'opacity-50 line-through' : 'text-slate-700'
                      }`}
                    >
                      <span>{label}</span>
                      <button
                        type="button"
                        onClick={() => clearColumn(key)}
                        title={`Clear all values in ${label}`}
                        className="px-1.5 py-0.5 text-[11px] rounded bg-slate-100 hover:bg-rose-50 hover:text-rose-600 text-slate-600 transition-colors"
                      >
                        Clear
                      </button>
                      <button
                        type="button"
                        onClick={() =>
                          setSkipCols((prev) => ({ ...prev, [key]: !prev[key] }))
                        }
                        title={
                          skipped
                            ? `Include ${label} in Excel export`
                            : `Skip ${label} in Excel export`
                        }
                        className="px-1.5 py-0.5 text-[11px] rounded bg-slate-100 hover:bg-indigo-50 hover:text-indigo-600 text-slate-600 transition-colors"
                      >
                        {skipped ? 'Include' : 'Skip'}
                      </button>
                    </div>
                  );
                })}
              </div>

              {/* Color Legend Bar */}
              <div className="flex flex-wrap items-center gap-2 p-3 rounded-xl bg-slate-50 border border-slate-200/80 text-xs">
                <span className="font-bold text-slate-700">
                  Row color groups (SampleNo + Price):
                </span>
                {[...colorMap.entries()].map(([key, info]) => {
                  const [sno, pr] = key.split('||');
                  const count = rows.filter(
                    (r) =>
                      `${(r.sno || '').trim()}||${
                        r.price !== null && r.price !== undefined && r.price !== ''
                          ? String(r.price)
                          : ''
                      }` === key
                  ).length;

                  return (
                    <span
                      key={key}
                      style={{
                        backgroundColor: info.pal.bg,
                        borderColor: info.pal.border,
                      }}
                      className="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full border font-semibold text-slate-800"
                    >
                      <span
                        className="w-2.5 h-2.5 rounded-full inline-block"
                        style={{ backgroundColor: info.pal.border }}
                      />
                      <span className="font-mono">
                        {sno || 'No SampleNo'} · {pr !== '' ? `$${pr}` : 'No Price'} ({count} rows)
                      </span>
                    </span>
                  );
                })}
              </div>

              {/* Summary & Action Buttons */}
              <div className="flex flex-wrap items-center justify-between gap-3 pt-1">
                <div className="text-xs sm:text-sm text-slate-600">
                  <strong className="font-mono text-slate-900">{rows.length}</strong> total rows ·{' '}
                  <strong className="font-mono text-slate-900">{uniqueItemCount}</strong> items ·{' '}
                  <strong className="font-mono text-slate-900">{totalQty.toLocaleString()}</strong>{' '}
                  pcs ·{' '}
                  {warnCount ? (
                    <span className="text-rose-600 font-semibold">
                      {warnCount} row total(s) differ from PDF; verify before exporting
                    </span>
                  ) : (
                    <span className="text-emerald-600 font-semibold">
                      row totals match the PDF
                    </span>
                  )}
                </div>

                <div className="flex items-center gap-2.5">
                  <button
                    type="button"
                    onClick={addRow}
                    className="inline-flex items-center gap-1.5 px-3.5 py-2 rounded-xl text-xs font-semibold bg-slate-900 hover:bg-indigo-600 text-white transition-colors"
                  >
                    <Plus className="w-3.5 h-3.5" />
                    Add row
                  </button>
                  <button
                    type="button"
                    onClick={handleDownloadExcel}
                    disabled={!rows.length}
                    className="inline-flex items-center gap-2 px-4 py-2 rounded-xl text-xs sm:text-sm font-semibold bg-emerald-600 hover:bg-emerald-700 disabled:opacity-45 text-white shadow-xs transition-colors"
                  >
                    <FileSpreadsheet className="w-4 h-4" />
                    Download G-offset.xlsx
                  </button>
                </div>
              </div>

              {/* Editable Responsive Table */}
              <div className="overflow-x-auto max-h-[580px] overflow-y-auto rounded-xl border border-slate-200">
                <table className="border-collapse table-fixed w-max min-w-full text-sm">
                  <colgroup>
                    {FIELDS.map(([k]) => (
                      <col key={k} style={{ width: `${colWidths[k] || 130}px` }} />
                    ))}
                    <col style={{ width: '44px' }} />
                  </colgroup>
                  <thead>
                    <tr className="bg-slate-50/95 border-b border-slate-200">
                      {FIELDS.map(([k, lab]) => (
                        <th
                          key={k}
                          className="sticky top-0 z-10 bg-slate-50/95 px-2.5 py-2.5 text-left font-bold text-xs text-slate-700 border-r border-slate-200 select-none"
                        >
                          <div className="flex items-center justify-between gap-1 overflow-hidden">
                            <span className="truncate" title={lab}>
                              {lab}
                            </span>
                            <button
                              type="button"
                              onClick={() => clearColumn(k)}
                              title={`Clear entire ${lab} column`}
                              className="px-1.5 py-0.5 text-[10px] font-semibold rounded bg-white border border-slate-200 text-slate-500 hover:text-rose-600 hover:border-rose-300 transition-colors shrink-0"
                            >
                              Clear
                            </button>
                          </div>
                          <div className="text-[11px] font-mono font-normal text-slate-400 mt-0.5 truncate">
                            {skipCols[k] || colMap[k] < 0
                              ? 'Skipped (not exported)'
                              : `Excel col ${colLetter(colMap[k])}`}
                          </div>
                          <div
                            onPointerDown={(e) => startResize(e, k)}
                            onDoubleClick={(e) => {
                              e.stopPropagation();
                              setColWidths((prev) => ({
                                ...prev,
                                [k]: DEFAULT_COL_W[k] || 130,
                              }));
                            }}
                            title="Drag to resize column (double-click to reset)"
                            className="absolute top-0 right-0 w-1.5 h-full cursor-col-resize hover:bg-indigo-500/60"
                          />
                        </th>
                      ))}
                      <th className="sticky top-0 z-10 bg-slate-50/95 w-11" />
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {rows.map((r, idx) => {
                      const ck = `${(r.sno || '').trim()}||${
                        r.price !== null && r.price !== undefined && r.price !== ''
                          ? String(r.price)
                          : ''
                      }`;
                      const info = colorMap.get(ck);
                      const rowStyle = info
                        ? {
                            backgroundColor: info.pal.bg,
                            borderLeft: `4px solid ${info.pal.border}`,
                          }
                        : undefined;

                      const cellSpecs = [
                        ['sno', r.sno ?? '', false, true],
                        ['color', (r.color ?? '').replace(/\n/g, ' '), false, false],
                        ['order', r.order ?? '', false, true],
                        ['size', r.size ?? '', false, true],
                        ['item', r.item ?? '', false, false],
                        ['qty', r.qty ?? '', true, true],
                        ['base', r.base ?? '', false, true],
                        ['price', r.price ?? '', true, true],
                        ['punit', r.punit ?? '', false, true],
                      ];

                      return (
                        <tr key={r.id || idx} style={rowStyle} className="hover:brightness-95">
                          {cellSpecs.map(([key, val, isNum, isMono]) => {
                            const isSkipped = skipCols[key] || colMap[key] < 0;
                            return (
                              <td
                                key={key}
                                className={`px-1.5 py-1 border-r border-slate-200/70 ${
                                  isSkipped ? 'opacity-40' : ''
                                }`}
                              >
                                <input
                                  type={isNum ? 'number' : 'text'}
                                  step={isNum ? 'any' : undefined}
                                  value={val}
                                  aria-label={`${key} row ${idx + 1}`}
                                  onChange={(e) => updateRowCell(r.id, key, e.target.value)}
                                  className={`w-full px-2 py-1 text-xs sm:text-sm rounded-md bg-transparent border border-transparent hover:border-indigo-300/60 hover:bg-white/60 focus:bg-white focus:border-indigo-500 focus:outline-none ${
                                    isNum ? 'text-right font-semibold' : ''
                                  } ${isMono ? 'font-mono' : ''}`}
                                />
                              </td>
                            );
                          })}
                          <td className="px-1 py-1 text-center">
                            <button
                              type="button"
                              onClick={() => deleteRow(r.id)}
                              title="Delete row"
                              className="p-1 text-slate-400 hover:text-rose-600 hover:bg-rose-50 rounded transition-colors"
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
          </>
        )}
      </div>
    </div>
  );
}

export const TOOL_META = {
  paths: ['/tools/handa-g-offset'],
};