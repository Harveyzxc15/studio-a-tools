/* 2027 預算即時面板（STUDIO A 北區）
 * 跑在 budget2027 網站頁面裡（MAIN world），直接用網站自己的 calc／actSeries／q26full 算，口徑跟網站一致。
 * ⚠️ 只讀：不呼叫 flush／postJ／save。只包一層 save() 偵測「使用者改了格子」來重算、計數、記錄。
 * 唯一的網路請求：「版本比較」分頁按下某個版本時，用網站自己的 getJ 讀一次 /api/version（GET，跟網站「打開看」一樣）。
 * 試算＝暫時把 INP[店] 換成試算版本算完立刻換回，不會進網站的存檔佇列。
 */
(() => {
'use strict';
if (window.__B27P) return; window.__B27P = true;

const HOSTG = [['iPhone', ['iPhone']], ['iPad', ['iPad']], ['Mac', ['CPU', 'NB']], ['Watch', ['Watch']], ['AirPods', ['AirPods']]];
const CATG = [...HOSTG, ['Apple週邊', ['Apple週邊']], ['副廠', ['副廠週邊']], ['AC', ['Apple CARE佣金']], ['認證機', ['SA認證機']]];
const EXTRA = [['SA', ['SA CARE']]];   // 只算不顯示成欄：AC 成長的提示要對照 2026 的 SA CARE（2027 SA 停賣、改賣 AC）
const ALLHOST = HOSTG.flatMap(g => g[1]);
const MM = [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12];
const DEF = { tgt: { 微風: 3.5, 羅東: 3.5, 士林: 5, 高島屋: 5, 阿波羅: 5.5, 美麗華: 5.5 }, region: 5, gpDrop: 1, dec: 85, decTol: 2, cnyTol: 2, wqWarn: 3000, pGrow: 0, mShift: 10, grMax: 5.5 };
let CFG;
try { const o = JSON.parse(localStorage.getItem('b27p_cfg') || '{}'); CFG = { ...DEF, ...o, tgt: { ...DEF.tgt, ...(o.tgt || {}) } }; } catch (e) { CFG = structuredClone(DEF); }
const saveCfg = () => { try { localStorage.setItem('b27p_cfg', JSON.stringify(CFG)); } catch (e) {} };

let TRIAL = {};      // 店 → {field: value}（只在記憶體）
let TRIAL_LOG = [];  // 加入過的建議說明
let NOTICE = '';     // 一次性提示（例：試算因網站重新載入被清除）
let TAB = 'ov', OPEN_STORE = null, COLLAPSED = false;
const TABS = ['ov', 'cat', 'sug', 'fix', 'trial', 'cmp', 'log', 'an', 'cfg'];
try { const u = JSON.parse(localStorage.getItem('b27p_ui') || '{}'); if (TABS.includes(u.tab)) TAB = u.tab; COLLAPSED = !!u.col; } catch (e) {}
const saveUi = () => { try { localStorage.setItem('b27p_ui', JSON.stringify({ tab: TAB, col: COLLAPSED })); } catch (e) {} };

/* ---------- 網站資料存取 ---------- */
const ready = () => { try { return !!(D && D.base && Array.isArray(D.base.stores) && typeof calc === 'function' && typeof actSeries === 'function' && typeof q26full === 'function' && stores().length); } catch (e) { return false; } };
const stores = () => D.base.stores.filter(s => (s.lines || []).some(l => l.kind === 'qty' && ALLHOST.includes(l.category)));
const S = a => MM.reduce((t, m) => t + (+((a || [])[m]) || 0), 0);
const withI = (n, I, fn) => { if (!I) return fn(); const o = INP[n]; INP[n] = I; try { return fn(); } finally { INP[n] = o; } };
const curI = n => ({ ...(INP[n] || {}), ...(TRIAL[n] || {}) });
const hasTrial = n => n ? Object.keys(TRIAL[n] || {}).length > 0 : Object.values(TRIAL).some(x => Object.keys(x).length);
// 跟網站 num() 同規則：空白或讀不出數字就用預設（"1,200" 網站讀成 1，這裡也一樣）
const pnum = (v, fb) => { if (v === undefined || v === null || v === '') return fb; const x = parseFloat(v); return isNaN(x) ? fb : x; };
const effQ = (I, l, m) => Math.max(0, pnum(I['qty:' + l.key + ':' + m], qtyDef(l, m)));
const effA = (I, l, m) => Math.max(0, pnum(I['att:' + l.key + ':' + m], attDef(l, m)));
const hostLines = (s, cs) => s.lines.filter(l => l.kind === 'qty' && cs.includes(l.category) && !/^(amt_|x_)/.test(l.key));

function cat26(s, cs) { let rev = 0, gp = 0, q = 0;
  for (const l of s.lines) { if (!cs.includes(l.kind === 'amount' ? '其他' : l.category)) continue; const a = l.act26 || {}; rev += +a.rev || 0; gp += +a.adj || 0; if (l.kind === 'qty') q += q26full(l); }
  for (const c of cs) for (const v of Object.values((s.cat_h2 || {})[c] || {})) { rev += +v.rev || 0; gp += +v.gp_op || 0; }
  return { rev, gp, q }; }

function stat(s, I) {
  const n = s.store, r = withI(n, I, () => calc(s)), a = actSeries([s], 2026);
  const o = { n, s, r, rev27: S(r.rev), gp27: S(r.margin), op27: S(r.op), rev26: S(a.rev), gp26: S(a.margin), op26: S(a.op), pre27: S(r.pre), pre26: S(a.pre),
    negM: MM.filter(m => (+r.op[m] || 0) < 0), negPM: MM.filter(m => (+r.pre[m] || 0) < 0),
    dec: +a.rev[12] || 0, decO: +((((s._o || {}).h26) || s.h26 || {}).revenue || {})[12] || 0, cats: {} };
  for (const [g, cs] of [...CATG, ...EXTRA]) { const c = cat26(s, cs); let rev = 0, gp = 0, q = 0;
    for (const k of cs) { const C = r.cat[k]; if (C) { rev += S(C.rev); gp += S(C.gp) + S(C.mdf); } }
    for (const l of s.lines) if (l.kind === 'qty' && cs.includes(l.category) && r.line[l.key]) q += S(r.line[l.key].qty);
    o.cats[g] = { q26: c.q, rev26: c.rev, gp26: c.gp, q27: q, rev27: rev, gp27: gp }; }
  // 3PP 搭售率＝副廠營收 ÷ 分母品類（x_3p 的 denom）營收；兩年同一算法
  const p3 = s.lines.find(l => l.key === 'x_3p'), dc = p3 ? p3.denom || [] : [];
  o.att = { p3n26: o.cats['副廠'].rev26, p3d26: dc.length ? cat26(s, dc).rev : 0, p3n27: o.cats['副廠'].rev27, p3d27: dc.reduce((t, c) => t + S((r.cat[c] || {}).rev), 0) };
  o.gr = o.rev27 / o.rev26 - 1; o.tg = tgt(n) / 100; o.gap = o.rev26 * (1 + o.tg) - o.rev27;
  return o; }
const tgt = n => CFG.tgt[n] ?? CFG.region;
// 保固合計＝AC＋SA CARE（2027 SA CARE 停賣、改賣 AC）；要跟主機台數同步成長（主機台數衰退時至少不為負）
const HOSTK = ['iPhone', 'iPad', 'Mac', 'Watch', 'AirPods'];
const warr = o => { const z = { rev26: 0, rev27: 0 }, ac = o.cats.AC || z, sa = o.cats.SA || z, w26 = ac.rev26 + sa.rev26, w27 = ac.rev27 + sa.rev27; let q6 = 0, q7 = 0;
  for (const g of HOSTK) { const c = o.cats[g]; if (c) { q6 += c.q26; q7 += c.q27; } }
  const hg = q6 ? q7 / q6 - 1 : NaN, g = w26 ? w27 / w26 - 1 : NaN, need = Math.max(0, isFinite(hg) ? hg : 0);
  return { w26, w27, g, hg, need, ok: isFinite(g) && g >= need - 1e-4, short: Math.max(0, w26 * (1 + need) - w27), ac }; };
const total = rows => { const t = { rev27: 0, gp27: 0, op27: 0, rev26: 0, gp26: 0, op26: 0, pre27: 0, pre26: 0, dec: 0, decO: 0, cats: {}, negM: [], negPM: [], att: { p3n26: 0, p3d26: 0, p3n27: 0, p3d27: 0 } };
  for (const r of rows) { for (const k of ['rev27', 'gp27', 'op27', 'rev26', 'gp26', 'op26', 'pre27', 'pre26', 'dec', 'decO']) t[k] += r[k];
    if (r.att) for (const k of ['p3n26', 'p3d26', 'p3n27', 'p3d27']) t.att[k] += r.att[k];
    for (const [g, c] of Object.entries(r.cats)) { const x = t.cats[g] ||= { q26: 0, rev26: 0, gp26: 0, q27: 0, rev27: 0, gp27: 0 }; for (const k in c) x[k] += c[k]; } }
  t.gr = t.rev27 / t.rev26 - 1; t.tg = CFG.region / 100; t.gap = t.rev26 * (1 + t.tg) - t.rev27; return t; };

/* ---------- 建議：每多一台的營收／毛利（含連動的 AC+、副廠、折扣） ---------- */
function marg(s, I, cs) {
  const n = s.store, b = withI(n, I, () => calc(s)), J = { ...I }; let dq = 0;
  for (const l of hostLines(s, cs)) for (const m of MM) { const v = effQ(I, l, m); if (v > 0) { J['qty:' + l.key + ':' + m] = String(v * 1.05); dq += v * 0.05; } }
  if (!dq) return null; const r = withI(n, J, () => calc(s));
  return { dRev: (S(r.rev) - S(b.rev)) / dq, dGp: (S(r.margin) - S(b.margin)) / dq, dOp: (S(r.op) - S(b.op)) / dq, Q: dq / 0.05 }; }
// 把 N 台按目前各品項各月的比例分下去（最大餘數法），回傳要改的格子
function distribute(s, I, cs, N) {
  const cells = []; for (const l of hostLines(s, cs)) for (const m of MM) cells.push({ l, m, v: effQ(I, l, m) });
  const T = cells.reduce((t, c) => t + c.v, 0); if (!T) return {}; const NT = Math.max(0, T + N);
  const raw = cells.map(c => c.v * NT / T), fl = raw.map(Math.floor); let rem = NT - fl.reduce((a, b) => a + b, 0);
  raw.map((x, i) => [x - fl[i], i]).sort((a, b) => b[0] - a[0]).forEach(([, i]) => { if (rem > 0) { fl[i]++; rem--; } });
  const ch = {}; cells.forEach((c, i) => { if (fl[i] !== c.v) ch['qty:' + c.l.key + ':' + c.m] = String(fl[i]); }); return ch; }
function suggest(s) {
  const n = s.store, I = curI(n), base = stat(s, I), out = [], MG = {};
  for (const [g, cs] of [['全主機等比', ALLHOST], ...HOSTG]) MG[g] = marg(s, I, cs);
  const mix = mixSuggest(s, I, base, MG), models = modelSuggest(s, I, base, unitMap(s, I));
  if (Math.abs(base.gr - base.tg) < 0.001) return { base, opts: [], mix, models };   // 差 0.1pt 內算對準
  for (const [g, cs] of [['全主機等比', ALLHOST], ...HOSTG]) {
    const mg = MG[g]; if (!mg || mg.dRev <= 0) continue;
    let N = Math.round(base.gap / mg.dRev); if (!N) continue;
    let ch = distribute(s, I, cs, N), after = stat(s, { ...I, ...ch });
    const N2 = N + Math.round(after.gap / mg.dRev);   // 四捨五入、各品項單價不同造成的落差：再修正一次
    if (N2 !== N && N2) { const ch2 = distribute(s, I, cs, N2), a2 = stat(s, { ...I, ...ch2 }); if (Math.abs(a2.gap) < Math.abs(after.gap)) { N = N2; ch = ch2; after = a2; } }
    if (!Object.keys(ch).length) continue;
    out.push({ g, N, Q: mg.Q, perUnit: mg.dRev, gpRate: mg.dGp / mg.dRev, ch, after }); }
  const [all, ...rest] = out; rest.sort((a, b) => b.after.gp27 / b.after.rev27 - a.after.gp27 / a.after.rev27);
  return { base, opts: all && all.g === '全主機等比' ? [all, ...rest] : out, mix, models }; }
// 調毛利率：營收大致不變，把全年約 2% 台數從毛利率低的類別換到高的類別，取毛利率提升最多的 3 個
function mixSuggest(s, I, base, MG) {
  const gs = HOSTG.map(([g, cs]) => ({ g, cs, mg: MG[g] })).filter(x => x.mg && x.mg.dRev > 0), mix = [], g0 = base.gp27 / base.rev27;
  for (const A of gs) for (const B of gs) { if (A === B || B.mg.dGp / B.mg.dRev <= A.mg.dGp / A.mg.dRev) continue;
    const x = Math.max(1, Math.round(A.mg.Q * 0.02)), y = Math.round(x * A.mg.dRev / B.mg.dRev); if (y < 1) continue;
    const ch = { ...distribute(s, I, A.cs, -x), ...distribute(s, I, B.cs, y) }; if (!Object.keys(ch).length) continue;
    const after = stat(s, { ...I, ...ch }), d = after.gp27 / after.rev27 - g0; if (d <= 0) continue;
    mix.push({ from: A.g, to: B.g, x, y, ch, after, d }); }
  return mix.sort((a, b) => b.d - a.d).slice(0, 3); }

/* ---------- 同類換機型：每類每月台數不變，低毛利機型的 f 比例照比例換到同類高毛利機型 ---------- */
const MCAT = [['iPhone', ['iPhone']], ['iPad', ['iPad']], ['桌機', ['CPU']], ['筆電', ['NB']], ['Watch', ['Watch']], ['AirPods', ['AirPods']]];
// 每個機型多賣一台的營收／毛利／淨利（含 AC+、副廠等連動）
function unitMap(s, I) { const b = withI(s.store, I, () => calc(s)), U = {};
  for (const l of hostLines(s, ALLHOST)) { const J = { ...I }; let dq = 0; for (const m of MM) { const v = effQ(I, l, m); if (v > 0) { J['qty:' + l.key + ':' + m] = String(v * 1.05); dq += v * 0.05; } }
    if (!dq) continue; const r = withI(s.store, J, () => calc(s)); U[l.key] = { rev: (S(r.rev) - S(b.rev)) / dq, gp: (S(r.margin) - S(b.margin)) / dq, op: (S(r.op) - S(b.op)) / dq }; }
  return U; }
function modelSplit(s, I, U, cs) { const L = hostLines(s, cs).filter(l => U[l.key]), Q = l => MM.reduce((t, m) => t + effQ(I, l, m), 0), tq = L.reduce((t, l) => t + Q(l), 0);
  if (L.length < 2 || !tq) return null; const avg = L.reduce((t, l) => t + Q(l) * U[l.key].gp, 0) / tq;
  const lo = L.filter(l => U[l.key].gp < avg), hi = L.filter(l => U[l.key].gp >= avg); return lo.length && hi.length ? { L, lo, hi, Q } : null; }
function modelShift(s, I, U, cs, f) { const sp = modelSplit(s, I, U, cs); if (!sp) return { ch: {}, moved: 0 }; const { L, lo, hi, Q } = sp, ch = {}; let moved = 0;
  for (const m of MM) { const q = L.map(l => effQ(I, l, m)), T = q.reduce((a, b) => a + b, 0); if (!T) continue;
    const mv = L.reduce((t, l, i) => t + (lo.includes(l) ? q[i] * f : 0), 0); if (!mv) continue;
    let hw = L.reduce((t, l, i) => t + (hi.includes(l) ? q[i] : 0), 0); const wt = i => hw ? q[i] : Q(L[i]); if (!hw) hw = hi.reduce((t, l) => t + Q(l), 0); if (!hw) continue;
    const raw = L.map((l, i) => lo.includes(l) ? q[i] * (1 - f) : q[i] + mv * wt(i) / hw), fl = raw.map(Math.floor); let rem = T - fl.reduce((a, b) => a + b, 0);
    raw.map((x, i) => [x - fl[i], i]).sort((a, b) => b[0] - a[0]).forEach(([, i]) => { if (rem > 0) { fl[i]++; rem--; } });
    L.forEach((l, i) => { if (fl[i] !== q[i]) { ch['qty:' + l.key + ':' + m] = String(fl[i]); if (fl[i] > q[i]) moved += fl[i] - q[i]; } }); }
  return { ch, moved, lo: sp.lo.map(l => l.label), hi: sp.hi.map(l => l.label) }; }
const modelAll = (s, I, U, f) => { let ch = {}, moved = 0; for (const [, cs] of MCAT) { const x = modelShift(s, I, U, cs, f); ch = { ...ch, ...x.ch }; moved += x.moved; } return { ch, moved }; };
function modelSuggest(s, I, base, U) { const f = CFG.mShift / 100, out = [];
  for (const [g, cs] of MCAT) { const x = modelShift(s, I, U, cs, f); if (!Object.keys(x.ch).length) continue; out.push({ g, ...x, after: stat(s, { ...I, ...x.ch }) }); }
  const a = modelAll(s, I, U, f); if (out.length > 1) out.unshift({ g: '全部類別', ...a, after: stat(s, { ...I, ...a.ch }) });
  return out; }

/* ---------- 成長上限＋槓桿求解（AC+、3PP、換機型） ---------- */
const capOK = a => a.gr <= CFG.grMax / 100 + 1e-6;
// 成長超過上限 → 全主機等比減台數壓回上限（AC+／副廠會跟著主機少一點，所以要再一起求解）
function capGrowth(s, J) { let a = stat(s, J); if (capOK(a)) return { J, a, cut: 0 };
  const mg = marg(s, J, ALLHOST); if (!mg || mg.dRev <= 0) return { J, a, cut: 0 }; const over = x => x.rev27 - x.rev26 * (1 + CFG.grMax / 100);
  let N = Math.ceil(over(a) / mg.dRev), K = J;
  for (let i = 0; i < 6; i++) { K = { ...J, ...distribute(s, J, ALLHOST, -N) }; a = stat(s, K); if (capOK(a)) break; N += Math.max(1, Math.ceil(over(a) / mg.dRev)); }
  return { J: K, a, cut: N }; }
// 搭售率整條乘 (1+t)，四捨五入到 0.01，最高 100%
const attLines = (s, re, cat) => s.lines.filter(l => l.kind === 'attach' && (re ? re.test(l.key) : l.category === cat));
function attScale(s, I, L, t) { const J = { ...I }; for (const l of L) for (const m of MM) { const v = effA(I, l, m); if (v > 0) J['att:' + l.key + ':' + m] = String(Math.min(100, Math.round(v * (1 + t) * 100) / 100)); } return J; }
function attEx(s, I, L, t) { const l = L.map(l => [l, MM.reduce((x, m) => x + effA(I, l, m), 0) / 12])[0]; if (!l) return ''; const v = l[1];  /* 第一條＝iPhone（AC+）或副廠 */ return `例：${l[0].label} 平均 ${v.toFixed(1)}% → ${Math.min(100, v * (1 + t)).toFixed(1)}%`; }
// 找最小的 t 讓營業淨利、稅前損益達標（含壓成長）
function solveLever(s, I, mk, tMax) { const run = t => { const c = capGrowth(s, mk(t)); return { ...c, t }; }, ok = t => pNeed(run(t).a) <= 0;
  if (!ok(tMax)) return null; let lo = 0, hi = tMax; for (let i = 0; i < 14; i++) { const m = (lo + hi) / 2; if (ok(m)) hi = m; else lo = m; } return run(hi); }
const diffCh = (I, J) => { const ch = {}; for (const f in J) if (String(J[f] ?? '') !== String(I[f] ?? '')) ch[f] = J[f]; return ch; };

/* ---------- 營業淨利、稅前損益（分攤前）不為負 ---------- */
// 目標：2027 不為負，且不低於 2026 ×（1＋下限成長%）。要補的金額取兩者缺口較大的（稅前＝營業淨利＋業外，同一筆調整兩者一起變）
const pGoal = v26 => Math.max(0, v26 * (1 + CFG.pGrow / 100));
const pNeed = o => Math.max(0, pGoal(o.op26) - o.op27, pGoal(o.pre26) - o.pre27);
function profitFix(s) {
  const I = curI(s.store), base = stat(s, I), need = pNeed(base); if (need <= 0) return { base, need: 0, opts: [] };
  const MG = {}; for (const [g, cs] of [['全主機等比', ALLHOST], ...HOSTG]) MG[g] = marg(s, I, cs);
  const opts = [], gs = HOSTG.map(([g, cs]) => ({ g, cs, mg: MG[g] })).filter(x => x.mg && x.mg.dRev > 0);
  // ⓪ 槓桿：AC+ 搭售率、副廠搭售率、同類換機型；成長超過上限就全主機等比減台數壓回去
  const cutTxt = r => r.cut > 0 ? `；全主機等比 −${r.cut} 台把成長壓在 ${CFG.grMax}%` : '';
  { const L = attLines(s, /^ac_/), r = L.length && solveLever(s, I, t => attScale(s, I, L, t), 1);
    if (r) opts.push({ kind: 'ac', g: `AC+ 搭售率各機型 ×${(1 + r.t).toFixed(3)}（${attEx(s, I, L, r.t)}）${cutTxt(r)}`, ch: diffCh(I, r.J), after: r.a }); }
  { const L = attLines(s, null, '副廠週邊'), r = L.length && solveLever(s, I, t => attScale(s, I, L, t), 1);
    if (r) opts.push({ kind: '3pp', g: `副廠（3PP）搭售率 ×${(1 + r.t).toFixed(3)}（${attEx(s, I, L, r.t)}）${cutTxt(r)}`, ch: diffCh(I, r.J), after: r.a }); }
  { const U = unitMap(s, I), r = solveLever(s, I, f => ({ ...I, ...modelAll(s, I, U, f).ch }), 0.6);
    if (r) opts.push({ kind: 'model', g: `各類低毛利機型的 ${(r.t * 100).toFixed(1)}% 換成同類高毛利機型（共換 ${modelAll(s, I, U, r.t).moved} 台）${cutTxt(r)}`, ch: diffCh(I, r.J), after: r.a }); }
  // ① 換組合：營收大致不變（成長不跑掉），台數換到每台淨利較高的類別；最多換到該類全年 15%
  for (const A of gs) for (const B of gs) { if (A === B) continue; const per = B.mg.dOp * (A.mg.dRev / B.mg.dRev) - A.mg.dOp; if (per <= 0) continue;
    let x = Math.ceil(need / per), ch, after;
    for (let i = 0; i < 6; i++) { if (x > A.mg.Q * 0.15) break; const y = Math.round(x * A.mg.dRev / B.mg.dRev);
      ch = { ...distribute(s, I, A.cs, -x), ...distribute(s, I, B.cs, y) }; after = stat(s, { ...I, ...ch }); const left = pNeed(after); if (left <= 0) { opts.push({ kind: 'mix', g: `${A.g} −${x} 台 → ${B.g} +${y} 台`, ch, after }); break; } x += Math.max(1, Math.ceil(left / per)); } }
  // ② 加台數：成長會跟著變高
  for (const [g, cs] of [['全主機等比', ALLHOST], ...HOSTG]) { const mg = MG[g]; if (!mg || mg.dOp <= 0) continue;
    let N = Math.ceil(need / mg.dOp), ch, after;
    for (let i = 0; i < 6; i++) { ch = distribute(s, I, cs, N); after = stat(s, { ...I, ...ch }); const left = pNeed(after); if (left <= 0) break; N += Math.max(1, Math.ceil(left / mg.dOp)); }
    if (pNeed(after) <= 0) opts.push({ kind: 'add', g: `${g} +${N} 台`, N, Q: mg.Q, dOp: mg.dOp, ch, after }); }
  const mix = opts.filter(o => o.kind === 'mix' && capOK(o.after)).sort((a, b) => Object.keys(a.ch).length - Object.keys(b.ch).length).slice(0, 3);
  const add = opts.filter(o => o.kind === 'add' && capOK(o.after)).sort((a, b) => a.after.rev27 - b.after.rev27);
  const lev = opts.filter(o => ['ac', '3pp', 'model'].includes(o.kind)).sort((a, b) => Object.keys(a.ch).length - Object.keys(b.ch).length);
  return { base, need, opts: [...lev, ...mix, ...add] }; }

/* ---------- 修正清單：2026/12 回到原預估的 N%、過年 1 月佔比 ---------- */
// 12 月：各品項 12 月預計數量乘同一個倍數（在複本上算，不動網站的店資料）
function decFix(s, o) {
  const I = INP[s.store] || {}, goal = CFG.dec / 100 * o.decO, c = structuredClone(s);
  const base = c.lines.filter(l => l.kind === 'qty' && l.proj && l.proj['12'] != null).map(l => [l, pnum(I['f26:qty:' + l.key + ':12'], +l.proj['12'] || 0)]);
  const at = kf => { const J = { ...I }; for (const [l, v] of base) J['f26:qty:' + l.key + ':12'] = String(Math.round(v * kf)); fcApply(c, { ...INP, [s.store]: J }, PAR); return J; };   // fcApply 要整區的輸入（店 → 格子）
  const rev = () => +actSeries([c], 2026).rev[12] || 0;
  let lo = 0.2, hi = 2; for (let i = 0; i < 30; i++) { const m = (lo + hi) / 2; at(m); if (rev() > goal) hi = m; else lo = m; }
  const kf = (lo + hi) / 2, J = at(kf), r12 = rev(), after = withI(s.store, J, () => stat(c));
  return { kf, r12, goal, after, ch: base.map(([l, v]) => [l, v, Math.round(v * kf)]).filter(x => x[1] !== x[2]) }; }
const share12 = a => { const t = (+a.rev[1] || 0) + (+a.rev[2] || 0); return t ? (+a.rev[1] || 0) / t : NaN; };
function cnyInfo(s, r27) { const s25 = share12(actSeries([s], 2025)), s26 = share12(actSeries([s], 2026));
  return { s25, s26, tg: isFinite(s25) ? (s25 + s26) / 2 : s26, s27: share12(r27) }; }
// 過年：1+2 月台數合計不變，各品項 1 月比例一起加減，對到 2025、2026 的中間值
function cnyFix(s, tg) {
  const I = curI(s.store), L = [...hostLines(s, ALLHOST), ...s.lines.filter(l => l.kind === 'qty' && ['apl_acc', 'apl_dev'].includes(l.key))];
  const orig = L.map(l => [effQ(I, l, 1), effQ(I, l, 2)]);
  const mk = d => { const ch = {}; L.forEach((l, i) => { const [j, f] = orig[i], T = j + f; if (!T) return; const nj = Math.round(T * Math.min(.95, Math.max(.05, j / T + d)));
    if (nj !== j) { ch['qty:' + l.key + ':1'] = String(nj); ch['qty:' + l.key + ':2'] = String(T - nj); } }); return ch; };
  const sh = ch => share12(withI(s.store, { ...I, ...ch }, () => calc(s)));
  let lo = -.4, hi = .4; for (let i = 0; i < 22; i++) { const m = (lo + hi) / 2; if (sh(mk(m)) > tg) hi = m; else lo = m; }
  const ch = mk((lo + hi) / 2); return { ch, after: sh(ch) }; }

/* ---------- 異常檢查 ---------- */
const median = a => { const b = [...a].sort((x, y) => x - y), k = b.length; return k ? (k % 2 ? b[(k - 1) / 2] : (b[k / 2 - 1] + b[k / 2]) / 2) : 0; };
function anomalies(rows) {
  const A = []; const add = (sev, n, t) => A.push({ sev, n, t });
  for (const o of rows) { const s = o.s, n = o.n, I = curI(n);
    // 成長、毛利率、12 月
    if (!capOK(o)) add('red', n, `成長 ${pct(o.gr, 2)} 超過上限 ${CFG.grMax}%`);
    if (Math.abs(o.gr - o.tg) > 0.01) add('amber', n, `成長 ${pct(o.gr)}，目標 ${tgt(n)}%（${o.gap > 0 ? '還差 ' + k(o.gap) : '超過 ' + k(-o.gap)} 千）`);
    const g26 = o.gp26 / o.rev26, g27 = o.gp27 / o.rev27;
    if (g27 < g26 - CFG.gpDrop / 100) add('red', n, `毛利率 ${pct(g27, 2)} 比 2026（${pct(g26, 2)}）低超過 ${CFG.gpDrop} 個百分點`);
    if (o.decO) { const d = o.dec / o.decO * 100; if (Math.abs(d - CFG.dec) > CFG.decTol) add(Math.abs(d - CFG.dec) > 5 ? 'red' : 'amber', n, `2026/12 是原預估的 ${d.toFixed(1)}%（設定 ${CFG.dec}%）`); }
    if (pNeed(o) > 0) add('red', n, `營業淨利 ${k(o.op27)} 千（${sg(o.op27 / o.op26 - 1)}）、稅前損益（分攤前）${k(o.pre27)} 千（${sg(o.pre27 / o.pre26 - 1)}），比 2026 低或為負（調整建議最上面有調法）`);
    else if (o.negPM.length) add('amber', n, `稅前損益（分攤前）${o.negPM.join('、')} 月為負`);
    { const W = warr(o); if (!W.ok) add('amber', n, `保固合計（AC＋SA CARE）${sg(W.g)}，低於主機台數成長要求 ${sg(W.need)}，差 ${k(W.short)} 千（拉 AC+ 搭售率）`); }
    const f3 = o.cats['副廠']; if (f3 && f3.rev26 && f3.rev27 / f3.rev26 - 1 > o.gr + 0.05) add('amber', n, `副廠營收 ${pct(f3.rev27 / f3.rev26 - 1)}，比全店成長高 5pt 以上`);
    try { const c = cnyInfo(s, o.r); if (isFinite(c.tg) && isFinite(c.s27) && Math.abs(c.s27 - c.tg) > CFG.cnyTol / 100) add('amber', n, `2027 1 月佔 1+2 月營收 ${pct(c.s27)}，2025／2026 中間值 ${pct(c.tg)}（修正清單有調法）`); } catch (e) {}
    // 主機：新品擠單月、整年一樣、全年持平
    for (const l of hostLines(s, ALLHOST)) { const q = MM.map(m => effQ(I, l, m)), T = q.reduce((a, b) => a + b, 0);
      for (const [a, b] of [[3, 6], [9, 12]]) { const w = q.slice(a - 1, b), t = w.reduce((x, y) => x + y, 0); if (t < 8) continue;
        const mx = Math.max(...w), oth = [...w]; oth.splice(oth.indexOf(mx), 1); const md = median(oth);
        if (mx > 1.5 * Math.max(md, 1) && mx - md >= 3) add('amber', n, `${l.label} ${a}–${b} 月擠在單月：${w.join('／')}`); }
      if (T > 0 && q.every(v => v === q[0]) && q[0] > 0) add('amber', n, `${l.label} 12 個月都是 ${q[0]} 台`);
      const t26 = Math.round(q26full(l)); if (T >= 5 && T === t26 && !['imac', 'macstudio'].includes(l.key)) add('amber', n, `${l.label} 全年 ${T} 台，跟 2026 持平`); }
    // 搭售率：AC+ 單月跟其他月不一樣（可能漏改）、SA CARE 不能賣
    for (const l of s.lines.filter(l => l.kind === 'attach')) { const v = MM.map(m => effA(I, l, m));
      if (l.category === 'SA CARE') { const nz = MM.filter((m, i) => v[i] > 0); if (nz.length) add('red', n, `${l.label} 2027 有填 ${nz.join('、')} 月（2027 不能賣 SA CARE）`); continue; }
      if (!/^ac_/.test(l.key)) continue; const cnt = {}; v.forEach(x => cnt[x] = (cnt[x] || 0) + 1);
      const [mode, mc] = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0]; if (mc < 6) continue;   // 沒有一個主要值（逐月刻意不同）就不檢查
      MM.forEach((m, i) => { if (cnt[v[i]] === 1 && Math.abs(v[i] - +mode) >= 0.5) add('amber', n, `${l.label} ${m} 月 ${v[i]}%（其他 ${mc} 個月是 ${mode}%）`); }); }
  }
  return A; }

/* ---------- 格式 ---------- */
const k = v => Math.round(v / 1000).toLocaleString('en-US');
const pct = (v, d = 1) => (isFinite(v) ? (v * 100).toFixed(d) : '–') + '%';
const sg = (v, d = 1) => isFinite(v) ? (v >= 0 ? '+' : '') + (v * 100).toFixed(d) + '%' : '–';
const esc = t => String(t).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' })[c]);
// 單店：超過目標也算偏離（弱店不該扛太多）；全區（atLeast）：達標就是綠
const light = (o, atLeast) => { const d = o.gr - o.tg; if (!atLeast && o.gr > CFG.grMax / 100 + 1e-6) return 'r'; if (atLeast && d >= 0) return 'g'; return Math.abs(d) <= 0.003 ? 'g' : Math.abs(d) <= 0.01 ? 'y' : 'r'; };
const lbl = (s, f) => { const p = String(f).split(':'); let yr = '';
  if (p[0] === 'f26') { yr = '2026 預計 '; p.shift(); }
  if ((p[0] === 'qty' || p[0] === 'att') && p.length === 3) { const l = s && s.lines.find(x => x.key === p[1]); return `${yr}${l ? l.label : p[1]}｜${p[2]} 月${p[0] === 'att' ? '（搭售率）' : ''}`; }
  return yr + p.join(':'); };
const dpt = (v, d = 2) => isFinite(v) ? (v >= 0 ? '+' : '') + (v * 100).toFixed(d) + 'pt' : '–';
const copyTxt = (txt, btn) => (navigator.clipboard ? navigator.clipboard.writeText(txt) : Promise.reject()).then(() => { if (btn) btn.textContent = '已複製'; }, () => { prompt('複製下面的內容', txt); });
const sObj = n => D.base.stores.find(x => x.store === n);

/* ---------- 寫入額度計數＋改動紀錄（包在 save 上，只記錄，不改網站行為） ---------- */
const utcDay = () => new Date().toISOString().slice(0, 10);   // D1 免費額度每天 UTC 00:00（台灣 08:00）重置
let WQ; try { WQ = JSON.parse(localStorage.getItem('b27p_wq') || '{}'); } catch (e) { WQ = {}; }
const wqFix = () => { if (!WQ || WQ.day !== utcDay()) WQ = { day: utcDay(), cells: 0, loads: 0 }; };
const wqSave = () => { try { localStorage.setItem('b27p_wq', JSON.stringify(WQ)); } catch (e) {} };
wqFix(); WQ.loads++; wqSave();   // 每開一次頁，網站會記一筆 /api/me 存取紀錄
let LOG = [];
function onSave(orig, self, args) {
  const [store, ups] = args; let ok = false; try { ok = typeof canEdit !== 'function' || canEdit(); } catch (e) {}
  const ch = ok && Array.isArray(ups) ? ups.map(u => ({ f: String(u.field), old: ((INP || {})[store] || {})[u.field], nv: u.value })) : [];
  const r = orig.apply(self, args);
  if (ch.length) { try { wqFix(); WQ.cells += ch.length; wqSave(); logEdit(store, ch.filter(c => String(c.old ?? '') !== String(c.nv ?? ''))); } catch (e) { console.error('[b27p]', e); } }
  sched(); return r; }
function logEdit(store, ch) {
  if (!ch.length) return; let imp = null;
  try { const s = ready() && LAST && stores().find(x => x.store === store);
    if (s) { const o0 = LAST.rows.find(x => x.n === store), o1 = stat(s), rows = LAST.rows.map(x => x.n === store ? o1 : x), T1 = total(rows);
      imp = { s0: o0 ? o0.gr : NaN, s1: o1.gr, r0: LAST.T.gr, r1: T1.gr, g0: LAST.T.gp27 / LAST.T.rev27, g1: T1.gp27 / T1.rev27 }; LAST = { rows, T: T1 }; } } catch (e) {}
  LOG.unshift({ t: new Date(), n: store, ch, imp }); if (LOG.length > 300) LOG.length = 300; }

/* ---------- 給主管的摘要 ---------- */
function sumText(rows, T) {
  const now = new Date(), ts = `${now.getMonth() + 1}/${now.getDate()} ${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
  let snap = ''; try { if (SNAP) snap = VNAME(SNAP); } catch (e) {}
  const g26 = T.gp26 / T.rev26, g27 = T.gp27 / T.rev27, c3 = T.cats['副廠'] || {}, ac = T.cats.AC || {}, sa = T.cats.SA || { rev26: 0, rev27: 0 };
  const w26 = (ac.rev26 || 0) + sa.rev26, w27 = (ac.rev27 || 0) + sa.rev27;
  const L = [`${REGION} 2027 預算摘要（${ts}，${snap ? '版本「' + snap + '」' : '網站目前數字'}）`,
    `全區：營收 ${k(T.rev27)} 千（2026 ${k(T.rev26)} 千），成長 ${sg(T.gr, 2)}（目標 ${CFG.region}%）`,
    `毛利率 ${pct(g26, 2)} → ${pct(g27, 2)}（${dpt(g27 - g26)}）；營業淨利 ${k(T.op27)} 千（2026 ${k(T.op26)} 千）；稅前損益（分攤前）${k(T.pre27)} 千（2026 ${k(T.pre26)} 千）`,
    `3PP ${sg(c3.rev26 ? c3.rev27 / c3.rev26 - 1 : NaN)}；保固合計（AC＋SA CARE）${sg(w26 ? w27 / w26 - 1 : NaN)}（主機台數 ${sg(warr(T).hg)}；2027 SA CARE 停賣，AC 單看 ${sg(ac.rev26 ? ac.rev27 / ac.rev26 - 1 : NaN)}）`, '各店：'];
  for (const o of rows) { const c = o.cats['副廠'] || {};
    L.push(`・${o.n} ${sg(o.gr, 2)}（目標 ${tgt(o.n)}%）｜毛利率 ${pct(o.gp27 / o.rev27, 2)}｜淨利 ${k(o.op27)} 千｜稅前 ${k(o.pre27)} 千｜3PP ${sg(c.rev26 ? c.rev27 / c.rev26 - 1 : NaN)}｜保固合計 ${sg(warr(o).g)}`); }
  return L.join('\n'); }

/* ---------- 畫面 ---------- */
const host = document.createElement('div'); host.id = 'b27p-host';
host.style.cssText = 'position:fixed;right:16px;bottom:16px;z-index:2147483000;';
const root = host.attachShadow({ mode: 'open' });
root.innerHTML = `<style>
:host{all:initial}
*{box-sizing:border-box;font-family:-apple-system,"PingFang TC","Noto Sans TC",sans-serif}
.p{width:700px;max-width:calc(100vw - 32px);max-height:72vh;display:flex;flex-direction:column;background:#fff;color:#1f2328;border:1px solid #d0d7de;border-radius:10px;box-shadow:0 8px 28px rgba(0,0,0,.18);font-size:12px}
.p.col{width:auto}
.hd{display:flex;align-items:center;gap:8px;padding:8px 10px;border-bottom:1px solid #eaeef2;cursor:move;user-select:none}
.hd b{font-size:13px}.ro{font-size:11px;color:#57606a;background:#f6f8fa;border:1px solid #d0d7de;border-radius:10px;padding:1px 7px}
.hd .sp{flex:1}.btn{border:1px solid #d0d7de;background:#f6f8fa;border-radius:6px;padding:3px 8px;cursor:pointer;font-size:12px;color:#1f2328}
.btn:hover{background:#eef1f4}.btn.pri{background:#1f6feb;color:#fff;border-color:#1f6feb}
.tabs{display:flex;flex-wrap:wrap;gap:2px;padding:6px 10px 0;border-bottom:1px solid #eaeef2}
.tab{padding:5px 10px;cursor:pointer;border-radius:6px 6px 0 0;color:#57606a}.tab.on{background:#f6f8fa;color:#1f2328;font-weight:600;border:1px solid #eaeef2;border-bottom:none}
.bd{overflow:auto;padding:8px 10px 10px}
table{border-collapse:collapse;width:100%}th,td{padding:4px 5px;border-bottom:1px solid #f0f2f4;text-align:right;white-space:nowrap}
th{color:#57606a;font-weight:500;font-size:11px;position:sticky;top:0;background:#fff}td.l,th.l{text-align:left}
tr.tot td{font-weight:600;border-top:1px solid #d0d7de;background:#fafbfc}
.dot{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:5px;vertical-align:1px}
.g{background:#1a7f37}.y{background:#bf8700}.r{background:#cf222e}
.neg{color:#cf222e}.pos{color:#1a7f37}.mut{color:#8c959f}.sm{font-size:11px}
.card{border:1px solid #eaeef2;border-radius:8px;padding:8px;margin:0 0 8px}
.card h4{margin:0 0 6px;font-size:12px;display:flex;gap:8px;align-items:center}
.opt{display:flex;gap:8px;align-items:center;padding:4px 0;border-top:1px dashed #eaeef2}.opt .t{flex:1}
.an{padding:4px 0;border-bottom:1px solid #f0f2f4}.note{color:#57606a;font-size:11px;margin:6px 0}
.mini{padding:6px 10px;display:flex;gap:10px;align-items:center}
input.n{width:56px;padding:2px 4px;border:1px solid #d0d7de;border-radius:4px;text-align:right}
a.lk{color:#0969da;cursor:pointer;text-decoration:none}
.trial{background:#fff8c5;border:1px solid #d4a72c;border-radius:6px;padding:4px 8px;margin-bottom:6px}
</style><div class="p" id="p"></div>`;
const P = root.getElementById('p');
document.documentElement.appendChild(host);

// 拖曳
(() => { let sx, sy, ox, oy, on = false;
  root.addEventListener('mousedown', e => { const h = e.composedPath().find(x => x.classList && x.classList.contains('hd')); if (!h || e.target.closest && e.target.closest('.btn')) return;
    on = true; const r = host.getBoundingClientRect(); sx = e.clientX; sy = e.clientY; ox = r.left; oy = r.top; e.preventDefault(); });
  window.addEventListener('mousemove', e => { if (!on) return; host.style.left = Math.max(0, ox + e.clientX - sx) + 'px'; host.style.top = Math.max(0, oy + e.clientY - sy) + 'px'; host.style.right = 'auto'; host.style.bottom = 'auto'; });
  window.addEventListener('mouseup', () => on = false); })();

let LAST = null;
function render() {
  if (!ready()) { P.innerHTML = `<div class="mini"><b>2027 即時面板</b><span class="mut">等網站資料載入…（要在某一區的門市頁面才會顯示）</span></div>`; return; }
  let rows, T;
  try { rows = stores().map(s => stat(s)); T = total(rows); } catch (e) { P.innerHTML = `<div class="mini"><b>2027 即時面板</b><span class="neg">計算失敗：${esc(e.message)}</span></div>`; return; }
  LAST = { rows, T };
  let snap = ''; try { if (typeof SNAP !== 'undefined' && SNAP) snap = typeof VNAME === 'function' ? VNAME(SNAP) : '舊版本'; } catch (e) {}
  const hdr = `<div class="hd"><b>2027 即時面板</b><span class="ro">只讀・不寫入</span><span class="mut">${esc(REGION || '')}</span>${snap ? `<span class="ro" style="background:#fff8c5;border-color:#d4a72c;color:#7d4e00">正在看「${esc(snap)}」，不是目前數字</span>` : ''}<span class="sp"></span>
    <span class="sm">全區 <b class="${T.gr >= T.tg ? 'pos' : 'neg'}">${sg(T.gr, 2)}</b>　毛利率 <b>${pct(T.gp27 / T.rev27, 2)}</b></span>
    <span class="sm ${(wqFix(), WQ.cells >= CFG.wqWarn) ? 'neg' : 'mut'}" title="今天（台灣 08:00 起）這個瀏覽器改過的格數，詳見「改動紀錄」">今日寫入 ${WQ.cells.toLocaleString()} 格</span>
    <span class="btn" data-a="sum" title="複製全區＋各店的成長、毛利率、淨利文字">複製摘要</span>
    <span class="btn" data-a="col">${COLLAPSED ? '展開' : '收合'}</span></div>`;
  if (COLLAPSED) { P.className = 'p col'; P.innerHTML = hdr; return; }
  P.className = 'p';
  const tabs = [['ov', '總覽'], ['cat', '品類成長'], ['sug', '調整建議'], ['fix', '修正清單'], ['trial', '試算' + (hasTrial() ? ' ●' : '')], ['cmp', '版本比較'], ['log', '改動紀錄' + (LOG.length ? ` ${LOG.length}` : '')], ['an', '異常檢查'], ['cfg', '目標設定']];
  let body = '';
  try { body = ({ ov: vOv, cat: vCat, sug: vSug, fix: vFix, trial: vTrial, cmp: vCmp, log: vLog, an: vAn, cfg: vCfg })[TAB](rows, T); } catch (e) { body = `<div class="neg">這頁計算失敗：${esc(e.message)}</div>`; console.error('[b27p]', e); }
  const bd0 = P.querySelector('.bd'), keep = bd0 && P.dataset.tab === TAB ? bd0.scrollTop : 0;   // 網站改格子重畫時，保留捲動位置
  P.innerHTML = hdr + (NOTICE ? `<div class="trial" style="margin:6px 10px 0">${esc(NOTICE)}</div>` : '') + `<div class="tabs">${tabs.map(([id, t]) => `<span class="tab ${TAB === id ? 'on' : ''}" data-tab="${id}">${t}</span>`).join('')}</div><div class="bd">${body}</div>`;
  P.dataset.tab = TAB; const bd1 = P.querySelector('.bd'); if (bd1 && keep) bd1.scrollTop = keep;
  fitScreen();
}
// 拖到上方再展開時，面板可能超出視窗下緣 → 往上移回來
function fitScreen() { if (host.style.top === '' || host.style.top === 'auto') return; const r = host.getBoundingClientRect();
  if (r.bottom > innerHeight - 8) host.style.top = Math.max(0, innerHeight - r.height - 8) + 'px';
  if (r.right > innerWidth - 8) host.style.left = Math.max(0, innerWidth - r.width - 8) + 'px'; }
window.addEventListener('resize', fitScreen);

// 3PP 搭售率、保固搭售率兩格（總覽用）
function attCells(o) { const a = o.att; if (!a) return '<td class="mut">–</td><td class="mut">–</td>';
  const r26 = a.p3d26 ? a.p3n26 / a.p3d26 : NaN, r27 = a.p3d27 ? a.p3n27 / a.p3d27 : NaN, dp = (r27 - r26) * 100;
  const p3Tip = `3PP 搭售率＝副廠營收 ÷ Apple 主機＋週邊＋Pencil＋認證機營收\n2026 ${k(a.p3n26)} ÷ ${k(a.p3d26)} 千 → 2027 ${k(a.p3n27)} ÷ ${k(a.p3d27)} 千`;
  const W = warr(o), q26 = o.rev26 ? W.w26 / o.rev26 : NaN, q27 = o.rev27 ? W.w27 / o.rev27 : NaN, dq = (q27 - q26) * 100;
  const wTip = `保固搭售率＝保固合計（AC＋SA CARE）÷ 總營業額\n2026 ${k(W.w26)} ÷ ${k(o.rev26)} 千 → 2027 ${k(W.w27)} ÷ ${k(o.rev27)} 千`;
  const d = (x, bad) => `<span class="sm ${bad ? 'neg' : 'mut'}">${isFinite(x) ? (x >= 0 ? '+' : '') + x.toFixed(2) + 'pt' : ''}</span>`;
  return `<td title="${esc(p3Tip)}">${pct(r26, 2)}→<b>${pct(r27, 2)}</b><br>${d(dp, false)}</td><td title="${esc(wTip)}">${pct(q26, 2)}→<b>${pct(q27, 2)}</b><br>${d(dq, dq < 0)}</td>`; }

function vOv(rows, T) {
  const gc = (c, tip) => { if (!c || !c.rev26) return '<td class="mut">–</td>'; const g = c.rev27 / c.rev26 - 1;
    return `<td title="${esc(tip || `2026 ${k(c.rev26)} 千 → 2027 ${k(c.rev27)} 千`)}"><b class="${g < 0 ? 'neg' : ''}">${sg(g)}</b><br><span class="mut sm">${k(c.rev27)}</span></td>`; };
  const pc = (v27, v26, neg, nm) => { const g = v26 > 0 ? v27 / v26 - 1 : NaN, bad = v27 < 0 || (isFinite(g) && g < CFG.pGrow / 100);
    return `<td title="${esc(`${nm}（元）：2027 ${Math.round(v27).toLocaleString('en-US')}／2026 ${Math.round(v26).toLocaleString('en-US')}${neg && neg.length ? `\n2027 單月為負：${neg.join('、')} 月` : ''}`)}"><b class="${bad ? 'neg' : ''}">${k(v27)}</b> <span class="sm ${bad ? 'neg' : 'mut'}">${sg(g)}</span>${neg && neg.length ? '<span class="neg sm"> ●</span>' : ''}<br><span class="mut sm">2026 ${k(v26)}</span></td>`; };
  const tr = (o, nm, cls = '') => { const g26 = o.gp26 / o.rev26, g27 = o.gp27 / o.rev27, dp = (g27 - g26) * 100, dec = o.decO ? o.dec / o.decO : NaN, reg = cls === 'tot';
    const W = warr(o), wTip = `保固合計（AC＋SA CARE）：2026 ${k(W.w26)} 千 → 2027 ${k(W.w27)} 千（${sg(W.g)}）\n主機台數成長 ${sg(W.hg)}，保固合計至少要 ${sg(W.need)}${W.ok ? '' : `，還差 ${k(W.short)} 千`}\nAC 單看：2026 ${k(W.ac.rev26)} 千 → 2027 ${k(W.ac.rev27)} 千（${sg(W.ac.rev26 ? W.ac.rev27 / W.ac.rev26 - 1 : NaN)}；2027 SA CARE 停賣，所以 AC 單看會偏高）`;
    return `<tr class="${cls}"><td class="l"><span class="dot ${light(o, reg)}"></span>${esc(nm)}</td>
    <td title="2026 ${k(o.rev26)} 千 → 2027 ${k(o.rev27)} 千"><b>${sg(o.gr, 2)}</b> <span class="mut">/${+(o.tg * 100).toFixed(2)}</span><br><span class="mut sm">${k(o.rev27)}　</span><span class="sm ${o.gap > 0 ? 'neg' : 'mut'}">${o.gap > 0 ? '差 ' + k(o.gap) : '超 ' + k(-o.gap)}</span></td>
    ${gc(o.cats['副廠'])}<td title="${esc(wTip)}"><b class="${W.ok ? '' : 'neg'}">${sg(W.g)}</b> <span class="sm ${W.ok ? 'mut' : 'neg'}">主機 ${sg(W.hg)}</span><br><span class="mut sm">${k(W.w27)}${W.ok ? '' : `　<span class="neg">差 ${k(W.short)}</span>`}</span></td>
    ${attCells(o)}
    <td>${pct(g26, 2)}→${pct(g27, 2)}<br><span class="sm ${dp < -CFG.gpDrop ? 'neg' : 'mut'}">${dp >= 0 ? '+' : ''}${dp.toFixed(2)}pt</span></td>
    ${pc(o.op27, o.op26, o.negM, '營業淨利')}${pc(o.pre27, o.pre26, o.negPM, '稅前損益（分攤前）')}<td class="${Math.abs(dec * 100 - CFG.dec) > CFG.decTol ? 'neg' : ''}">${isFinite(dec) ? (dec * 100).toFixed(1) + '%' : '–'}</td></tr>`; };
  return `<table><tr><th class="l">門市</th><th>總營業額成長/目標<br><span class="mut">2027（千）</span></th><th>3PP 成長<br><span class="mut">2027（千）</span></th><th>保固合計成長<br><span class="mut">AC＋SA CARE（千）</span></th><th>3PP 搭售率<br><span class="mut">26→27</span></th><th>保固搭售率<br><span class="mut">26→27（÷總營業額）</span></th><th>毛利率 26→27</th><th>營業淨利<br><span class="mut">2027（千）</span></th><th>稅前損益<br><span class="mut">分攤前（千）</span></th><th>12月/原估</th></tr>
  ${rows.map(o => tr(o, o.n)).join('')}${tr(T, '全區', 'tot')}</table>
  <div class="note">燈號：單店成長跟目標差 ≤0.3pt 綠、≤1pt 黃、其餘紅（超過目標太多也算偏離）；全區達標就是綠。3PP＝副廠週邊營收；保固合計＝AC＋SA CARE（2027 SA CARE 停賣、改賣 AC），成長要不低於主機台數成長（主機衰退時至少不為負），不足就紅字並顯示差多少；滑鼠移上去看 AC 單看的成長。3PP 搭售率＝副廠營收 ÷ Apple 主機＋週邊＋Pencil＋認證機營收（兩年同算法，所以 2026 會跟網站簡單平均的搭售率略有差）；保固搭售率＝保固合計（AC＋SA CARE）÷ 總營業額。2026＝1–${LM()} 月實績＋11–12 月預計（含你改過的灰框）。毛利率含 MDF（同網站）。營業淨利、稅前損益：比 2026 低（成長為負）或本身為負就紅字，● ＝有單月為負（滑鼠移上去看元與月份）；紅字的店「調整建議」最上面有調法。</div>`; }

function vCat(rows, T) {
  const gs = CATG.map(g => g[0]);
  const cell = (c, tg) => { if (!c || !c.rev26) return '<td class="mut">–</td>'; const gr = c.rev27 / c.rev26 - 1, gq = c.q26 ? c.q27 / c.q26 - 1 : NaN;
    const tip = `2026 ${Math.round(c.q26).toLocaleString()} 台／${k(c.rev26)} 千 → 2027 ${Math.round(c.q27).toLocaleString()} 台／${k(c.rev27)} 千；毛利率 ${pct(c.gp26 / c.rev26)}→${pct(c.gp27 / c.rev27)}`;
    return `<td title="${esc(tip)}"><span class="${gr < 0 ? 'neg' : gr >= tg ? 'pos' : ''}">${sg(gr)}</span>${isFinite(gq) && c.q26 >= 1 ? `<br><span class="mut sm">量 ${sg(gq)}</span>` : ''}</td>`; };
  let h = `<table><tr><th class="l">營收成長<br><span class="mut">量＝台數</span></th>${gs.map(g => `<th>${g}</th>`).join('')}</tr>`;
  for (const o of rows) h += `<tr><td class="l"><a class="lk" data-store="${esc(o.n)}">${esc(o.n)}</a></td>${gs.map(g => cell(o.cats[g], o.tg)).join('')}</tr>`;
  h += `<tr class="tot"><td class="l">全區</td>${gs.map(g => cell(T.cats[g], T.tg)).join('')}</tr></table>
  <div class="note">營收成長跟台數成長差很多＝單價或機型組合在變（例：Pro 換成 Pro Max）。滑鼠移到格子上看台數與金額。點店名看各品項。</div>`;
  if (OPEN_STORE) { const o = rows.find(x => x.n === OPEN_STORE); if (o) h += lineTable(o); }
  return h; }
function lineTable(o) {
  const s = o.s, I = curI(o.n); let h = `<div class="card"><h4>${esc(o.n)} 各品項（2026 → 2027 台數）<span class="sp"></span><a class="lk" data-store="">關閉</a></h4><table><tr><th class="l">品項</th><th>2026</th><th>2027</th><th>台數</th><th>營收</th><th class="l">2027 各月</th></tr>`;
  for (const [g, cs] of HOSTG) for (const l of hostLines(s, cs)) { const q26 = q26full(l), L = o.r.line[l.key] || { qty: [], rev: [] }, q27 = S(L.qty); if (!q26 && !q27) continue;
    const r26 = +((l.act26 || {}).rev) || 0; const ms = MM.map(m => effQ(I, l, m)).join(' ');
    h += `<tr><td class="l">${esc(l.label)}</td><td>${Math.round(q26)}</td><td>${Math.round(q27)}</td><td class="${q27 < q26 ? 'neg' : ''}">${q26 ? sg(q27 / q26 - 1) : '新'}</td><td class="mut">${k(S(L.rev))}</td><td class="l mut sm">${ms}</td></tr>`; }
  return h + '</table></div>'; }

let SUG_CACHE = null;
function vSug(rows, T) {
  // 逐店快取：只有這家店的輸入、試算、2026 基準或目標變了才重算（整區重算約 0.4 秒，改一格會卡）
  const C = SUG_CACHE || (SUG_CACHE = { per: {}, list: [] });
  C.list = stores().map((s, i) => { const key = JSON.stringify([INP[s.store], TRIAL[s.store], rows[i].rev26, tgt(s.store)]);
    const hit = C.per[s.store]; if (hit && hit.key === key) return hit.v; const v = suggest(s); C.per[s.store] = { key, v }; return v; });
  let h = hasTrial() ? `<div class="trial">以下建議已經疊在目前的試算上計算（試算分頁看合計）。</div>` : '';
  h += profitCard();  const TT = total(SUG_CACHE.list.map(x => x.base));
  h += `<div class="note">全區（${hasTrial() ? '含試算' : '現況'}）${sg(TT.gr, 2)}，目標 ${CFG.region}%${TT.gap > 0 ? `，<b class="neg">還差 ${k(TT.gap)} 千</b>` : '，已達標'}；毛利率 ${pct(TT.gp27 / TT.rev27, 2)}（下限 ${pct(TT.gp26 / TT.rev26 - CFG.gpDrop / 100, 2)}）。</div>`;
  for (const { base: o, opts, mix = [], models = [] } of SUG_CACHE.list) {
    h += `<div class="card"><h4><span class="dot ${light(o)}"></span>${esc(o.n)}　${sg(o.gr, 2)} → 目標 ${(o.tg * 100).toFixed(1)}%　<span class="${o.gap > 0 ? 'neg' : 'pos'}">${o.gap > 0 ? '還差 ' + k(o.gap) + ' 千' : '超過 ' + k(-o.gap) + ' 千'}</span>　<span class="mut">毛利率 ${pct(o.gp27 / o.rev27, 2)}</span></h4>`;
    if (!opts.length) h += `<div class="mut">已經對準目標，不用調。</div>`;
    opts.forEach((x, i) => { const a = x.after, dgp = (a.gp27 / a.rev27 - o.gp27 / o.rev27) * 100;
      h += `<div class="opt"><div class="t"><b>${esc(x.g)} ${x.N > 0 ? '+' : ''}${x.N} 台</b> <span class="mut">（全年 ${Math.round(x.Q).toLocaleString()} 台的 ${sg(x.N / x.Q)}；每台連動營收約 ${Math.round(x.perUnit).toLocaleString()} 元、毛利率 ${pct(x.gpRate)}）</span><br>
      → 成長 ${sg(a.gr, 2)}、毛利率 ${pct(a.gp27 / a.rev27, 2)}（${dgp >= 0 ? '+' : ''}${dgp.toFixed(2)}pt）、營業淨利 ${k(a.op27)} 千　<span class="mut">改 ${Object.keys(x.ch).length} 格</span></div>
      <span class="btn" data-add="${esc(o.n)}|${i}">加入試算</span></div>`; });
    if (models.length) { h += `<div class="note" style="margin-top:8px"><b>同類換機型</b>（每類每月台數不變，低毛利機型的 ${CFG.mShift}% 照比例換成同類高毛利機型）</div>`;
      models.forEach((x, i) => { const a = x.after, dg = (a.gp27 / a.rev27 - o.gp27 / o.rev27);
        h += `<div class="opt"><div class="t" title="${esc(x.lo ? `換出：${x.lo.join('、')}\n換入：${x.hi.join('、')}` : '各類一起換')}"><b>${esc(x.g)}：換 ${x.moved} 台</b>${x.lo ? ` <span class="mut sm">${esc(x.lo.join('／'))} → ${esc(x.hi.join('／'))}</span>` : ''}<br>
        → 營收 ${a.rev27 >= o.rev27 ? '+' : '−'}${k(Math.abs(a.rev27 - o.rev27))} 千（成長 ${sg(a.gr, 2)}）、毛利 ${a.gp27 >= o.gp27 ? '+' : '−'}${k(Math.abs(a.gp27 - o.gp27))} 千、毛利率 ${dpt(dg)}、淨利 ${k(a.op27)} 千（${a.op27 >= o.op27 ? '+' : '−'}${k(Math.abs(a.op27 - o.op27))}）　<span class="mut">改 ${Object.keys(x.ch).length} 格</span>${capOK(a) ? '' : `　<b class="neg">成長超過 ${CFG.grMax}%</b>`}</div>
        <span class="btn" data-addmd="${esc(o.n)}|${i}">加入試算</span></div>`; }); }
    if (mix.length) { h += `<div class="note" style="margin-top:8px"><b>調毛利率</b>（營收大致不變，把約 2% 台數換到毛利率較高的類別）</div>`;
      mix.forEach((x, i) => { const a = x.after;
        h += `<div class="opt"><div class="t"><b>${esc(x.from)} −${x.x} 台 → ${esc(x.to)} +${x.y} 台</b>　毛利率 <b class="pos">${dpt(x.d)}</b>（${pct(a.gp27 / a.rev27, 2)}）、營收 ${a.rev27 >= o.rev27 ? '+' : '−'}${k(Math.abs(a.rev27 - o.rev27))} 千、淨利 ${k(a.op27)} 千　<span class="mut">改 ${Object.keys(x.ch).length} 格</span></div>
        <span class="btn" data-addm="${esc(o.n)}|${i}">加入試算</span></div>`; }); }
    h += `</div>`; }
  return h + `<div class="note">「每台連動營收」已含 AC+、副廠、折扣跟著主機變動的部分。台數按目前各品項、各月的比例分配；「全主機等比」＝所有主機一起乘同一個倍數。其餘選項依調完後的毛利率由高到低排。「調毛利率」只是指出哪類毛利率較高，客人會不會從 A 類改買 B 類，要看門市實際狀況。</div>`; }

let PF_CACHE = {};
function profitCard() {
  const L = stores().map(s => { const key = JSON.stringify([INP[s.store], TRIAL[s.store], CFG.pGrow, CFG.grMax]), c = PF_CACHE[s.store]; if (c && c.key === key) return c.v; const v = profitFix(s); PF_CACHE[s.store] = { key, v }; return v; });
  const neg = L.filter(x => x.need > 0);
  let h = `<div class="card"><h4>營業淨利、稅前損益（分攤前）：成長不為負（2027 ≥ 2026${CFG.pGrow ? ` ×${(1 + CFG.pGrow / 100).toFixed(3)}` : ''}）</h4>`;
  if (!neg.length) { const lo = [...L].sort((a, b) => Math.min(a.base.op27, a.base.pre27) - Math.min(b.base.op27, b.base.pre27))[0];
    return h + `<div class="pos">六店的營業淨利、稅前損益都不低於 2026。</div>${lo ? `<div class="note">最低：${esc(lo.base.n)} 營業淨利 ${k(lo.base.op27)} 千、稅前損益 ${k(lo.base.pre27)} 千。${L.some(x => x.base.negM.length || x.base.negPM.length) ? '有單月為負的店：' + esc(L.filter(x => x.base.negPM.length).map(x => `${x.base.n} ${x.base.negPM.join('、')} 月`).join('；')) + '（全年為正就不另建議）' : ''}</div>` : ''}</div>`; }
  for (const { base: o, need, opts } of neg) {
    h += `<div class="opt" style="display:block"><b class="neg">${esc(o.n)}</b>　營業淨利 ${k(o.op27)} 千（2026 ${k(o.op26)}，${sg(o.op27 / o.op26 - 1)}）、稅前損益 ${k(o.pre27)} 千（2026 ${k(o.pre26)}，${sg(o.pre27 / o.pre26 - 1)}）→ 要再多 <b>${k(need)}</b> 千</div>`;
    if (!opts.length) h += `<div class="mut">在成長 ≤ ${CFG.grMax}% 的限制下，AC+（最多 ×2）、3PP（最多 ×2）、換機型（最多 60%）都補不到，要看費用（租金、人事）或業外，請跟財會確認。</div>`;
    opts.forEach((x, i) => { const a = x.after;
      h += `<div class="opt"><div class="t"><b>${({ ac: 'AC+', '3pp': '3PP', model: '換機型', mix: '換組合', add: '加台數' })[x.kind]}：${esc(x.g)}</b><br>→ 營業淨利 <b>${k(a.op27)}</b> 千（${sg(a.op27 / o.op26 - 1)}）、稅前損益 <b>${k(a.pre27)}</b> 千（${sg(a.pre27 / o.pre26 - 1)}）、成長 ${sg(a.gr, 2)}（目標 ${tgt(o.n)}%）、毛利率 ${pct(a.gp27 / a.rev27, 2)}、3PP ${sg(a.cats['副廠'].rev26 ? a.cats['副廠'].rev27 / a.cats['副廠'].rev26 - 1 : NaN)}、保固合計 ${sg(warr(a).g)}　<span class="mut">改 ${Object.keys(x.ch).length} 格</span></div><span class="btn" data-addp="${esc(o.n)}|${i}">加入試算</span></div>`; }); }
  return h + `<div class="note">每個選項都會讓單店成長不超過 ${CFG.grMax}%（目標設定可改），超過就全主機等比減台數壓回去。依要改的格數由少到多排。「AC+」「3PP」＝整年各月搭售率乘同一個倍數；「換機型」＝每類每月台數不變，低毛利機型換成同類高毛利機型；「換組合」＝台數換到別的類別；「加台數」只有不超過上限才列。費用（租金、人事、折舊）和業外是財會參數，面板不建議改。</div></div>`; }

let FIX_CACHE = {};
function vFix(rows) {
  const fx = (o, key, fn) => { const c = FIX_CACHE[o.n + '|' + key], sig = JSON.stringify([INP[o.n], TRIAL[o.n], CFG.dec, o.rev27]); if (c && c.sig === sig) return c.v; const v = fn(); FIX_CACHE[o.n + '|' + key] = { sig, v }; return v; };
  let h = `<div class="card"><h4>2026/12 回到原預估的 ${CFG.dec}%</h4>`, ok = [];
  for (const o of rows) { if (!o.decO) continue; const d = o.dec / o.decO * 100;
    if (Math.abs(d - CFG.dec) <= CFG.decTol) { ok.push(`${o.n} ${d.toFixed(1)}%`); continue; }
    let f; try { f = fx(o, 'dec', () => decFix(o.s, o)); } catch (e) { h += `<div class="neg">${esc(o.n)}：算不出來（${esc(e.message)}）</div>`; continue; }
    const hit = Math.abs(f.r12 / o.decO * 100 - CFG.dec) <= 0.3;
    h += `<div class="card"><h4><span class="dot r"></span>${esc(o.n)}　目前 ${k(o.dec)} 千＝原預估 ${k(o.decO)} 千的 ${d.toFixed(1)}%<span class="sp"></span><span class="btn" data-dec="${esc(o.n)}">複製格子</span></h4>
      各品項 12 月預計數量 ×${f.kf.toFixed(3)} → 12 月 ${k(f.r12)} 千（目標 ${k(f.goal)} 千${hit ? '' : '，<b class="neg">對不到，可能要改非數量的格子</b>'}）。<br>
      改完 2026 基準 ${k(o.rev26)} → ${k(f.after.rev26)} 千，2027 成長 ${sg(o.gr, 2)} → <b>${sg(f.after.gr, 2)}</b>（目標 ${tgt(o.n)}%）　<span class="mut">改 ${f.ch.length} 格</span>
      <table><tr><th class="l">格子</th><th>現在</th><th>改成</th></tr>${f.ch.map(([l, a, b]) => `<tr><td class="l">2026 預計 ${esc(l.label)}｜12 月</td><td>${a}</td><td><b>${b}</b></td></tr>`).join('')}</table></div>`; }
  h += (ok.length ? `<div class="pos sm">已在範圍內（±${CFG.decTol}pt）：${esc(ok.join('、'))}</div>` : '') + `<div class="note">2026 基準變了，2027 成長也會跟著變（12 月調低 → 成長變高）。這些是 2026 預計格子，不會放進試算，請照表在網站上改。</div></div>`;
  h += `<div class="card"><h4>過年：2027 1 月佔 1+2 月營收</h4><table><tr><th class="l">門市</th><th>2025</th><th>2026</th><th>目標（中間值）</th><th>2027 現在</th><th>差</th><th></th></tr>`;
  for (const o of rows) { let c; try { c = cnyInfo(o.s, hasTrial(o.n) ? withI(o.n, curI(o.n), () => calc(o.s)) : o.r); } catch (e) { continue; } const d = c.s27 - c.tg, off = Math.abs(d) > CFG.cnyTol / 100;
    let btn = ''; if (off) { try { const f = fx(o, 'cny', () => cnyFix(o.s, c.tg)); btn = Object.keys(f.ch).length ? `<span class="btn" data-addc="${esc(o.n)}" title="調完 ${pct(f.after)}，改 ${Object.keys(f.ch).length} 格">加入試算（→${pct(f.after)}）</span>` : ''; } catch (e) {} }
    h += `<tr><td class="l"><span class="dot ${off ? 'y' : 'g'}"></span>${esc(o.n)}</td><td>${pct(c.s25)}</td><td>${pct(c.s26)}</td><td>${pct(c.tg)}</td><td><b>${pct(c.s27)}</b></td><td class="${off ? 'neg' : 'mut'}">${dpt(d, 1)}</td><td>${btn}</td></tr>`; }
  return h + `</table><div class="note">2027 過年連假 2/4 開始，1 月下旬起業績就會上來，所以 1 月要比較強。調法：每個主機品項 1+2 月合計不變，1 月比例一起加減。容許差 ±${CFG.cnyTol}pt（目標設定可改）。</div></div>`; }

/* ---------- 版本比較（按下才讀一次該版本，GET，不寫入） ---------- */
let CMP = { ver: null, cache: {}, busy: false, err: '', open: null };
async function loadVer(ver) {
  const key = REGION + '|' + ver; if (CMP.cache[key]) { render(); return; }
  CMP.busy = true; CMP.err = ''; render();
  try { const j = await getJ(`/api/version?region=${encodeURIComponent(REGION)}&ver=${ver}`); if (!j || !j.ok || !j.version) throw new Error((j && j.error) || '讀取失敗');
    const V = j.version, VI = V.inputs || {}, VP = (V.params || {}).region || PAR, VG = (V.params || {}).global;
    const names = new Set(stores().map(x => x.store)), cl = structuredClone(D.base.stores.filter(x => names.has(x.store)));   // 複本，不動網站的店資料
    const bI = INP, bP = PAR; let bG, hasG = false; try { bG = GLB; hasG = true; } catch (e) {}
    try { INP = VI; PAR = VP; if (hasG && VG) GLB = VG; cl.forEach(s => fcApply(s, VI, VP)); CMP.cache[key] = { name: VNAME(V), rows: cl.map(s => stat(s)), I: VI }; }
    finally { INP = bI; PAR = bP; if (hasG) GLB = bG; }
  } catch (e) { CMP.err = '讀不到這個版本：' + e.message; }
  CMP.busy = false; render(); }
const cmpDiff = (C, n) => { const a = C.I[n] || {}, b = INP[n] || {}, out = []; for (const f of new Set([...Object.keys(a), ...Object.keys(b)])) { const x = String(a[f] ?? ''), y = String(b[f] ?? ''); if (x !== y) out.push([f, x, y]); } return out; };
function vCmp(rows, T) {
  const vs = ((D && D.versions) || []).slice().sort((a, b) => String(b.created_at || '').localeCompare(String(a.created_at || '')));
  if (!vs.length) return `<div class="mut">這一區還沒有任何版本（暫存或送出）。</div>`;
  const nm = v => { try { return VNAME(v); } catch (e) { return '版本 ' + v.ver; } }, at = v => { try { return TWT(v.created_at); } catch (e) { return v.created_at || ''; } };
  let snap = false; try { snap = !!SNAP; } catch (e) {}
  let h = `<div class="note">選一個版本，跟${snap ? '<b class="neg">你正在看的舊版本</b>' : '網站目前的數字'}比。按下會讀一次該版本（跟網站「打開看」一樣，只讀不寫）。</div><div style="display:flex;flex-wrap:wrap;gap:4px">${vs.map(v => `<span class="btn ${CMP.ver === v.ver ? 'pri' : ''}" data-ver="${esc(v.ver)}" title="${esc(at(v))}">${esc(nm(v))}</span>`).join('')}</div>`;
  if (CMP.busy) return h + `<div class="mut" style="margin-top:6px">讀取中…</div>`;
  if (CMP.err) h += `<div class="neg" style="margin-top:6px">${esc(CMP.err)}</div>`;
  const C = CMP.ver != null && CMP.cache[REGION + '|' + CMP.ver]; if (!C) return h;
  const VT = total(C.rows), by = Object.fromEntries(C.rows.map(o => [o.n, o]));
  const tr = (v, o, nm, cls = '', nd = '') => `<tr class="${cls}"><td class="l">${nm}</td><td>${sg(v.gr, 2)}</td><td><b>${sg(o.gr, 2)}</b></td><td class="${o.rev27 < v.rev27 ? 'neg' : ''}">${o.rev27 >= v.rev27 ? '+' : '−'}${k(Math.abs(o.rev27 - v.rev27))}</td><td>${pct(v.gp27 / v.rev27, 2)}→${pct(o.gp27 / o.rev27, 2)}</td><td>${o.op27 >= v.op27 ? '+' : '−'}${k(Math.abs(o.op27 - v.op27))}</td><td>${nd}</td></tr>`;
  let nAll = 0;
  h += `<table style="margin-top:6px"><tr><th class="l">門市</th><th>「${esc(C.name)}」成長</th><th>現在</th><th>2027 營收差（千）</th><th>毛利率</th><th>淨利差（千）</th><th>不同格數</th></tr>`;
  for (const o of rows) { const v = by[o.n]; if (!v) continue; const n = cmpDiff(C, o.n).length; nAll += n;
    h += tr(v, o, `<a class="lk" data-cmpst="${esc(o.n)}">${esc(o.n)}</a>`, '', n ? `<a class="lk" data-cmpst="${esc(o.n)}">${n}</a>` : '0'); }
  h += tr(VT, T, '全區', 'tot', nAll) + `</table>`;
  h += `<table style="margin-top:8px"><tr><th class="l">品類（全區）</th>${CATG.map(g => `<th>${g[0]}</th>`).join('')}</tr><tr><td class="l">營收差（千）</td>${CATG.map(([g]) => { const a = (VT.cats[g] || {}).rev27 || 0, b = (T.cats[g] || {}).rev27 || 0, d = b - a; return `<td class="${d < 0 ? 'neg' : ''}">${Math.abs(d) < 500 ? '0' : (d > 0 ? '+' : '−') + k(Math.abs(d))}</td>`; }).join('')}</tr>
    <tr><td class="l">台數差</td>${CATG.map(([g]) => { const d = Math.round(((T.cats[g] || {}).q27 || 0) - ((VT.cats[g] || {}).q27 || 0)); return `<td class="${d < 0 ? 'neg' : ''}">${d > 0 ? '+' : ''}${d}</td>`; }).join('')}</tr></table>`;
  if (CMP.open) { const s = sObj(CMP.open), df = cmpDiff(C, CMP.open);
    h += `<div class="card" style="margin-top:8px"><h4>${esc(CMP.open)}：跟「${esc(C.name)}」不同的格子（${df.length}）<span class="sp"></span><span class="btn" data-a="cmpcopy">複製</span><a class="lk" data-cmpst="">關閉</a></h4><table><tr><th class="l">格子</th><th>版本</th><th>現在</th></tr>${df.slice(0, 300).map(([f, a, b]) => `<tr><td class="l">${esc(lbl(s, f))}</td><td>${esc(a || '（預設）')}</td><td><b>${esc(b || '（預設）')}</b></td></tr>`).join('')}</table>${df.length > 300 ? `<div class="mut">只列前 300 格，按「複製」拿全部。</div>` : ''}</div>`; }
  return h + `<div class="note">「不同格數」含 2026 預計格子。（預設）＝那格沒填，用網站預設值。</div>`; }

function vLog(rows, T) {
  wqFix(); const warn = WQ.cells >= CFG.wqWarn;
  let h = `<div class="card"><h4>今天的寫入額度（只算這個瀏覽器）</h4>改了 <b class="${warn ? 'neg' : ''}">${WQ.cells.toLocaleString()}</b> 格、開頁 ${WQ.loads} 次 → 至少用掉約 <b>${(WQ.cells + WQ.loads).toLocaleString()}</b> 列${warn ? `　<b class="neg">已超過 ${CFG.wqWarn.toLocaleString()} 格，盡量先改好再存，不要反覆改同一格</b>` : ''}
    <div class="note">Cloudflare D1 免費方案每天 10 萬列，是<b>所有人共用</b>（全部區、全部填寫人），這裡只看得到你這個瀏覽器。每天台灣 08:00 重置。網站存一格可能不只寫一列（還有異動紀錄），實際用量會更多。Excel 匯入、還原版本不經過單格存檔，不算在內。</div></div>`;
  if (!LOG.length) return h + `<div class="mut">這次開頁還沒改過格子。改了之後，這裡會列出每一筆：改前→改後，以及對該店、全區成長和毛利率的影響。重新整理頁面會清空。</div>`;
  const first = [...LOG].reverse().find(e => e.imp);
  if (first) h += `<div class="note">這次開頁以來：全區成長 ${sg(first.imp.r0, 2)} → <b>${sg(T.gr, 2)}</b>、毛利率 ${pct(first.imp.g0, 2)} → <b>${pct(T.gp27 / T.rev27, 2)}</b>　<span class="btn" data-a="logcopy">複製紀錄</span> <span class="btn" data-a="logclr">清除紀錄</span></div>`;
  h += `<table><tr><th class="l">時間</th><th class="l">門市</th><th class="l">格子</th><th>改前→改後</th><th>該店成長</th><th>全區成長</th><th>全區毛利率</th></tr>`;
  let cnt = 0;
  for (const e of LOG) { const s = sObj(e.n), tm = e.t.toLocaleTimeString('zh-Hant', { hour12: false });
    e.ch.forEach((c, i) => { if (cnt++ >= 200) return; const im = i === 0 && e.imp;
      h += `<tr><td class="l mut">${i ? '' : tm}</td><td class="l">${i ? '' : esc(e.n)}</td><td class="l">${esc(lbl(s, c.f))}</td><td>${esc(c.old ?? '（預設）')} → <b>${esc(c.nv ?? '')}</b></td>
        <td>${im ? `${sg(im.s1, 2)} <span class="sm ${im.s1 < im.s0 ? 'neg' : 'pos'}">${dpt(im.s1 - im.s0)}</span>` : ''}</td><td>${im ? `<span class="sm">${dpt(im.r1 - im.r0, 3)}</span>` : ''}</td><td>${im ? `<span class="sm">${dpt(im.g1 - im.g0, 3)}</span>` : ''}</td></tr>`; }); }
  return h + `</table>${cnt > 200 ? '<div class="mut">只列最近 200 格，按「複製紀錄」拿全部。</div>' : ''}<div class="note">要改回去，照「改前」那欄的數字填回網站即可（面板不會幫你改）。</div>`; }

function vTrial(rows, T) {
  if (!hasTrial()) return `<div class="mut">還沒有試算。到「調整建議」按「加入試算」，可以疊加多個建議，這裡會顯示合計結果和要改的格子。試算只在這個分頁的記憶體，不會存到網站。</div>`;
  const tr = stores().map(s => stat(s, hasTrial(s.store) ? curI(s.store) : null)), TT = total(tr);
  const row = (a, b, nm, cls = '') => `<tr class="${cls}"><td class="l">${esc(nm)}</td><td>${sg(a.gr, 2)}</td><td><b>${sg(b.gr, 2)}</b></td><td>${pct(a.gp27 / a.rev27, 2)}</td><td><b>${pct(b.gp27 / b.rev27, 2)}</b></td><td>${k(a.op27)}</td><td><b>${k(b.op27)}</b></td><td class="${a.pre27 < 0 ? 'neg' : ''}">${k(a.pre27)}</td><td class="${b.pre27 < 0 ? 'neg' : ''}"><b>${k(b.pre27)}</b></td></tr>`;
  let h = `<div class="trial">試算中・只在記憶體　<span class="btn" data-a="copy">複製要改的格子</span> <span class="btn" data-a="clear">清除試算</span></div>
  <table><tr><th class="l">門市</th><th>成長 現況</th><th>試算後</th><th>毛利率 現況</th><th>試算後</th><th>淨利 現況</th><th>試算後</th><th>稅前 現況</th><th>試算後</th></tr>
  ${rows.map((o, i) => row(o, tr[i], o.n)).join('')}${row(T, TT, '全區', 'tot')}</table>
  <div class="note">已加入：${TRIAL_LOG.map(esc).join('；')}</div>`;
  h += `<table><tr><th class="l">門市</th><th class="l">格子</th><th>現在</th><th>改成</th></tr>`;
  for (const s of stores()) for (const [f, v] of Object.entries(TRIAL[s.store] || {})) { const l = s.lines.find(x => x.key === f.split(':')[1]); const now = l ? (f.startsWith('att:') ? effA : effQ)(INP[s.store] || {}, l, +f.split(':')[2]) : '';
    h += `<tr><td class="l">${esc(s.store)}</td><td class="l">${esc(lbl(s, f))}</td><td>${now}</td><td><b>${esc(v)}</b></td></tr>`; }
  return h + `</table><div class="note">要採用的話，照這張表在網站上自己改（數量格、搭售率格）。面板不會幫你寫入。</div>`; }

function vAn(rows) {
  const A = anomalies(rows); if (!A.length) return `<div class="pos">沒有發現異常。</div>`;
  const ord = { red: 0, amber: 1 }; A.sort((a, b) => ord[a.sev] - ord[b.sev]);
  return `<div class="note">共 ${A.length} 項（紅 ${A.filter(a => a.sev === 'red').length}）。這些是提醒，不一定是錯，例如 9–10 月 AC+ 刻意調低就不會被標。</div>` +
    A.map(a => `<div class="an"><span class="dot ${a.sev === 'red' ? 'r' : 'y'}"></span><b>${esc(a.n)}</b>　${esc(a.t)}</div>`).join(''); }

function vCfg(rows) {
  return `<table><tr><th class="l">門市</th><th>成長目標 %</th></tr>${rows.map(o => `<tr><td class="l">${esc(o.n)}</td><td><input class="n" data-cfg="tgt:${esc(o.n)}" value="${tgt(o.n)}"></td></tr>`).join('')}
  <tr><td class="l">全區</td><td><input class="n" data-cfg="region" value="${CFG.region}"></td></tr>
  <tr><td class="l">毛利率最多可比 2026 低（pt）</td><td><input class="n" data-cfg="gpDrop" value="${CFG.gpDrop}"></td></tr>
  <tr><td class="l">2026/12 應為原預估的 %</td><td><input class="n" data-cfg="dec" value="${CFG.dec}"></td></tr>
  <tr><td class="l">12 月容許差（pt）</td><td><input class="n" data-cfg="decTol" value="${CFG.decTol}"></td></tr>
  <tr><td class="l">過年 1 月佔比容許差（pt）</td><td><input class="n" data-cfg="cnyTol" value="${CFG.cnyTol}"></td></tr>
  <tr><td class="l">單店成長上限 %</td><td><input class="n" data-cfg="grMax" value="${CFG.grMax}"></td></tr>
  <tr><td class="l">營業淨利、稅前損益最低成長 %</td><td><input class="n" data-cfg="pGrow" value="${CFG.pGrow}"></td></tr>
  <tr><td class="l">同類換機型比例 %</td><td><input class="n" data-cfg="mShift" value="${CFG.mShift}"></td></tr>
  <tr><td class="l">今日寫入超過幾格標紅</td><td><input class="n" data-cfg="wqWarn" value="${CFG.wqWarn}"></td></tr></table>
  <div class="note">設定存在這台電腦的瀏覽器。<span class="btn" data-a="reset">恢復預設</span></div>`; }

/* ---------- 事件 ---------- */
root.addEventListener('click', e => {
  const t = e.target.closest ? e.target.closest('[data-tab],[data-a],[data-add],[data-addm],[data-addmd],[data-addp],[data-addc],[data-dec],[data-ver],[data-cmpst],[data-store]') : null; if (!t) return;
  if (t.dataset.tab) { TAB = t.dataset.tab; saveUi(); render(); return; }
  if (t.dataset.store !== undefined) { OPEN_STORE = t.dataset.store || null; render(); return; }
  if (t.dataset.add) { const [n, i] = t.dataset.add.split('|'); const it = SUG_CACHE && SUG_CACHE.list.find(x => x.base.n === n); const x = it && it.opts[+i]; if (!x) return;
    NOTICE = ''; TRIAL[n] = { ...(TRIAL[n] || {}), ...x.ch }; TRIAL_LOG.push(`${n} ${x.g} ${x.N > 0 ? '+' : ''}${x.N} 台`); SUG_CACHE = null; render(); return; }
  if (t.dataset.addm) { const [n, i] = t.dataset.addm.split('|'); const it = SUG_CACHE && SUG_CACHE.list.find(x => x.base.n === n); const x = it && (it.mix || [])[+i]; if (!x) return;
    NOTICE = ''; TRIAL[n] = { ...(TRIAL[n] || {}), ...x.ch }; TRIAL_LOG.push(`${n} ${x.from} −${x.x} → ${x.to} +${x.y} 台（調毛利率）`); SUG_CACHE = null; render(); return; }
  if (t.dataset.addmd) { const [n, i] = t.dataset.addmd.split('|'); const it = SUG_CACHE && SUG_CACHE.list.find(x => x.base.n === n); const x = it && (it.models || [])[+i]; if (!x) return;
    NOTICE = ''; TRIAL[n] = { ...(TRIAL[n] || {}), ...x.ch }; TRIAL_LOG.push(`${n} ${x.g} 換機型 ${x.moved} 台`); SUG_CACHE = null; render(); return; }
  if (t.dataset.addp) { const [n, i] = t.dataset.addp.split('|'); const c = PF_CACHE[n], x = c && c.v.opts[+i]; if (!x) return;
    NOTICE = ''; TRIAL[n] = { ...(TRIAL[n] || {}), ...x.ch }; TRIAL_LOG.push(`${n} ${x.g}（淨利不低於 2026）`); SUG_CACHE = null; render(); return; }
  if (t.dataset.addc) { const n = t.dataset.addc, c = FIX_CACHE[n + '|cny']; if (!c) return;
    NOTICE = ''; TRIAL[n] = { ...(TRIAL[n] || {}), ...c.v.ch }; TRIAL_LOG.push(`${n} 過年 1 月佔比 → ${pct(c.v.after)}`); SUG_CACHE = null; FIX_CACHE = {}; render(); return; }
  if (t.dataset.dec) { const n = t.dataset.dec, c = FIX_CACHE[n + '|dec']; if (!c) return;
    copyTxt(['門市\t格子\t現在\t改成', ...c.v.ch.map(([l, a, b]) => [n, `2026 預計 ${l.label}｜12 月`, a, b].join('\t'))].join('\n'), t); return; }
  if (t.dataset.ver !== undefined) { CMP.ver = isNaN(+t.dataset.ver) ? t.dataset.ver : +t.dataset.ver; CMP.open = null; loadVer(CMP.ver); return; }
  if (t.dataset.cmpst !== undefined) { CMP.open = t.dataset.cmpst || null; render(); return; }
  const a = t.dataset.a;
  if (a === 'sum' && LAST) copyTxt(sumText(LAST.rows, LAST.T), t);
  if (a === 'logclr') { LOG = []; render(); }
  if (a === 'logcopy') { const L = ['時間\t門市\t格子\t改前\t改後\t該店成長\t全區成長'];
    for (const e of LOG) { const s = sObj(e.n); e.ch.forEach((c, i) => L.push([e.t.toLocaleTimeString('zh-Hant', { hour12: false }), e.n, lbl(s, c.f), c.old ?? '', c.nv ?? '', i === 0 && e.imp ? sg(e.imp.s1, 2) : '', i === 0 && e.imp ? sg(e.imp.r1, 2) : ''].join('\t'))); }
    copyTxt(L.join('\n'), t); }
  if (a === 'cmpcopy') { const C = CMP.cache[REGION + '|' + CMP.ver]; if (C && CMP.open) { const s = sObj(CMP.open); copyTxt(['門市\t格子\t版本\t現在', ...cmpDiff(C, CMP.open).map(([f, x, y]) => [CMP.open, lbl(s, f), x, y].join('\t'))].join('\n'), t); } }
  if (a === 'col') { COLLAPSED = !COLLAPSED; saveUi(); render(); }
  if (a === 'clear') { TRIAL = {}; TRIAL_LOG = []; SUG_CACHE = null; render(); }
  if (a === 'reset') { CFG = structuredClone(DEF); saveCfg(); SUG_CACHE = null; render(); }
  if (a === 'copy') { const lines = []; for (const s of stores()) for (const [f, v] of Object.entries(TRIAL[s.store] || {})) { const l = s.lines.find(x => x.key === f.split(':')[1]); lines.push([s.store, lbl(s, f), l ? (f.startsWith('att:') ? effA : effQ)(INP[s.store] || {}, l, +f.split(':')[2]) : '', v].join('\t')); }
    copyTxt(['門市\t格子\t現在\t改成', ...lines].join('\n'), t); }
});
root.addEventListener('change', e => { const f = e.target.dataset && e.target.dataset.cfg; if (!f) return; const v = parseFloat(e.target.value); if (!isFinite(v)) return;
  if (f.startsWith('tgt:')) CFG.tgt[f.slice(4)] = v; else CFG[f] = v; saveCfg(); SUG_CACHE = null; render(); });

/* ---------- 跟著網站更新：包一層 save（使用者改格子時網站會呼叫）＋定時檢查換區 ---------- */
let TM = null; const sched = () => { clearTimeout(TM); TM = setTimeout(render, 350); };
const hook = () => {
  for (const fn of ['save', 'loadRegion', 'renderFill']) { const o = window[fn]; if (typeof o !== 'function' || o.__b27p) continue;
    const w = fn === 'save' ? function (...a) { return onSave(o, this, a); } : function (...a) { const r = o.apply(this, a); if (r && typeof r.then === 'function') r.then(sched, sched); else sched(); return r; };
    w.__b27p = true; window[fn] = w; } };
let SIG = '';
setInterval(() => { hook(); let sig = ''; try { sig = (typeof REGION !== 'undefined' ? REGION : '') + '|' + (D && D.base ? D.base.stores.length : 0) + '|' + (D ? D.now : ''); } catch (e) {}
  if (sig !== SIG) { if (SIG && hasTrial()) NOTICE = '網站重新載入資料（換區或別人改過），試算已清除，請重新加入。'; SIG = sig; TRIAL = {}; TRIAL_LOG = []; SUG_CACHE = null; FIX_CACHE = {}; PF_CACHE = {}; render(); } }, 1500);
window.addEventListener('hashchange', sched);
hook(); render();
window.__B27P_API = { stat, total, suggest, anomalies, stores, curI, decFix, profitFix, unitMap, modelShift, modelAll, cnyInfo, cnyFix, sumText, loadVer, get TRIAL() { return TRIAL; }, get LOG() { return LOG; }, get WQ() { return WQ; }, get CMP() { return CMP; }, get LAST() { return LAST; } };
})();
