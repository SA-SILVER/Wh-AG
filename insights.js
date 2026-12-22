'use strict';
/* =============== "תובנות" ===============
   What the numbers mean and what is worth doing about it. Everything is worked out here, inside the phone, from what the
   app already has: the months closed in Excel (exact), and this month as written so far.
   "רגיל" (usual) = the average of the closed months, without months and single expenses marked as exceptional.
   What is chosen here (exceptional months, what to do with a fixed charge, big expenses, decisions, "what if") is kept in
   D.ins – a part of its own, so nothing that existed before changes, and it goes into the backup with everything else.
   This file is loaded before app.js; it uses app.js's functions only when a screen is drawn. */

const INS_IC = (() => {
  const p = (d, s) => `<svg width="${s || 20}" height="${s || 20}" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">${d}</svg>`;
  return {
    tab: p('<path d="M9 18h6M10 21h4"/><path d="M12 3a6 6 0 0 0-3.5 10.9c.6.5 1 1.2 1 2.1h5c0-.9.4-1.6 1-2.1A6 6 0 0 0 12 3z"/>', 22),
    sum: p('<rect x="5" y="4" width="14" height="17" rx="2"/><path d="M9 3h6v3H9zM9 11h6M9 15h4"/>'),
    big: p('<rect x="4" y="5" width="16" height="15" rx="2"/><path d="M4 10h16M8 3v4M16 3v4"/>'),
    miss: p('<path d="M21 12a8 8 0 0 1-11.6 7.1L4 20l1-4.6A8 8 0 1 1 21 12z"/><path d="M9.5 9.5a2.5 2.5 0 1 1 3.3 2.4c-.5.2-.8.6-.8 1.1M12 16h.01"/>'),
    what: p('<path d="M4 7h10M18 7h2M4 17h2M10 17h10"/><circle cx="16" cy="7" r="2"/><circle cx="8" cy="17" r="2"/>'),
    base: p('<circle cx="12" cy="12" r="9"/><path d="M12 11v5M12 8h.01"/>'),
  };
})();

const insRound = v => { const a = Math.abs(v), k = a >= 1000 ? 100 : a >= 100 ? 10 : 1; return Math.round(v / k) * k; };
const insIls = v => ils(insRound(v), 0);
// a difference: the sign stays on the left of the number, also inside Hebrew text
const insSg = (v, exact) => `<bdi dir="ltr">${v > 0 ? '+' : '−'}${exact ? fmt(Math.abs(v)) : fmt(Math.abs(insRound(v)), 0)}</bdi> ₪`;
const insList = a => a.length < 2 ? (a[0] || '') : a.slice(0, -1).join(', ') + ' ו' + a[a.length - 1];
const insAvg = a => a.length ? a.reduce((s, v) => s + v, 0) / a.length : 0;
const insMonthOk = m => /^\d{4}-(0[1-9]|1[0-2])$/.test(m || '');

// the choices made in this tab; a missing or damaged part (an old backup) becomes an empty one
function insS() {
  const isO = o => o && typeof o === 'object' && !Array.isArray(o);
  if (!isO(D.ins)) D.ins = {};
  for (const k of ['odd', 'oddTx', 'fx', 'goal']) if (!isO(D.ins[k])) D.ins[k] = {};
  for (const k of ['big', 'wi']) D.ins[k] = Array.isArray(D.ins[k]) ? D.ins[k].filter(isO) : [];
  return D.ins;
}

/* ---- the months the usual is learned from ---- */
function insClosed() { return cached('ins|closed', () => Object.keys(D.closed || {}).filter(m => insMonthOk(m) && m >= minMonth() && dash(m).total > 0).sort()); }
function insBase(skip) {
  const all = insClosed().filter(m => m !== skip), ok = all.filter(m => !insS().odd[m]);
  return (ok.length ? ok : all).slice(-6);
}
const insMonthsTxt = ms => ms.length === 1 ? mName(ms[0]) : insList(ms.map(mName));
// an exceptional expense is remembered by what it is, not by its place in the file, so loading the file again keeps the mark
const insOddKey = (m, t) => `${m}|${t.cat}|${r2(t.amount)}|${String(t.desc || '').slice(0, 60)}`;

/* ---- which lines of a month are fixed charges ---- */
const insFxShare = f => f.freq === '2m' ? 0.5 : f.freq === 'list' ? (f.months || []).length / 12 : 1;
const insFxExp = f => { const c = catById(f.cat); return !isIncome(c) && num(f.amount) > 0; };
// fixed charges that are expected now (or start next month)
function insFixedNow() { const cur = curMonth(); return D.fixed.filter(f => insFxExp(f) && (!f.to || f.to >= cur) && (!f.from || f.from <= addM(cur, 1))); }
const insNorm = s => String(s || '').toLowerCase().replace(/[\d.,₪"'()\-–/]/g, ' ').replace(/\s+/g, ' ').trim();
// card and bank lines that come back once a month at about the same amount are fixed charges too, even when nobody listed them
function insRecurring() {
  return cached('ins|rec', () => {
    const by = new Map();
    for (const m of insClosed()) for (const t of (D.closedDet && D.closedDet[m] ? xlTxs(m) : [])) {
      if ((t.src !== 'card' && t.src !== 'bank') || t.amount <= 0 || !isExpT(t)) continue;
      const k = insNorm(t.desc); if (k.length < 3) continue;
      const o = by.get(k) || by.set(k, {}).get(k); (o[m] = o[m] || []).push(t.amount);
    }
    const out = new Set();
    for (const [k, o] of by) { const v = Object.values(o); if (v.length < 2 || v.some(a => a.length > 1)) continue; const a = v.map(x => x[0]); if (Math.max(...a) <= Math.min(...a) * 1.1) out.add(k); }
    return out;
  });
}
// the expense lines of a month, each marked: fx = a fixed charge, odd = marked as exceptional.
// null when the month was closed with an old Excel file that has only totals
function insLines(m) {
  return cached('ins|lines|' + m, () => {
    const odd = insS().oddTx, isFxCat = t => (catById(t.cat) || {}).kind === 'fixed';
    if (!isClosed(m)) {
      const up = new Set(dash(m).upcoming.map(t => t.id));
      return dash(m).exp.filter(t => !up.has(t.id)).map(t => ({...t, fx: t.src === 'fixed' || isFxCat(t), odd: !!odd[insOddKey(m, t)]}));
    }
    if (!D.closedDet || !D.closedDet[m]) return null;
    const rec = insRecurring();
    const L = xlTxs(m).map((t, i) => ({...t, raw: String((D.closedDet[m][i] || {}).n || '')})).filter(isExpT)
      .map(t => ({...t, fid: '', fx: isFxCat(t) || /\((קבועות|קבועה|קבוע)\)/.test(t.raw) || ((t.src === 'card' || t.src === 'bank') && rec.has(insNorm(t.desc))), odd: !!odd[insOddKey(m, t)]}));
    // each fixed charge takes at most one line: the closest one by name and amount
    for (const f of D.fixed.filter(f => insFxExp(f) && !(f.to && f.to < m) && !(f.freq === 'list' && !(f.months || []).includes(+m.slice(5)))).sort((a, b) => num(b.amount) - num(a.amount))) {
      const a = num(f.amount); let best = null, bs = 0;
      for (const t of L) {
        if (t.fid || t.amount <= 0) continue;
        const d = Math.abs(t.amount - a) / a, s = d <= 0.3 && fxShare(f.name, t.desc) ? 2 - d : d <= 0.03 && t.cat === f.cat ? 1 - d : 0;
        if (s > bs) { bs = s; best = t; }
      }
      if (best) { best.fid = f.id; best.fx = true; }
    }
    return L;
  });
}
// one month in parts: income, fixed charges, exceptional, and the everyday rest (also by section)
function insMonth(m) {
  return cached('ins|m|' + m, () => {
    const d = dash(m), L = insLines(m), cat = {}, r = {m, inc: d.incExp, total: isClosed(m) ? d.total : d.spent, fixed: 0, loose: 0, odd: 0, vari: 0, cat, L, app: 0, miss: 0};
    if (L) {
      for (const t of L) {
        if (t.fx) { r.fixed += t.amount; if (!t.fid && t.src !== 'fixed') r.loose += t.amount; continue; }
        if (t.odd) { r.odd += t.amount; continue; }
        cat[t.cat] = (cat[t.cat] || 0) + t.amount;
        if (t.amount > 0) { if (t.src === 'card' || t.src === 'bank' || t.src === 'xl') r.miss += t.amount; else r.app += t.amount; }
      }
    } else for (const id in d.md.byCat) {
      const c = catById(id), v = d.md.byCat[id]; if (!c || isIncome(c)) continue;
      const fx = c.kind === 'fixed' ? v : Math.min(v, D.fixed.filter(f => f.cat === id && insFxExp(f)).reduce((s, f) => s + num(f.amount) * insFxShare(f), 0));
      r.fixed += fx; if (v - fx) cat[id] = v - fx;
    }
    r.vari = r.total - r.fixed - r.odd;
    return r;
  });
}
// the usual month
function insUsual(skip) {
  return cached('ins|u|' + (skip || ''), () => {
    const ms = insBase(skip); if (!ms.length) return null;
    const M = ms.map(insMonth), v = M.map(x => x.vari), det = M.filter(x => x.L), cat = {};
    for (const c of cats()) { if (isIncome(c)) continue; const a = M.map(x => x.cat[c.id] || 0); if (a.some(x => x)) cat[c.id] = {vals: a, avg: insAvg(a), lo: Math.min(...a), hi: Math.max(...a)}; }
    const inc = insAvg(M.map(x => x.inc)), fixed = insAvg(M.map(x => x.fixed)), vari = insAvg(v);
    return {ms, n: ms.length, inc, fixed, vari, lo: Math.min(...v), hi: Math.max(...v), cat, miss: insAvg(det.map(x => x.miss)), loose: insAvg(det.map(x => x.loose)), bal: inc - fixed - vari};
  });
}

/* ---- how the month will end ---- */
// the day this month's lines are complete up to: the last message in the last export from the group
function insDay(m) {
  const cur = curMonth(), dim = daysIn(m);
  if (m < cur) return dim;
  if (m > cur) return 0;
  const u = ((D.meta.lastImport || {}).until || '').slice(0, 10);
  return u.slice(0, 7) === m ? Math.min(+u.slice(8) || 0, +todayStr().slice(8)) : 0;
}
function insForecast(m) {
  return cached('ins|fc|' + m, () => {
    const U = insUsual(m); if (!U || isClosed(m)) return null;
    const d = dash(m), dim = daysIn(m), day = insDay(m), left = (dim - day) / dim, wide = U.n > 1 ? null : 0.1;
    const inc = d.incExp || U.inc, ten = v => Math.round(v / 10) * 10, rest = ten(U.vari * left), miss = ten(U.miss * (1 - left));   // whole tens, so the lines of the calculation add up exactly to its result
    const big = insBigIn(m, m).filter(x => !x.paid && !x.fixed), bigSum = big.reduce((s, x) => s + x.a, 0);
    // charges that come every month but are not in the list of fixed charges, less what of them was already written this month
    const loose = ten(Math.max(0, U.loose - insMonth(m).loose));
    const base = inc - d.spent - d.upc - miss - loose - bigSum;
    const hi = base - (wide == null ? U.lo : U.vari * (1 - wide)) * left, lo = base - (wide == null ? U.hi : U.vari * (1 + wide)) * left;
    return {m, d, U, day, dim, inc, incGuess: !d.incExp, rest, miss, loose, big, bigSum, mid: base - rest, lo, hi};
  });
}
function insFcText(F) {
  const lo = insRound(F.lo), hi = insRound(F.hi);
  if (lo === hi) return hi >= 0 ? `עודף של כ־${ils(hi, 0)}` : `חוסר של כ־${ils(-hi, 0)}`;
  if (lo >= 0) return `עודף של בין ${fmt(lo, 0)} ל־${ils(hi, 0)}`;
  if (hi <= 0) return `חוסר של בין ${fmt(-hi, 0)} ל־${ils(-lo, 0)}`;
  return `בין חוסר של ${ils(-lo, 0)} לעודף של ${ils(hi, 0)}`;
}

/* ---- what changed against the usual ---- */
// why a section went up or down, in a few words: one big expense, more times, or a higher price each time
function insWhy(id, m, base, diff) {
  const of = x => (insMonth(x).L || []).filter(t => t.cat === id && !t.fx && !t.odd && t.amount > 0);
  const now = of(m), was = base.filter(x => insMonth(x).L).map(of); if (!now.length || !was.length) return '';
  const n1 = now.length, n0 = insAvg(was.map(a => a.length)), all = was.flat(), a1 = sumA(now) / n1, a0 = all.length ? sumA(all) / all.length : 0;
  const top = now.slice().sort((a, b) => b.amount - a.amount)[0], maxWas = Math.max(0, ...all.map(t => t.amount));
  if (diff > 0 && top.amount >= diff * 0.6 && top.amount > maxWas * 1.2) return `בעיקר: ${top.desc} – ${ils(top.amount, 0)}`;
  const r0 = Math.max(1, Math.round(n0));
  if (diff > 0) {
    if (n1 - n0 >= 2 && n1 >= n0 * 1.25) return `${n1} פעמים, במקום ${r0 === 1 ? 'פעם אחת' : `כ־${r0}`} בחודש רגיל`;
    if (a0 && a1 >= a0 * 1.15) return `בכל פעם יוצא יותר: כ־${insIls(a1)} במקום כ־${insIls(a0)}`;
  } else {
    if (n0 - n1 >= 2 && n1 <= n0 * 0.8) return `${n1 === 1 ? 'פעם אחת' : `${n1} פעמים`}, במקום כ־${r0} בחודש רגיל`;
    if (a0 && a1 <= a0 * 0.87) return `בכל פעם יצא פחות: כ־${insIls(a1)} במקום כ־${insIls(a0)}`;
  }
  return '';
}
function insChanges(m) {
  return cached('ins|ch|' + m, () => {
    const U = insUsual(m); if (!U || m > curMonth()) return null;
    const M = insMonth(m), cur = m === curMonth() && !isClosed(m), part = cur ? insDay(m) / daysIn(m) : 1, out = [];
    for (const c of cats()) {
      if (isIncome(c)) continue;
      const u = U.cat[c.id] || {avg: 0, lo: 0, hi: 0}, now = M.cat[c.id] || 0, diff = now - u.avg;
      if (cur) {
        const due = u.avg * part;
        if (diff >= 150 && now > u.hi * 1.05) out.push({c, now, u, diff, k: 'over'});
        else if (part >= 0.25 && now >= due * 1.5 && now - due >= 300) out.push({c, now, u, diff: now - due, k: 'pace', due});
      } else if (Math.abs(diff) >= Math.max(150, u.avg * 0.2) && (now > u.hi * 1.05 || now < u.lo * 0.95)) out.push({c, now, u, diff, k: diff > 0 ? 'up' : 'down'});
    }
    out.sort((a, b) => Math.abs(b.diff) - Math.abs(a.diff));
    for (const x of out) x.why = insWhy(x.c.id, m, U.ms, x.diff);
    return out;
  });
}
// the amounts a fixed charge had: in the closed months (Excel's lines), months kept in the app, and now
function insSeries(f) {
  const s = {};
  for (const m of insClosed()) { const t = (insLines(m) || []).find(t => t.fid === f.id); if (t) s[m] = t.amount; }
  for (const m of insClosed()) { const o = D.fixedM[f.id + '|' + m]; if (o && o.ok && o.amount != null && s[m] == null) s[m] = num(o.amount); }
  return Object.entries(s).sort((a, b) => a[0].localeCompare(b[0])).map(([m, a]) => ({m, a}));
}
// fixed charges whose price moved between two months in a row, up to month m
function insFxMoves(m) {
  const cs = insClosed().filter(x => x <= m), last = cs[cs.length - 1], out = []; if (!last) return out;
  for (const f of D.fixed.filter(insFxExp)) {
    const s = insSeries(f).filter(x => x.m <= last), i = s.findIndex(x => x.m === last); if (i < 1) continue;
    const d = s[i].a - s[i - 1].a; if (Math.abs(d) >= Math.max(3, s[i - 1].a * 0.02)) out.push({f, was: s[i - 1].a, now: s[i].a, m: last, d});
  }
  return out.sort((a, b) => Math.abs(b.d) - Math.abs(a.d));
}

/* ---- where money can be saved ---- */
const INS_FEE = /עמל|דמי כרטיס|דמי ניהול|ריבית פיגור/;
const insIsFee = f => f.xtype === 'עמלה' || INS_FEE.test(f.name || '');
const INS_ST = {keep: 'להשאיר', check: 'לברר', cancel: 'לבטל'};
const insSt = f => { const s = insS().fx[f.id]; return s && INS_ST[s.st] ? s : null; };
const insYear = f => num(f.amount) * insFxShare(f) * 12;
// each: y = shekels a year; how = what that number is ("עולה בשנה" – all of it, "ההפרש בשנה" – only the part above)
function insSavings() {
  return cached('ins|save', () => {
    const out = [], fx = insFixedNow(), U = insUsual(), open = fx.filter(f => !insSt(f) || insSt(f).st !== 'keep');
    for (const f of fx) { const s = insSt(f); if (s && s.st === 'cancel' && f.xlast && f.xlast > s.at) out.push({k: 'still', first: 1, y: insYear(f), how: 'עולה בשנה', t: `${f.name}: סימנת לבטל, ועדיין חויב`, s: `החיוב האחרון: ${mName(f.xlast)}, ${ils(num(f.amount))}`, goal: `לבטל את ${f.name}`, act: 'ins-fx', id: f.id}); }
    const chk = fx.filter(f => insSt(f) && (insSt(f).st === 'check' || (insSt(f).st === 'cancel' && !(f.xlast && f.xlast > insSt(f).at))));
    if (chk.length) out.push({k: 'check', y: chk.reduce((s, f) => s + insYear(f), 0), how: 'עולה בשנה', t: chk.length === 1 ? `${chk[0].name}: סימנת ${INS_ST[insSt(chk[0]).st]}` : `${chk.length} חיובים שסימנת לברר או לבטל`, s: chk.length === 1 ? `${ils(num(chk[0].amount))} בכל חיוב` : insList(chk.slice(0, 3).map(f => f.name)) + (chk.length > 3 ? ' ועוד' : ''), goal: chk.length === 1 ? `לטפל ב${chk[0].name}` : '', act: chk.length === 1 ? 'ins-fx' : 'ins-fixed', id: chk.length === 1 ? chk[0].id : '', v: 'mark'});
    const fee = open.filter(f => insIsFee(f) && !insSt(f));
    if (fee.length) out.push({k: 'fee', y: fee.reduce((s, f) => s + insYear(f), 0), how: 'עולה בשנה', t: 'עמלות ודמי כרטיס', s: `${insList(fee.slice(0, 3).map(f => f.name))}${fee.length > 3 ? ' ועוד' : ''}. הרבה פעמים אפשר לקבל פטור או הנחה בבקשה`, goal: 'לבקש פטור מעמלות ודמי כרטיס', act: 'ins-fixed', v: 'fee'});
    for (const f of open) {
      if (insSt(f)) continue;
      const s = insSeries(f); if (!s.length) continue;
      const lo = s.reduce((a, b) => b.a < a.a ? b : a), d = num(f.amount) - lo.a;
      if (d >= 3 && d >= lo.a * 0.02 && d * 12 * insFxShare(f) >= 60) out.push({k: 'up', y: d * 12 * insFxShare(f), how: 'ההפרש בשנה', t: `${f.name} התייקר`, s: `${ils(lo.a)} ב${mName(lo.m)}, עכשיו ${ils(num(f.amount))}`, goal: `לברר למה ${f.name} התייקר`, act: 'ins-fx', id: f.id});
    }
    const subs = open.filter(f => !insSt(f) && !insIsFee(f) && f.xtype === 'מנוי');
    if (subs.length > 1) out.push({k: 'sub', y: subs.reduce((s, f) => s + insYear(f), 0), how: 'עולים בשנה', t: `${subs.length} מנויים שחוזרים כל חודש`, s: `${insList(subs.slice(0, 3).map(f => f.name))}${subs.length > 3 ? ' ועוד' : ''}. כולם עוד בשימוש?`, goal: 'לעבור על המנויים', act: 'ins-fixed', v: 'sub'});
    if (U && U.n > 1) {
      const gaps = [];
      for (const id in U.cat) {
        const u = U.cat[id], c = catById(id), gap = u.avg - Math.max(0, u.lo); if (!c || c.kind === 'saving' || gap < 100 || u.lo < 0) continue;
        const L = U.ms.map(m => (insMonth(m).L || []).filter(t => t.cat === id && !t.fx && !t.odd).length);
        if (insAvg(L) < 3) continue;            // a section with one or two payments a month is not a habit – its ups and downs are not a saving
        gaps.push({k: 'gap', y: gap * 12, how: 'ההפרש בשנה', t: c.name, s: `בין ${fmt(insRound(u.lo), 0)} ל־${insIls(u.hi)} בחודש. ההפרש: אם כל חודש ייראה כמו ${mName(U.ms[u.vals.indexOf(u.lo)])}`, goal: `פחות ${c.name}`, act: 'ins-cat', id});
      }
      out.push(...gaps.sort((a, b) => b.y - a.y).slice(0, 3));
    }
    if (U) {
      const det = U.ms.filter(m => insMonth(m).L), small = det.map(m => insMonth(m).L.filter(t => !t.fx && !t.odd && t.amount > 0 && t.amount <= 50));
      const n = insAvg(small.map(a => a.length)), s = insAvg(small.map(sumA));
      if (n >= 8) out.push({k: 'small', y: s * 12, how: 'עולות בשנה', t: 'קניות קטנות, עד 50 ₪', s: `כ־${Math.round(n)} בחודש, יחד כ־${insIls(s)}`, goal: 'פחות קניות קטנות', act: 'ins-small'});
    }
    return out.sort((a, b) => (b.first || 0) - (a.first || 0) || b.y - a.y);
  });
}

/* ---- big expenses that are coming ---- */
const INS_EV = {12: 'כל שנה', 6: 'כל חצי שנה', 3: 'כל שלושה חודשים', 0: 'פעם אחת'};
// every time a big expense falls between two months. paid = marked, or a line like it is already in that month
function insBigIn(from, to) {
  const out = [];
  for (const b of insS().big) {
    if (!insMonthOk(b.ym) || !(num(b.a) > 0)) continue;
    const ev = INS_EV[b.ev] ? +b.ev : 0; let m = b.ym, guard = 0;
    while (ev && m < from && guard++ < 400) m = addM(m, ev);
    for (; m <= to && guard++ < 400; m = addM(m, ev)) {
      if (m >= from) {
        const p = (b.paid || {})[m], hit = p == null && m <= curMonth() ? (insLines(m) || []).find(t => t.amount > 0 && Math.abs(t.amount - num(b.a)) <= num(b.a) * 0.3 && fxShare(b.n, t.desc)) : null;
        out.push({b, m, a: num(b.a), n: String(b.n || ''), paid: p === true || !!hit, hit});
      }
      if (!ev) break;
    }
  }
  // fixed charges that fall only in some months were set in the app already, so they belong in this list too
  for (const f of D.fixed.filter(f => insFxExp(f) && f.freq === 'list' && (f.months || []).length <= 4)) for (let m = from; m <= to; m = addM(m, 1)) if (fixedActive(f, m)) out.push({f, fixed: true, m, a: num(f.amount), n: f.name, paid: m < curMonth()});
  return out.sort((a, b) => a.m.localeCompare(b.m) || b.a - a.a);
}
const insBigAhead = k => insBigIn(curMonth(), addM(curMonth(), k - 1)).filter(x => !x.paid);

/* ---- what is not written in the group ---- */
// a closed month has both: lines that came from the app, and lines that were found only in the card, the bank or by hand in Excel
function insMissing() {
  return cached('ins|miss', () => {
    const ms = insClosed().filter(m => insLines(m)); if (!ms.length) return null;
    const by = {}, months = [], lines = []; let app = 0, miss = 0;
    for (const m of ms) {
      const M = insMonth(m); app += M.app; miss += M.miss; months.push({m, p: M.app + M.miss ? M.app / (M.app + M.miss) : 1});
      for (const t of M.L) { if (t.fx || t.odd || t.amount <= 0) continue; const o = by[t.cat] = by[t.cat] || {id: t.cat, app: 0, miss: 0, n: 0}; if (['card', 'bank', 'xl'].includes(t.src)) { o.miss += t.amount; o.n++; lines.push({...t, m}); } else o.app += t.amount; }
    }
    const rows = Object.values(by).filter(o => o.miss > 0).map(o => ({...o, p: o.app / (o.app + o.miss)})).sort((a, b) => b.miss - a.miss);
    return {ms, app, miss, p: app + miss ? app / (app + miss) : 1, months, rows, lines: lines.sort((a, b) => b.amount - a.amount)};
  });
}

/* ---- summary of a closed month ---- */
function insSummary(m) {
  const d = dash(m), U = insUsual(m), out = {m, d, U, rows: []}; if (!U) return out;
  const ch = insChanges(m) || [], di = insMonth(m).inc - U.inc;
  const rows = ch.map(x => ({k: x.k, name: x.c.name, diff: x.diff, why: x.why, id: x.c.id, good: x.diff < 0, w: Math.abs(x.diff)}));
  if (Math.abs(di) >= Math.max(300, U.inc * 0.05)) rows.push({k: 'inc', name: 'הכנסות', diff: di, why: '', id: '', good: di > 0, w: Math.abs(di)});
  if (insMonth(m).odd > 0) rows.push({k: 'odd', name: 'הוצאות שסימנת כחריגות', diff: insMonth(m).odd, why: '', id: '', good: false, w: insMonth(m).odd});
  rows.sort((a, b) => b.w - a.w);
  // the two that mattered most, then the best thing and the thing to watch, if they are not there already
  const pick = rows.slice(0, 2);
  for (const g of [true, false]) if (!pick.some(r => r.good === g)) { const r = rows.find(r => r.good === g && !pick.includes(r)); if (r) pick.push(r); }
  for (const r of rows) { if (pick.length >= 4) break; if (!pick.includes(r)) pick.push(r); }
  out.rows = pick; out.usualBal = insAvg(U.ms.map(x => dash(x).bal)); return out;
}
const insDiffTxt = r => `${ils(Math.abs(insRound(r.diff)), 0)} ${r.diff > 0 ? 'יותר' : 'פחות'} מהרגיל`;
// the same lines, for the picture that is shared
function insShareRows(m, withIncome) { return isClosed(m) ? insSummary(m).rows.filter(r => withIncome || r.k !== 'inc').slice(0, 4).map(r => ({name: r.name, txt: insDiffTxt(r), good: r.good})) : []; }

/* =============== the screen =============== */
const insLine = (o) => `<button class="txline insl" data-act="${o.act}" ${o.id != null ? `data-id="${esc(o.id)}"` : ''} ${o.v ? `data-v="${esc(o.v)}"` : ''}>
    <div><div class="n">${o.dot ? `<i class="insdot ${o.dot}"></i>` : ''}${o.t}</div>${o.s ? `<div class="d">${o.s}</div>` : ''}</div>
    ${o.a ? `<div class="r"><b>${o.a}</b>${o.h ? `<span>${o.h}</span>` : ''}</div>` : `<div class="r go">${I.l}</div>`}</button>`;
const insSaveLine = x => insLine({act: x.act, id: x.id, v: x.v, t: esc(x.t), s: esc(x.s), a: insIls(x.y), h: x.how, dot: x.k === 'still' ? 'bad' : ''});
function insChLine(x, m) {
  const cur = m === curMonth() && !isClosed(m);
  const s = x.k === 'over' ? `כבר יצאו ${insIls(x.now)}, ובחודש רגיל שלם כ־${insIls(x.u.avg)}` : x.k === 'pace' ? `יצאו ${insIls(x.now)}, ועד היום הזה יוצאים בדרך כלל כ־${insIls(x.due)}` : `${insIls(x.now)}, ובחודש רגיל כ־${insIls(x.u.avg)}`;
  return insLine({act: 'ins-cat', id: x.c.id, v: m, dot: x.diff > 0 ? 'up' : 'down', t: esc(x.c.name), s: `${s}${x.why ? `<br>${esc(x.why)}` : ''}`, a: insSg(x.diff), h: cur && x.k === 'pace' ? 'מעל הקצב' : 'מול הרגיל'});
}
const insMoveLine = x => insLine({act: 'ins-fx', id: x.f.id, dot: x.d > 0 ? 'up' : 'down', t: esc(x.f.name), s: `חיוב קבוע: ${ils(x.was)} ← ${ils(x.now)}, מ${mName(x.m)}`, a: insSg(x.d, true), h: 'בכל חיוב'});

function viewInsights() {
  const m = S.month, cl = insClosed(), sv = insSavings(), fx = insFixedNow(), fy = fx.reduce((s, f) => s + insYear(f), 0), U = insUsual();
  const hero = '<h1 class="hero">מה <span class="script blue">שווה</span> לדעת?</h1>';
  if (!cl.length) return `${hero}<div class="card"><p class="note" style="margin:0">התובנות נבנות מהחודשים שסגרת באקסל, ועדיין לא נטען לאפליקציה חודש סגור. באקסל: "5. ייצוא לאיפה הכסף", ואז טוענים כאן את הקובץ.</p>
      <button class="primary" data-act="sync">לטעינת קובץ מהאקסל</button></div>
      ${fx.length ? `<div class="label">בינתיים</div><div class="card inscard">${insLine({act: 'ins-fixed', t: 'הקבועות במחיר שנתי', s: `${fx.length} חיובים`, a: insIls(fy), h: 'בשנה'})}</div>` : ''}`;
  const noDet = cl.some(x => !insLines(x));
  // 1. saving
  const save = `<div class="sec-title inssec"><h2>איפה אפשר <span class="script blue">לחסוך</span>?</h2></div>
    <div class="card inscard">${sv.length ? sv.slice(0, 4).map(insSaveLine).join('') : '<p class="note" style="padding:12px 4px;margin:0">לא נמצא כרגע משהו בולט: אין התייקרויות, עמלות או סעיפים שקופצים בין החודשים.</p>'}
      ${sv.length > 4 ? insLine({act: 'ins-save', t: `ועוד ${sv.length - 4 === 1 ? 'דבר אחד' : `${sv.length - 4} דברים`} לבדוק`}) : ''}</div>
    <div class="card inscard" style="margin-top:10px">${insLine({act: 'ins-fixed', t: 'כל הקבועות במחיר שנתי', s: `${fx.length} חיובים${U && U.inc ? ` · ${Math.round(fy / 12 / U.inc * 100)}% מההכנסה הרגילה` : ''}`, a: insIls(fy), h: 'בשנה'})}</div>`;
  // 2. how the month ends, together with what changed
  const F = insForecast(m), ch = insChanges(m), closed = isClosed(m), cur = m === curMonth();
  let end = '';
  if (closed) {
    const b = dash(m).bal, o = insSummary(m), df = o.U ? b - o.usualBal : 0;
    end = `<button class="insend" data-act="ins-sum" data-id="${m}"><span>${mName(m)} נגמר עם ${b >= 0 ? 'עודף' : 'חוסר'} של</span><b class="${b >= 0 ? 'green' : 'red'}">${ils(Math.abs(b), 0)}</b>
      <small>${o.U ? `${insIls(Math.abs(df))} ${df >= 0 ? 'יותר טוב' : 'פחות טוב'} מהממוצע של ${esc(insMonthsTxt(o.U.ms))}` : 'לפי האקסל. זה החודש הסגור היחיד, ועוד אין למה להשוות'}</small></button>`;
  } else if (F) {
    const day = F.day;
    end = `<button class="insend" data-act="ins-fc" data-id="${m}"><span>סביר לסיים את ${mName(m)} עם</span><b class="${F.lo >= 0 ? 'green' : F.hi <= 0 ? 'red' : ''}">${insFcText(F)}</b>
      <small>${cur ? (day ? `לפי מה שנכתב עד ${day} בחודש, ומה שיוצא בדרך כלל אחר כך` : 'עוד לא יובא צ\'אט מהחודש הזה, ולכן זה לפי חודש רגיל') : 'לפי חודש רגיל'}. לחיצה מראה את החישוב</small></button>`;
  }
  const mv = m > curMonth() ? [] : insFxMoves(m), chT = (ch || []).slice(0, 4);
  const none = ch && !chT.length && !mv.length;
  const month = `<div class="sec-title inssec"><h2>${closed ? 'איך נגמר' : 'איך נסיים'} <span class="script blue">החודש</span>, ומה השתנה?</h2></div>
    <div class="card inscard">${end}
      ${chT.map(x => insChLine(x, m)).join('')}${mv.slice(0, 3).map(insMoveLine).join('')}
      ${none ? `<p class="note" style="padding:10px 4px;margin:0">${cur ? 'עד עכשיו כל הסעיפים בטווח הרגיל.' : 'כל הסעיפים היו בטווח הרגיל.'}</p>` : ''}
      ${ch ? insLine({act: 'ins-cats', id: m, t: 'כל הסעיפים מול הרגיל'}) : ''}</div>`;
  // 3. the rest: one row each, opens in a window
  const lastC = closed ? m : cl[cl.length - 1], g = insS().goal[lastC], ask = insGoalAsk(lastC), big = insBigAhead(6), bs = big.reduce((s, x) => s + x.a, 0), ms = insMissing();
  const row = (ic, act, id, t, s) => `<button class="txline insl insrow" data-act="${act}" data-id="${esc(id)}"><span class="gicon insic">${INS_IC[ic]}</span><div><div class="n">${t}</div><div class="d">${s}</div></div><div class="r go">${I.l}</div></button>`;
  const more = `<div class="label">עוד תובנות</div><div class="card inscard">
      ${row('sum', 'ins-sum', lastC, `${mName(lastC)} בסיכום`, ask ? 'יש החלטה קודמת לבדוק: קרתה?' : g && g.t ? `ההחלטה: ${esc(g.t)}` : 'מה השפיע, ומה מחליטים לחודש הבא')}
      ${row('big', 'ins-big', '', 'הוצאות גדולות שמתקרבות', big.length ? `${insIls(bs)} בחצי השנה הקרובה, כ־${insIls(bs / 6)} לחודש` : insS().big.length ? 'אין בחצי השנה הקרובה' : 'ביטוח רכב, חגים, טסט: להזין פעם אחת')}
      ${row('miss', 'ins-miss', '', 'מה לא נכתב בקבוצה', ms ? `נכתבו ${Math.round(ms.p * 100)}% מההוצאות השוטפות` : 'צריך קובץ מעודכן מהאקסל')}
      ${row('what', 'ins-wi', '', 'מה אם', 'איך שינוי ישפיע על חודש רגיל')}</div>`;
  const b = insBase();
  return `${hero}${save}${month}${more}
    <div class="card inscard" style="margin-top:10px">${row('base', 'ins-base', '', 'מה נחשב חודש רגיל', `${esc(insMonthsTxt(b))}${Object.keys(insS().oddTx).length || cl.some(x => insS().odd[x]) ? ', בלי מה שסימנת כחריג' : ''}`)}</div>
    ${b.length < 3 ? `<p class="note insfoot">יש ${b.length === 1 ? 'רק חודש אחד' : 'רק שני חודשים'} להשוואה, ולכן ההשוואות עוד לא יציבות. הן ישתפרו עם כל חודש שייסגר.</p>` : ''}
    ${noDet ? '<p class="note insfoot">חלק מהחודשים נטענו בלי פירוט שורות. ייצוא חדש מהאקסל ישלים אותם.</p>' : ''}`;
}

/* =============== windows =============== */
function insSaveSheet() { openSheet(() => `${head('כל מה שאפשר לבדוק')}<div class="card inscard">${insSavings().map(insSaveLine).join('')}</div>
    <p class="note insfoot">הסכומים הם לשנה, לפי המחיר של היום ולפי החודשים שנסגרו. לא מחברים אותם יחד: חלקם נוגעים באותו כסף.</p>`, {live: true}); }

// every fixed charge by what it costs in a year
function insFixedSheet(v) {
  const F = {'': 'הכל', fee: 'עמלות', sub: 'מנויים', mark: 'לברר ולבטל'}, st = {v: F[v] ? v : ''};
  const test = {'': () => true, fee: insIsFee, sub: f => f.xtype === 'מנוי', mark: f => insSt(f) && insSt(f).st !== 'keep'};
  openSheet(() => {
    const all = insFixedNow(), U = insUsual(), y = all.reduce((s, f) => s + insYear(f), 0);
    const list = all.filter(test[st.v]).sort((a, b) => insYear(b) - insYear(a));
    const saved = D.fixed.filter(f => insSt(f) && insSt(f).st === 'cancel' && f.to && f.to < curMonth());
    return `${head('הקבועות במחיר שנתי')}
      <div class="stat insstat"><div><b>${insIls(y)}</b><span>בשנה</span></div><div><b>${insIls(y / 12)}</b><span>בחודש, בממוצע</span></div><div><b>${U && U.inc ? Math.round(y / 12 / U.inc * 100) + '%' : '—'}</b><span>מההכנסה הרגילה</span></div></div>
      ${saved.length ? `<p class="note">בוטלו: ${esc(insList(saved.map(f => f.name)))}. זה ${insIls(saved.reduce((s, f) => s + insYear(f), 0))} פחות בשנה.</p>` : ''}
      <div class="chips" style="margin:4px 0 10px">${Object.entries(F).filter(([k]) => !k || all.some(test[k])).map(([k, n]) => `<button data-iv="${k}" class="${st.v === k ? 'on' : ''}">${n}</button>`).join('')}</div>
      ${list.length ? `<div class="card inscard">${list.map(f => { const s = insSt(f); return insLine({act: 'ins-fx', id: f.id, t: `${esc(f.name)}${s ? ` <span class="tag ${s.st === 'keep' ? 'ok' : 'y'}">${INS_ST[s.st]}</span>` : ''}`, s: `${ils(num(f.amount))} ${f.freq === '2m' ? 'כל חודשיים' : f.freq === 'list' ? `${(f.months || []).length} פעמים בשנה` : 'בחודש'}${catById(f.cat) ? ' · ' + esc(catById(f.cat).name) : ''}`, a: insIls(insYear(f)), h: 'בשנה'}); }).join('')}</div>` : '<p class="note" style="text-align:center">אין כאן חיובים</p>'}
      <p class="note insfoot">נכללים רק חיובים שמופיעים ברשימת הקבועות. לחיצה על חיוב מאפשרת לסמן מה לעשות איתו.</p>`;
  }, {live: true, mount(sh, e) { sh.addEventListener('click', ev => { const b = ev.target.closest('[data-iv]'); if (b) { st.v = b.dataset.iv; e.paint(); } }); }});
}
function insFxSheet(id) {
  openSheet(() => {
    const f = D.fixed.find(x => x.id === id); if (!f) return head('החיוב לא נמצא');
    const s = insSt(f), ser = insSeries(f), old = ser.length && Math.abs(ser[ser.length - 1].a - num(f.amount)) >= 0.01 ? [...ser, {m: '', a: num(f.amount)}] : ser;
    return `${head(esc(f.name))}
      <div class="txhero"><div class="amt">${insIls(insYear(f))}</div><div class="s">בשנה · ${ils(num(f.amount))} בכל חיוב</div></div>
      <div class="label">מה לעשות איתו?</div>
      <div class="seg">${Object.entries(INS_ST).map(([k, n]) => `<button data-act="ins-mark" data-id="${esc(id)}" data-v="${k}" class="${s && s.st === k ? 'on' : ''}">${n}</button>`).join('')}</div>
      <p class="note" style="margin:0 4px">${!s ? 'הסימון הוא תזכורת בלבד. הביטול עצמו נעשה מול החברה.' : s.st === 'keep' ? 'לא יופיע יותר ברשימת החיסכון.' : s.st === 'check' ? 'יישאר ברשימת החיסכון עד שמחליטים.' : f.xkey ? 'אם החיוב יופיע שוב בקובץ הבא מהאקסל, זה יקפוץ לראש רשימת החיסכון.' : 'אחרי שהחיוב הסתיים, כדאי לכתוב לו "עד חודש" בעריכה.'}</p>
      ${old.length ? `<div class="label">המחיר לאורך הזמן</div><div class="card" style="padding:4px 14px">${old.map((x, i) => `<div class="fxs-row"><span>${x.m ? mLabel(x.m) : 'עכשיו'}</span><b class="${i && x.a > old[i - 1].a + 0.01 ? 'red' : i && x.a < old[i - 1].a - 0.01 ? 'green' : ''}">${ils(x.a)}</b></div>`).join('')}</div>` : ''}
      <button class="ghost" data-act="fx-edit" data-id="${esc(id)}">עריכת החיוב</button>`;
  }, {live: true});
}
// how the forecast is made, line by line
function insFcSheet(m) {
  openSheet(() => {
    const F = insForecast(m); if (!F) return `${head('תחזית')}<p class="note">אין חודש סגור להשוואה.</p>`;
    const row = (t, v, s) => `<div class="txline"><div><div class="n">${t}</div>${s ? `<div class="d">${s}</div>` : ''}</div><div class="a ${v > 0 ? 'green' : ''}">${v < 0 ? '− ' : v > 0 ? '+ ' : ''}${ils(Math.abs(v), 0)}</div></div>`;
    const cur = m === curMonth();
    return `${head(`איך נסיים את ${mName(m)}`)}
      <div class="card" style="padding:4px 14px">
        ${row('הכנסות', F.inc, F.incGuess ? 'לא הוגדרו הכנסות צפויות, ולכן לפי חודש רגיל' : 'מה שנכנס ומה שעוד צפוי')}
        ${F.d.spent ? row('יצא עד עכשיו', -F.d.spent, cur && F.day ? `לפי מה שנכתב עד ${F.day} בחודש, כולל קבועות שכבר ירדו` : 'כולל קבועות') : ''}
        ${F.d.upc ? row('קבועות שעוד ירדו', -F.d.upc, `${F.d.upcoming.length === 1 ? 'חיוב אחד' : F.d.upcoming.length + ' חיובים'}`) : ''}
        ${F.loose >= 1 ? row('חיובים שחוזרים כל חודש ולא ברשימת הקבועות', -F.loose, 'לפי האשראי והבנק בחודשים הסגורים') : ''}
        ${F.rest >= 1 ? row('הוצאות שוטפות שעוד יבואו', -F.rest, `בחודש רגיל כ־${insIls(F.U.vari)}, ונשארו ${F.dim - F.day} מתוך ${F.dim} ימים`) : ''}
        ${F.miss >= 1 ? row('כנראה יצא ולא נכתב בקבוצה', -F.miss, 'לפי מה שהתגלה באקסל בחודשים הסגורים') : ''}
        ${F.big.map(x => row(esc(x.n), -x.a, 'הוצאה גדולה שהזנת לחודש הזה')).join('')}
        <div class="txline tot"><div><div class="n">= ${F.mid >= 0 ? 'עודף' : 'חוסר'} של בערך</div></div><div class="a ${F.mid >= 0 ? 'green' : 'red'}">${ils(Math.abs(F.mid), 0)}</div></div></div>
      <p class="note" style="margin:10px 4px">הטווח הסביר: <b>${insFcText(F)}</b>. ${F.U.n > 1 ? `הקצוות הם החודש הזול והחודש היקר מבין ${esc(insMonthsTxt(F.U.ms))}.` : `יש רק חודש סגור אחד להשוואה, ולכן הטווח הוא הערכה בלבד.`}</p>
      <p class="note" style="margin:10px 4px">זו הערכה. ב"יתרה צפויה" שבמסך הבית לא נכללות ההוצאות השוטפות שעוד יבואו, ולכן המספר שם גבוה יותר.</p>`;
  }, {live: true});
}
function insCatsSheet(m) {
  openSheet(() => {
    const U = insUsual(m), M = insMonth(m), cur = m === curMonth() && !isClosed(m); if (!U) return head('אין למה להשוות');
    const rows = cats().filter(c => !isIncome(c) && (U.cat[c.id] || M.cat[c.id])).map(c => ({c, u: U.cat[c.id] || {avg: 0, lo: 0, hi: 0}, now: M.cat[c.id] || 0})).sort((a, b) => Math.max(b.now, b.u.avg) - Math.max(a.now, a.u.avg));
    return `${head(`${mName(m)} מול הרגיל`)}<p class="note" style="margin:0 4px 8px">בלי חיובים קבועים ובלי הוצאות שסומנו כחריגות. ${cur ? `החודש עוד לא נגמר: כאן מה שיצא ${insDay(m) ? `עד ${insDay(m)} בחודש` : 'עד עכשיו'}, והרגיל הוא לחודש שלם.` : ''}</p>
      <div class="card inscard">${rows.map(r => { const mx = Math.max(1, r.now, r.u.hi), p = v => Math.max(0, Math.min(100, v / mx * 100)); return `<button class="txline insl insrng" data-act="ins-cat" data-id="${esc(r.c.id)}" data-v="${m}"><div style="flex:1"><div class="n" style="display:flex;justify-content:space-between"><span>${esc(r.c.name)}</span><b>${ils(r.now, 0)}</b></div>
        <div class="rng"><i class="u" style="right:${p(r.u.lo)}%;width:${Math.max(1.5, p(r.u.hi) - p(r.u.lo))}%"></i><i class="n1 ${r.now > r.u.hi * 1.05 ? 'hi' : ''}" style="right:${Math.min(98, p(r.now))}%"></i></div>
        <div class="d">${U.n > 1 && insRound(r.u.lo) !== insRound(r.u.hi) ? `רגיל: בין ${fmt(insRound(r.u.lo), 0)} ל־${insIls(r.u.hi)}` : `רגיל: כ־${insIls(r.u.avg)}`}</div></div></button>`; }).join('')}</div>
      <p class="note insfoot">הפס הבהיר הוא הטווח הרגיל, והקו הכהה הוא החודש הזה.</p>`;
  }, {live: true});
}
// the small purchases of the closed months, by what they were
function insSmallSheet() {
  openSheet(() => {
    const ms = insBase().filter(m => insMonth(m).L), by = new Map(); let n = 0, s = 0;
    for (const m of ms) for (const t of insMonth(m).L) { if (t.fx || t.odd || t.amount <= 0 || t.amount > 50) continue; n++; s += t.amount; const o = by.get(t.cat) || by.set(t.cat, {id: t.cat, n: 0, s: 0}).get(t.cat); o.n++; o.s += t.amount; }
    return `${head('קניות קטנות, עד 50 ₪')}<div class="stat insstat"><div><b>${Math.round(n / ms.length)}</b><span>בחודש</span></div><div><b>${insIls(s / ms.length)}</b><span>בחודש</span></div><div><b>${insIls(s / ms.length * 12)}</b><span>בשנה</span></div></div>
      <div class="label">לפי סעיף, בחודש רגיל</div><div class="card inscard">${[...by.values()].sort((a, b) => b.s - a.s).map(o => insLine({act: 'ins-cat', id: o.id, t: esc((catById(o.id) || {}).name), s: `כ־${Math.max(1, Math.round(o.n / ms.length))} בחודש`, a: insIls(o.s / ms.length), h: 'בחודש'})).join('')}</div>
      <p class="note insfoot">לפי ${esc(insMonthsTxt(ms))}.</p>`;
  }, {live: true});
}
function insMissSheet() {
  openSheet(() => {
    const X = insMissing(); if (!X) return `${head('מה לא נכתב בקבוצה')}<p class="note">בשביל זה צריך את פירוט החודשים הסגורים. באקסל: "5. ייצוא לאיפה הכסף", ואז טוענים כאן את הקובץ.</p><button class="ghost" data-act="sync">חיבור לאקסל</button>`;
    return `${head('מה לא נכתב בקבוצה')}
      <p style="margin:0 4px 10px;line-height:1.55">מתוך ההוצאות השוטפות בחודשים הסגורים, <b>${Math.round(X.p * 100)}%</b> נכתבו בקבוצה. השאר, ${insIls(X.miss / X.ms.length)} בחודש בממוצע, התגלה רק באשראי או בבנק.</p>
      <div class="card" style="padding:6px 14px">${X.months.map(x => `<div class="insbar"><span>${mName(x.m)}</span><i><i style="width:${Math.round(x.p * 100)}%"></i></i><b>${Math.round(x.p * 100)}%</b></div>`).join('')}</div>
      ${X.rows.length ? `<div class="label">איפה הכי הרבה נשכח</div><div class="card inscard">${X.rows.slice(0, 6).map(r => insLine({act: 'ins-cat', id: r.id, t: esc((catById(r.id) || {}).name), s: `נכתבו ${Math.round(r.p * 100)}% · ${r.n === 1 ? 'הוצאה אחת' : r.n + ' הוצאות'} לא נכתבו`, a: insIls(r.miss / X.ms.length), h: 'בחודש'})).join('')}</div>
      <div class="label">ההוצאות הגדולות שלא נכתבו</div><div class="card" style="padding:4px 14px">${X.lines.slice(0, 8).map(t => txLine(t, {compact: true, date: true})).join('')}</div>` : ''}
      <p class="note insfoot">קבועות לא נספרות, כי הן ממילא לא נכתבות בקבוצה. התחזית לסוף החודש כבר מביאה את זה בחשבון.</p>`;
  }, {live: true});
}
// months and expenses that should not teach the app what is usual
function insBaseSheet() {
  openSheet(() => {
    const z = insS(), cl = insClosed(), lines = cl.flatMap(m => (insLines(m) || []).filter(t => !t.fx && t.amount > 0).map(t => ({...t, m, key: insOddKey(m, t)})));
    // only lines that stand out in their own section: a weekly shop is not exceptional just because it is a big sum
    const inCat = {}; for (const t of lines) (inCat[t.cat] = inCat[t.cat] || []).push(t.amount);
    const mid = c => { const a = inCat[c].slice().sort((x, y) => x - y); return a[Math.floor((a.length - 1) / 2)]; };
    const top = lines.filter(t => t.odd || (t.amount >= 500 && (inCat[t.cat].length < cl.length * 2 || t.amount > mid(t.cat) * 2))).sort((a, b) => (b.odd ? 1 : 0) - (a.odd ? 1 : 0) || b.amount - a.amount).slice(0, 15);
    const sw = (on, act, id, t, s) => `<button class="shopt" role="switch" aria-checked="${on ? 'true' : 'false'}" data-act="${act}" data-id="${esc(id)}"><span>${t}${s ? `<small>${s}</small>` : ''}</span><span class="sw"><i></i></span></button>`;
    return `${head('מה נחשב חודש רגיל')}<p class="note" style="margin:0 4px 8px">הרגיל הוא הממוצע של החודשים הסגורים. חודש או הוצאה שלא מייצגים, כמו חגים או מקרר חדש, אפשר לסמן כחריגים. זה משפיע רק על התובנות.</p>
      <div class="label">חודשים חריגים</div><div class="card shopts">${cl.map(m => sw(z.odd[m], 'ins-odd', m, mLabel(m), `הוצאות שוטפות: ${insIls(insMonth(m).vari)}`)).join('')}</div>
      ${cl.every(m => z.odd[m]) ? '<p class="note" style="margin:8px 4px">כל החודשים סומנו, ולכן בינתיים מחשבים לפי כולם.</p>' : ''}
      ${top.length ? `<div class="label">הוצאות חריגות</div><div class="card shopts">${top.map(t => sw(t.odd, 'ins-oddtx', t.key, `${esc(t.desc)} · ${ils(t.amount, 0)}`, `${esc((catById(t.cat) || {}).name || '')} · ${mName(t.m)}`) + (t.odd ? `<button class="insagain" data-act="ins-again" data-id="${esc(t.key)}">חוזר כל שנה? להוסיף להוצאות הגדולות</button>` : '')).join('')}</div>` : ''}`;
  }, {live: true});
}
/* ---- big expenses ---- */
const INS_BIG = ['ביטוח רכב', 'טסט', 'ביטוח דירה', 'חגי תשרי', 'פסח', 'ימי הולדת', 'חופשה', 'חוגים'];
function insBigSheet() {
  openSheet(() => {
    const cur = curMonth(), all = insBigIn(cur, addM(cur, 11)), open = all.filter(x => !x.paid), h = open.filter(x => x.m <= addM(cur, 5)), hs = h.reduce((s, x) => s + x.a, 0), U = insUsual();
    const names = new Set(insS().big.map(b => b.n)), sug = INS_BIG.filter(n => !names.has(n));
    return `${head('הוצאות גדולות שמתקרבות')}
      ${open.length ? `<div class="stat insstat"><div><b>${insIls(hs)}</b><span>בחצי השנה הקרובה</span></div><div><b>${insIls(hs / 6)}</b><span>לשים בצד כל חודש</span></div><div><b>${insIls(open.reduce((s, x) => s + x.a, 0))}</b><span>ב־12 החודשים</span></div></div>
        ${U && hs ? `<p class="note">בחודש רגיל נשארים כ־${insIls(U.bal)}. ${U.bal - hs / 6 >= 0 ? `אחרי מה ששמים בצד נשארים כ־${insIls(U.bal - hs / 6)}.` : `זה פחות ממה שצריך לשים בצד: חסרים כ־${insIls(hs / 6 - U.bal)} בחודש.`}</p>` : ''}` : '<p class="note" style="margin:0 4px 8px">מזינים פעם אחת הוצאות שידועות מראש, והן נכנסות לתחזית של החודש שלהן. כך עודף בחודש שקט לא נראה כמו כסף פנוי.</p>'}
      ${all.length ? `<div class="card inscard">${all.map(x => insLine({act: x.fixed ? 'ins-fx' : 'ins-bigone', id: x.fixed ? x.f.id : x.b.id, v: x.m, t: `${esc(x.n)}${x.paid ? ' <span class="tag ok">שולם</span>' : ''}`, s: `${mLabel(x.m)} · ${x.fixed ? 'מהקבועות' : INS_EV[x.b.ev] || INS_EV[0]}`, a: ils(x.a, 0)})).join('')}</div>` : ''}
      <button class="primary" data-act="ins-bigedit" data-id="">הוספת הוצאה גדולה</button>
      ${sug.length ? `<div class="label">רעיונות להתחלה</div><div class="chips">${sug.map(n => `<button data-act="ins-bigedit" data-id="" data-v="${esc(n)}">${esc(n)}</button>`).join('')}</div>` : ''}`;
  }, {live: true});
}
function insBigOne(id, m) {
  openSheet(() => {
    const b = insS().big.find(x => x.id === id), x = b && insBigIn(m, m).find(y => y.b === b); if (!x) return head('ההוצאה הוסרה');
    return `${head(esc(x.n))}<div class="txhero"><div class="amt">${ils(x.a, 0)}</div><div class="s">${mLabel(m)} · ${INS_EV[b.ev] || INS_EV[0]}</div>${x.hit ? `<div class="orig">נמצאה הוצאה מתאימה: ${esc(x.hit.desc)} – ${ils(x.hit.amount)}</div>` : ''}</div>
      <button class="primary" data-act="ins-bigpaid" data-id="${esc(id)}" data-v="${m}">${x.paid ? 'עוד לא שולם' : 'שולם'}</button><button class="ghost" data-act="ins-bigedit" data-id="${esc(id)}">עריכה</button>`;
  }, {live: true});
}
function insBigEdit(id, name, amount, ym) {
  const b0 = insS().big.find(b => b.id === id), st = b0 ? clone(b0) : {id: 'b' + uid(), n: name || '', a: amount || '', ym: ym || addM(curMonth(), 1), ev: 12};
  const e = openSheet(() => `${head(b0 ? 'עריכת הוצאה גדולה' : 'הוצאה גדולה חדשה')}
    <label class="field"><span>שם</span><input class="inp" id="ib-n" value="${esc(st.n)}" placeholder="למשל: ביטוח רכב"></label>
    <div class="row2"><label class="field"><span>סכום ₪</span><input class="inp" id="ib-a" inputmode="decimal" value="${esc(st.a)}"></label>
      <label class="field"><span>החודש הבא שבו היא תרד</span><input class="inp" type="month" id="ib-m" value="${esc(st.ym)}"></label></div>
    <label class="field"><span>חוזרת</span><select class="inp" id="ib-e">${[12, 6, 3, 0].map(k => `<option value="${k}" ${+st.ev === k ? 'selected' : ''}>${INS_EV[k]}</option>`).join('')}</select></label>
    <button class="primary" id="ib-ok">שמירה</button>${b0 ? '<button class="ghost danger" id="ib-del">מחיקה</button>' : ''}`, {
    mount(sh) { sh.addEventListener('click', ev => {
      const b = ev.target.closest('button'); if (!b) return;
      if (b.id === 'ib-ok') {
        const n = $('#ib-n', sh).value.trim(), a = num($('#ib-a', sh).value), ym = $('#ib-m', sh).value; if (!n || !(a > 0) || !insMonthOk(ym)) return toast('צריך שם, סכום וחודש');
        const z = insS(), twin = z.big.find(x => x.id !== st.id && catKey(x.n) === catKey(n));
        if (twin && !b.dataset.sure) { b.dataset.sure = 1; b.textContent = 'כבר יש הוצאה בשם הזה. לשמור בכל זאת?'; return; }
        const v = {...st, n, a: r2(a), ym, ev: +$('#ib-e', sh).value}; if (b0) Object.assign(b0, v); else z.big.push(v);
        save(); closeSheet(e); render(); refreshSheets(); toast('נשמר');
      }
      if (b.id === 'ib-del') { if (!b.dataset.sure) { b.dataset.sure = 1; b.textContent = 'בטוח? לחיצה נוספת מוחקת'; return; } insS().big = insS().big.filter(x => x.id !== id); save(); stack.slice().reverse().filter(x => x.insOne || x === e).forEach(x => closeSheet(x)); render(); refreshSheets(); }
    }); }
  });
}
/* ---- summary and one decision ---- */
// the last decision that was not answered yet, from a closed month before this one
function insGoalAsk(m) { const z = insS().goal, k = Object.keys(z).filter(x => insMonthOk(x) && x < m && z[x] && z[x].t && !z[x].res).sort().pop(); return k ? {m: k, ...z[k]} : null; }
const INS_RES = {yes: 'קרתה', part: 'חלקית', no: 'לא קרתה'};
function insSumSheet(m) {
  if (!isClosed(m)) return;
  if (S.month !== m) { S.month = m; render(); }
  openSheet(() => {
    const o = insSummary(m), d = o.d, z = insS().goal, g = z[m], ask = insGoalAsk(m), done = Object.keys(z).filter(x => x < m && z[x].t && z[x].res).sort().pop();
    const sug = [...new Set(insSavings().map(x => x.goal).filter(Boolean))].slice(0, 4);
    return `${head(`${mName(m)} בסיכום`)}
      <div class="stat insstat"><div><b>${ils(d.incExp, 0)}</b><span>הכנסות</span></div><div><b>${ils(d.total, 0)}</b><span>הוצאות</span></div><div><b class="${d.bal >= 0 ? 'green' : 'red'}">${ils(Math.abs(d.bal), 0)}</b><span>${d.bal >= 0 ? 'עודף' : 'חוסר'}</span></div></div>
      ${o.U ? `<div class="label">מה השפיע, מול ${esc(insMonthsTxt(o.U.ms))}</div>${o.rows.length ? `<div class="card inscard">${o.rows.map(r => r.id ? insLine({act: 'ins-cat', id: r.id, v: m, dot: r.good ? 'down' : 'up', t: esc(r.name), s: esc(r.why), a: insSg(r.diff), h: 'מול הרגיל'})
        : insLine({act: r.k === 'inc' ? 'incdet' : 'ins-base', dot: r.good ? 'down' : 'up', t: esc(r.name), a: insSg(r.diff), h: r.k === 'inc' ? 'מול הרגיל' : 'בחודש הזה'})).join('')}</div>` : '<p class="note" style="text-align:center">חודש רגיל: שום סעיף לא חרג.</p>'}` : '<p class="note">זה החודש הסגור הראשון, ולכן עוד אין השוואה.</p>'}
      ${ask ? `<div class="label">ההחלטה מ${mName(ask.m)}</div><div class="card"><p style="margin:0 0 10px;line-height:1.5">${esc(ask.t)}</p><div class="seg" style="margin:0">${Object.entries(INS_RES).map(([k, n]) => `<button data-act="ins-res" data-id="${ask.m}" data-v="${k}">${n}</button>`).join('')}</div></div>`
        : done ? `<p class="note" style="margin:12px 4px 0">ההחלטה מ${mName(done)}: ${esc(z[done].t)}. ${INS_RES[z[done].res] || ''}.</p>` : ''}
      <div class="label">החלטה אחת לחודש הבא</div>
      ${g && g.t ? `<div class="card fl-row"><span style="line-height:1.5">${esc(g.t)}</span><button class="smallbtn" data-act="ins-goal" data-id="${m}">שינוי</button></div>`
        : `<div class="chips">${sug.map(t => `<button data-act="ins-setgoal" data-id="${m}" data-v="${esc(t)}">${esc(t)}</button>`).join('')}<button class="more" data-act="ins-goal" data-id="${m}">משהו אחר…</button></div>`}
      <button class="ghost" data-act="ins-share" data-id="${m}" style="margin-top:16px">שיתוף הסיכום</button>`;
  }, {live: true});
}
/* ---- what if ---- */
function insWiSheet() {
  openSheet(() => {
    const U = insUsual(); if (!U) return `${head('מה אם')}<p class="note">אין עדיין חודש סגור להתחיל ממנו.</p>`;
    const wi = insS().wi, mon = wi.filter(x => !x.once).reduce((s, x) => s + num(x.a), 0), once = wi.filter(x => x.once).reduce((s, x) => s + num(x.a), 0), b = U.bal + mon;
    const v = x => `<b class="${x >= 0 ? 'green' : 'red'}">${x < 0 ? '−' : ''}${insIls(Math.abs(x))}</b>`;
    const inc = cats().filter(c => isIncome(c) && !c.archived).map(c => ({c, a: insAvg(U.ms.map(m => monthData(m).byCat[c.id] || 0))})).filter(x => x.a >= 1000).sort((a, b2) => b2.a - a.a).slice(0, 3);
    return `${head('מה אם')}<p class="note" style="margin:0 4px 8px">מתחילים מחודש רגיל ורואים מה כל שינוי עושה. שום דבר כאן לא משנה את הנתונים.</p>
      <div class="card"><table class="instbl"><thead><tr><th></th><th>היום</th><th>אחרי השינויים</th></tr></thead><tbody>
        <tr><td>${b < 0 || U.bal < 0 ? 'עודף או חוסר בחודש' : 'עודף בחודש'}</td><td>${v(U.bal)}</td><td>${v(b)}</td></tr><tr><td>בשנה</td><td>${v(U.bal * 12)}</td><td>${v(b * 12 + once)}</td></tr></tbody></table></div>
      ${wi.length ? `<div class="label">השינויים</div><div class="card inscard">${wi.map(x => `<div class="txline"><div><div class="n">${esc(x.n)}</div><div class="d">${x.once ? 'פעם אחת' : 'כל חודש'}</div></div><div class="fl-row"><div class="a ${num(x.a) > 0 ? 'green' : ''}">${insSg(num(x.a), true)}</div><button class="x-btn" data-act="ins-widel" data-id="${esc(x.id)}" aria-label="הסרה">✕</button></div></div>`).join('')}</div>` : ''}
      <div class="label">להוסיף שינוי</div><div class="chips"><button data-act="ins-wiadd" data-v="exp">הוצאה חדשה</button><button data-act="ins-wiadd" data-v="less">הוצאה שיורדת</button><button data-act="ins-wiadd" data-v="inc">הכנסה נוספת</button>
        ${inc.map(x => `<button data-act="ins-wino" data-id="${esc(x.c.id)}" data-v="${Math.round(x.a)}">חודש בלי ${esc(x.c.name)}</button>`).join('')}</div>
      <p class="note insfoot">חודש רגיל: הממוצע של ${esc(insMonthsTxt(U.ms))}, בלי הוצאות שסומנו כחריגות ובלי ההוצאות הגדולות שהזנת.</p>`;
  }, {live: true});
}
function insWiAdd(k) {
  const T = {exp: ['הוצאה חדשה', 'למשל: חוג', -1], less: ['הוצאה שיורדת', 'למשל: ביטול מנוי', 1], inc: ['הכנסה נוספת', 'למשל: תוספת לשכר', 1]}[k]; if (!T) return;
  const st = {once: false}, e = openSheet(() => `${head(T[0])}<label class="field"><span>שם</span><input class="inp" id="iw-n" placeholder="${T[1]}"></label>
    <label class="field"><span>סכום ₪</span><input class="inp" id="iw-a" inputmode="decimal"></label>
    <div class="seg" style="margin-top:12px"><button data-o="" class="on">כל חודש</button><button data-o="1">פעם אחת</button></div><button class="primary" id="iw-ok">הוספה</button>`, {
    mount(sh) { sh.addEventListener('click', ev => {
      const b = ev.target.closest('button'); if (!b) return;
      if (b.dataset.o != null) { st.once = !!b.dataset.o; sh.querySelectorAll('[data-o]').forEach(x => x.classList.toggle('on', x === b)); }
      if (b.id === 'iw-ok') { const a = num($('#iw-a', sh).value); if (!(a > 0)) return toast('צריך סכום'); insS().wi.push({id: 'w' + uid(), n: $('#iw-n', sh).value.trim() || T[0], a: T[2] * r2(a), once: st.once}); save(); closeSheet(e); render(); refreshSheets(); }
    }); }
  });
}

/* =============== taps =============== */
// the button that was tapped has the focus, and refreshSheets() leaves such a window alone – so it is let go first
const insDone = () => { const a = document.activeElement; if (a && a.tagName === 'BUTTON') a.blur(); save(); render(); refreshSheets(); };
const INS_ACT = {
  'ins-save': () => insSaveSheet(),
  'ins-fixed': el => insFixedSheet(el.dataset.v || ''),
  'ins-fx': el => insFxSheet(el.dataset.id),
  'ins-mark': el => { const z = insS().fx, id = el.dataset.id, v = el.dataset.v; if (z[id] && z[id].st === v) delete z[id]; else z[id] = {st: v, at: curMonth()}; insDone(); },
  'ins-fc': el => insFcSheet(el.dataset.id || S.month),
  'ins-cats': el => insCatsSheet(el.dataset.id),
  // the section's own window, on the month the line speaks about
  'ins-cat': el => { const m = el.dataset.v; if (insMonthOk(m) && m !== S.month) { S.month = m; render(); } else if (!m && !isClosed(S.month)) { const c = insClosed(); S.month = c[c.length - 1]; render(); } catSheet(el.dataset.id); },
  'ins-small': () => insSmallSheet(),
  'ins-miss': () => insMissSheet(),
  'ins-base': () => insBaseSheet(),
  'ins-odd': el => { const z = insS().odd, m = el.dataset.id; if (z[m]) delete z[m]; else z[m] = true; insDone(); },
  'ins-oddtx': el => { const z = insS().oddTx, k = el.dataset.id; if (z[k]) delete z[k]; else z[k] = true; insDone(); },
  'ins-again': el => { const [m, , a, ...n] = el.dataset.id.split('|'); let ym = addM(m, 12); while (ym < curMonth()) ym = addM(ym, 12); insBigEdit('', n.join('|'), a, ym); },
  'ins-big': () => insBigSheet(),
  'ins-bigone': el => { insBigOne(el.dataset.id, el.dataset.v); stack[stack.length - 1].insOne = true; },
  'ins-bigedit': el => insBigEdit(el.dataset.id, el.dataset.v),
  'ins-bigpaid': el => { const b = insS().big.find(x => x.id === el.dataset.id), m = el.dataset.v; if (!b) return; const now = insBigIn(m, m).find(x => x.b === b); b.paid = {...(b.paid || {}), [m]: !(now && now.paid)}; insDone(); },
  'ins-sum': el => insSumSheet(el.dataset.id),
  'ins-goto': el => { ACT.view({dataset: {v: 'insights'}}); insSumSheet(el.dataset.id); },
  'ins-res': el => { const g = insS().goal[el.dataset.id]; if (g) { g.res = el.dataset.v; insDone(); } },
  'ins-setgoal': el => { insS().goal[el.dataset.id] = {t: el.dataset.v, at: todayStr()}; insDone(); },
  'ins-goal': el => { const m = el.dataset.id; askText('החלטה אחת לחודש הבא', (insS().goal[m] || {}).t || '', v => { const z = insS().goal; if (v) z[m] = {t: v.slice(0, 200), at: todayStr()}; else delete z[m]; insDone(); }); },
  'ins-share': el => { S.month = el.dataset.id; shareSheet({ins: true}); },
  'ins-wi': () => insWiSheet(),
  'ins-wiadd': el => insWiAdd(el.dataset.v),
  'ins-wino': el => { const c = catById(el.dataset.id); if (!c) return; insS().wi.push({id: 'w' + uid(), n: `חודש בלי ${c.name}`, a: -num(el.dataset.v), once: true}); insDone(); },
  'ins-widel': el => { insS().wi = insS().wi.filter(x => x.id !== el.dataset.id); insDone(); },
};
