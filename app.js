{
'use strict';
const CFG = window.APP_CONFIG;
const MONTHS = ['ינואר','פברואר','מרץ','אפריל','מאי','יוני','יולי','אוגוסט','ספטמבר','אוקטובר','נובמבר','דצמבר'];
const SCOPES = ['Files.ReadWrite'];
const GRAPH = 'https://graph.microsoft.com/v1.0';
const CASH = 'עו״ש';       // תשלום שיורד מיד מהעו״ש (ביט, מזומן, העברה)
const CREDIT = 'אשראי';    // יורד ב-10 לחודש הבא
// תאי הקלט בגיליון כללי מזוהים לפי שם קבוע באקסל, כך שאפשר להזיז אותם. ברירת מחדל אם השם חסר:
const NAMES = { BankBalance: ['כללי', 'P9'], BankDate: ['כללי', 'P10'], PrevCredit: ['כללי', 'P11'] };

const $ = id => document.getElementById(id);
const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const nis = n => Math.round(n).toLocaleString('he-IL') + ' ₪';
const num = v => typeof v === 'number' ? v : (parseFloat(String(v).replace(/[^\d.-]/g, '')) || 0);
const empty = v => v === '' || v === null || v === undefined;

// ---------- dates: Excel serial <-> local date ----------
const EPOCH = Date.UTC(1899, 11, 30);
const toSerial = (y, m, d) => (Date.UTC(y, m - 1, d) - EPOCH) / 86400000;
const todayParts = () => { const t = new Date(); return [t.getFullYear(), t.getMonth() + 1, t.getDate()]; };
const todaySerial = () => toSerial(...todayParts());
const serialParts = s => { const d = new Date(EPOCH + Math.round(num(s)) * 86400000); return [d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate()]; };
const isoOf = (y, m, d) => `${y}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
const fmtDay = s => { if (empty(s) || !num(s)) return ''; const [, m, d] = serialParts(s); return `${d}.${m}`; };
// אשראי נרשם בתאריך החיוב: 10 לחודש שאחרי חודש הטבלה
const creditDate = mi => mi === 11 ? toSerial(CFG.year + 1, 1, 10) : toSerial(CFG.year, mi + 2, 10);
// קנייה באשראי עד ה-9 בחודש יורדת בחיוב של ה-10 באותו חודש; מה-10 ואילך בחיוב של החודש הבא
const earlyCredit = mi => toSerial(CFG.year, mi + 1, 10);
const chargeDate = (mi, date) => date && serialParts(date)[2] < 10 ? earlyCredit(mi) : creditDate(mi);
const isCredit = (mi, date) => date === creditDate(mi) || date === earlyCredit(mi);

// ---------- state ----------
const st = {
  tab: 'add', type: 'הוצאה', cat: '', pay: CASH, open: false, edit: null,
  m: 0, cur: (() => { const [y, m] = todayParts(); return y === CFG.year ? m - 1 : y > CFG.year ? 11 : 0; })(),
  fileId: null, data: {}, cats: [], goals: [], bank: null, loading: false
};
const store = {
  get(k, d) { try { const v = localStorage.getItem(k); return v ? JSON.parse(v) : d; } catch { return d; } },
  set(k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch {} }
};
st.m = st.cur;
let queue = store.get('queue', []), failed = store.get('failed', []);
st.applied = []; // נשלחו לאקסל אבל עוד לא נטענו מחדש

// ---------- auth ----------
const msalApp = new msal.PublicClientApplication({
  auth: { clientId: CFG.clientId, authority: 'https://login.microsoftonline.com/consumers', redirectUri: location.origin + location.pathname },
  cache: { cacheLocation: 'localStorage' }
});
async function token() {
  const acc = msalApp.getAllAccounts()[0];
  if (!acc) { showLogin(); throw new Error('login'); }
  try { return (await msalApp.acquireTokenSilent({ scopes: SCOPES, account: acc })).accessToken; }
  catch (e) {
    if (!navigator.onLine) throw new TypeError('offline');
    await msalApp.acquireTokenRedirect({ scopes: SCOPES, account: acc });
    throw new Error('redirect');
  }
}
function showLogin(err) { window.SPL && SPL.done(); $('login').hidden = false; $('loginErr').textContent = err || ''; }

// ---------- graph ----------
const spl = { n: 0, of: 0 }; // התקדמות מסך הטעינה בטעינה הראשונה
async function g(path, opt = {}) {
  const t = await token();
  const r = await fetch(GRAPH + path, { ...opt, headers: { Authorization: 'Bearer ' + t, 'Content-Type': 'application/json' } });
  if (spl.of && window.SPL) SPL.set(40 + 57 * Math.min(1, ++spl.n / spl.of));
  if (!r.ok) { const e = new Error('Graph ' + r.status); e.status = r.status; e.body = await r.text(); throw e; }
  return r.status === 204 ? null : r.json();
}
const wb = () => `/me/drive/items/${st.fileId}/workbook`;
const enc = encodeURIComponent;
const tblRange = name => g(`${wb()}/tables/${enc(name)}/range?$select=values`).then(r => r.values);
const nameAddr = async n => {
  if (st.addr && st.addr[n]) return st.addr[n];
  let a = NAMES[n];
  try {
    const r = await g(`${wb()}/names/${enc(n)}/range?$select=address`);
    const i = r.address.lastIndexOf('!');
    a = [r.address.slice(0, i).replace(/^'|'$/g, '').replace(/''/g, "'"), r.address.slice(i + 1).replace(/\$/g, '')];
  } catch (e) {
    if (!e || e.status !== 404) throw e;
    // השם עוד לא קיים בקובץ: יוצרים אותו על הכתובת הרגילה, ומעכשיו אפשר להזיז את התא באקסל
    const ref = "='" + a[0] + "'!$" + a[1].replace(/\d+/, d => '$' + d);
    try { await g(`${wb()}/names/add`, { method: 'POST', body: JSON.stringify({ name: n, reference: ref, comment: 'תא קלט של אפליקציית ניהול תקציב' }) }); } catch (e2) { /* לא קריטי */ }
  }
  (st.addr = st.addr || {})[n] = a; return a;
};
const shRange = (sheet, addr) => g(`${wb()}/worksheets/${enc(sheet)}/range(address='${addr}')?$select=values`).then(r => r.values);
const patchShRange = (sheet, addr, values, numberFormat) => g(`${wb()}/worksheets/${enc(sheet)}/range(address='${addr}')`, { method: 'PATCH', body: JSON.stringify(numberFormat ? { values, numberFormat } : { values }) });
const patchRow = (name, i, values) => g(`${wb()}/tables/${enc(name)}/rows/itemAt(index=${i})`, { method: 'PATCH', body: JSON.stringify({ values: [values] }) });
const addRow = (name, values) => g(`${wb()}/tables/${enc(name)}/rows/add`, { method: 'POST', body: JSON.stringify({ values: [values] }) });

async function fileId() {
  if (st.fileId) return st.fileId;
  const path = CFG.filePath.split('/').map(enc).join('/');
  st.fileId = (await g(`/me/drive/root:/${path}?$select=id`)).id;
  return st.fileId;
}

// table -> {cols, rows:[{i, cells}]}
function parseTable(values) {
  const cols = values[0].map(String);
  return { cols, rows: values.slice(1).map((cells, i) => ({ i, cells })) };
}
const col = (t, name) => t.cols.indexOf(name);

async function loadMonth(mi) {
  const mn = MONTHS[mi];
  const [exp, fix, inc, sav, bud, todo] = await Promise.all([
    tblRange('הוצאות_' + mn), tblRange('קבועות_' + mn), tblRange('הכנסות_' + mn), tblRange('חיסכון_' + mn), shRange(mn, 'F13:H26'), shRange(mn, 'B34:B34').catch(() => [['']])
  ]);
  st.data[mi] = { exp: parseTable(exp), fix: parseTable(fix), inc: parseTable(inc), sav: parseTable(sav),
    bud: bud.filter(r => !empty(r[0])).map(r => ({ name: String(r[0]), budget: num(r[1]), spent: num(r[2]) })), todo: String((todo && todo[0] && todo[0][0]) || '').trim() };
}
async function loadAll() {
  if (st.loading) { st.again = true; return; } st.loading = true; st.again = false; setSync();
  try {
    await fileId();
    st.addr = null;
    await flush();
    const need = [...new Set([st.m, st.m - 1, st.cur, st.cur - 1])].filter(i => i >= 0);
    if (!st.splDone) spl.of = 7 + 6 * need.length;
    const [cats, goals, bank, prev] = await Promise.all([
      shRange('הגדרות', 'A4:C30'), tblRange('חסכונות').then(v => v.slice(1)), shRange('הגדרות', 'G3:M22'), (async () => { // גם מוודא שהשמות הקבועים קיימים בקובץ
        const [, , a] = await Promise.all([nameAddr('BankBalance').catch(() => 0), nameAddr('BankDate').catch(() => 0), nameAddr('PrevCredit')]); return shRange(a[0], a[1]);
      })().catch(() => [[0]]), ...need.map(loadMonth)
    ]);
    st.cats = cats.map(r => r[0]).filter(v => !empty(v)).map(String);
    st.goalNames = cats.map(r => r[2]).filter(v => !empty(v)).map(String);
    st.goals = goals.filter(r => !empty(r[0])).map(r => ({ name: String(r[0]), now: num(r[3]), target: num(r[4]) }));
    st.prevCard = num(prev && prev[0] && prev[0][0]);
    st.bank = num(bank[0][1]) || bank[0][1] === 0 ? { v: num(bank[0][1]), at: num(bank[1][1]) } : null;
    // חישוב הכסף הנזיל מגיליון הגדרות (G6:L22), כדי שהאפליקציה והאקסל יציגו אותו מספר
    const t = bank[17], av = bank[19] && bank[19][1];
    st.xl = st.bank && typeof av === 'number' ? { inA: num(t[1]), sav: num(t[2]), cash: num(t[3]), card: num(t[4]) + num(t[6]), fixed: num(t[5]), av } : null;
    st.err = null; st.applied = [];
  } catch (e) { handleErr(e); }
  st.loading = false; setSync();
  if (!st.splDone) { st.splDone = 1; spl.of = 0; window.SPL && SPL.done(); }
  clearTimeout(st.retryT); if (queue.length && !st.again) st.retryT = setTimeout(loadAll, 20000); // ניסיון חוזר אוטומטי
  if (st.again) return loadAll();
  if (st.tab === 'add' && $('amt') && $('amt').value) head(); else render();
  monthNote();
}
// מה-11 לחודש: הודעה אחת בחודש עם מה שכתוב ב"מה עושים החודש" באקסל
function monthNote() {
  const [y, m, d] = todayParts(), key = y + '-' + m, t = st.data[m - 1] && st.data[m - 1].todo;
  if (y !== CFG.year || d < 11 || !t || localStorage.getItem('budget.noteSeen') === key || !$('note').hidden) return;
  $('noteH').textContent = 'מה עושים ב' + MONTHS[m - 1]; $('noteT').textContent = t; $('note').hidden = false;
  $('noteOk').onclick = () => { localStorage.setItem('budget.noteSeen', key); $('note').hidden = true; };
}
function handleErr(e) {
  if (e.message === 'login' || e.message === 'redirect') return;
  if (e instanceof TypeError) { st.err = 'offline'; return; }
  st.err = e.status === 404 ? 'הקובץ לא נמצא ב-OneDrive: ' + CFG.filePath : 'שגיאה בחיבור לקובץ (' + (e.status || e.message) + ')';
  toast(st.err, true);
}

// ---------- writes (with offline queue) ----------
// op: {k:'exp'|'inc'|'sav', m, vals:{...}} | {k:'bank', v, at} | {k:'del', t, m, i}
const TBL = { exp: 'הוצאות_', inc: 'הכנסות_', sav: 'חיסכון_' };
function cellsFor(t, kind, m, v) {
  const cells = t.cols.map(() => ''), put = (c, x) => { const j = col(t, c); if (j >= 0) cells[j] = x; };
  if (kind === 'exp') { put('קטגוריה', v.cat); put('תיאור', v.desc); put('תאריך', v.pay === CREDIT ? chargeDate(m, v.date) : v.date); put('סכום', v.amt); }
  else if (kind === 'inc') { put('תיאור', v.desc); put('תאריך', v.date); put('סכום', v.amt); }
  else { put('מטרה', v.cat); put('תיאור', v.desc); put('תאריך', v.date); put('סכום', v.amt); }
  return cells;
}
async function run(op) {
  await fileId();
  if (op.k === 'bank') {
    const [b, d] = await Promise.all([nameAddr('BankBalance'), nameAddr('BankDate')]);
    await patchShRange(b[0], b[1], [[op.v]], [['#,##0"₪"']]);
    return patchShRange(d[0], d[1], [[op.at]], [['dd/mm/yyyy']]);
  }
  const mn = MONTHS[op.m];
  if (op.k === 'del') {
    const name = TBL[op.t] + mn;
    const t = parseTable(await tblRange(name));
    const row = t.rows[op.i];
    const cleared = row && t.cols.map((c, j) => op.t === 'sav' && c === 'מטרה' ? row.cells[j] : '');
    if (row && op.tried && same(row.cells, cleared)) return; // כבר נמחק בניסיון קודם
    if (!row || row.cells.map(String).join('|') !== op.sig) throw Object.assign(new Error('changed'), { status: 'השורה השתנתה באקסל, רענן ונסה שוב' });
    op.tried = 1; store.set('queue', queue);
    const r = await patchRow(name, op.i, cleared); if (op.t === 'sav') savDesc(mn, op.i, ''); return r;
  }
  if (op.k === 'upd') {
    if (op.nm !== op.m) {
      if (!op.delDone) { await run(op.del || (op.del = { k: 'del', t: op.t, m: op.m, i: op.i, sig: op.sig })); op.delDone = 1; store.set('queue', queue); }
      return run(op.add || (op.add = { k: op.t, m: op.nm, vals: op.vals }));
    }
    const name = TBL[op.t] + mn;
    const t = parseTable(await tblRange(name));
    const row = t.rows[op.i], nc = cellsFor(t, op.t, op.m, op.vals);
    if (row && op.tried && same(row.cells, nc)) return; // כבר עודכן בניסיון קודם
    if (!row || row.cells.map(String).join('|') !== op.sig) throw Object.assign(new Error('changed'), { status: 'השורה השתנתה באקסל, רענן ונסה שוב' });
    op.tried = 1; store.set('queue', queue);
    const r = await patchRow(name, op.i, nc); stamp(mn, op.t, op.i); if (op.t === 'sav') savDesc(mn, op.i, op.vals.desc); return r;
  }
  const name = TBL[op.k] + mn;
  const t = parseTable(await tblRange(name));
  const cells = cellsFor(t, op.k, op.m, op.vals);
  // ניסיון קודם כבר כתב את השורה (למשל האפליקציה נסגרה לפני שקיבלה תשובה): לא כותבים פעמיים
  if (op.at !== undefined && t.rows[op.at] && same(t.rows[op.at].cells, cells)) { stamp(mn, op.k, op.at); return; }
  let free;
  if (op.k === 'sav') {
    const jg = col(t, 'מטרה'), ja = col(t, 'סכום');
    free = t.rows.find(r => empty(r.cells[ja]) && String(r.cells[jg]) === op.vals.cat) || t.rows.find(r => r.cells.every(empty));
  } else free = t.rows.find(r => r.cells.every(empty));
  if (free) { op.at = free.i; store.set('queue', queue); const r = await patchRow(name, free.i, cells); stamp(mn, op.k, free.i); if (op.k === 'sav') savDesc(mn, free.i, op.vals.desc); return r; }
  throw Object.assign(new Error('full'), { status: 'הטבלה של ' + mn + ' מלאה. הוסף שורה בטבלה באקסל' });
}
// תיאור של הפקדה/משיכה נשמר רק בטלפון (אין לו עמודה באקסל)
function savDescs() { try { return JSON.parse(localStorage.getItem('budget.savDesc') || '{}'); } catch (e) { return {}; } }
function savDesc(mn, i, d) { const s = savDescs(), k = mn + ':' + i; if (d) s[k] = d; else delete s[k]; localStorage.setItem('budget.savDesc', JSON.stringify(s)); }
// סדר ההוספה נשמר בטלפון, כדי שהרישום האחרון יופיע ראשון
function stamps() { try { return JSON.parse(localStorage.getItem('budget.stamps') || '{}'); } catch (e) { return {}; } }
function stamp(mn, t, i) { const s = stamps(); s[mn + ':' + t + ':' + i] = Date.now(); const k = Object.keys(s).sort((a, b) => s[b] - s[a]).slice(0, 300); localStorage.setItem('budget.stamps', JSON.stringify(Object.fromEntries(k.map(x => [x, s[x]])))); }
const same = (a, b) => a.length === b.length && a.every((x, j) => String(x ?? '') === String(b[j] ?? ''));
// שמירה מיידית: הרישום נכנס לתור בטלפון ומוצג מיד, והכתיבה לאקסל קורית ברקע
function submit(op, okMsg) {
  op.id = Date.now() + '' + Math.random().toString(36).slice(2, 6);
  queue.push(op); store.set('queue', queue);
  toast(navigator.onLine ? okMsg : 'אין קליטה. נשמר בטלפון ויישלח כשתחזור קליטה');
  render(); loadAll();
}
const opName = o => (o.vals && (o.vals.desc || o.vals.cat)) || (o.old && o.old.desc) || (o.k === 'bank' ? 'יתרת עו״ש' : 'רישום');
async function flush() {
  while (queue.length) {
    const op = queue[0];
    try { await run(op); queue.shift(); st.applied.push(op); store.set('queue', queue); }
    catch (e) {
      // בלי קליטה, עומס זמני או צורך בהתחברות: נשאר בתור וננסה שוב
      if (e instanceof TypeError || e.message === 'login' || e.message === 'redirect' || e.status === 429 || e.status >= 500) throw e;
      queue.shift(); op.err = typeof e.status === 'string' ? e.status : 'שגיאה ' + (e.status || e.message);
      failed.push(op); store.set('queue', queue); store.set('failed', failed);
      toast('לא נשמר: ' + opName(op) + '. ' + op.err, true);
    }
  }
}
function retryFailed(id) { const k = failed.findIndex(o => o.id === id); if (k < 0) return; const [o] = failed.splice(k, 1); delete o.err; queue.push(o); store.set('failed', failed); store.set('queue', queue); render(); loadAll(); }
function dropFailed(id) { failed = failed.filter(o => o.id !== id); store.set('failed', failed); render(); }
// השפעת רישומים שעוד לא נטענו מהאקסל על התקציב של חודש
function pendAdj(mi) {
  const a = {}, add = (c, x) => { a[c] = (a[c] || 0) + x; };
  for (const o of [...st.applied, ...queue]) {
    if (o.k === 'exp' && o.m === mi) add(o.vals.cat, o.vals.amt);
    if ((o.k === 'del' || o.k === 'upd') && o.t === 'exp' && o.m === mi && o.old) add(o.old.cat, -o.old.amt);
    if (o.k === 'upd' && o.t === 'exp' && o.nm === mi) add(o.vals.cat, o.vals.amt);
  }
  return a;
}
function budOf(mi) { const d = st.data[mi], a = pendAdj(mi); return d.bud.map(b => a[b.name] ? { ...b, spent: b.spent + a[b.name] } : b); }

// ---------- derived numbers ----------
function rowsOf(t, kind, mi) {
  const ja = col(t, 'סכום'), jd = col(t, 'תאריך'), jc = col(t, kind === 'sav' ? 'מטרה' : 'קטגוריה'), jt = col(t, 'תיאור');
  return t.rows.filter(r => !empty(r.cells[ja]) && num(r.cells[ja]) !== 0).map(r => {
    const desc = jt >= 0 ? String(r.cells[jt] ?? '') : '', date = jd >= 0 ? num(r.cells[jd]) : 0;
    const pay = mi !== undefined && isCredit(mi, date) ? CREDIT : CASH;
    return { i: r.i, sig: r.cells.map(String).join('|'), amt: num(r.cells[ja]), date, cat: jc >= 0 ? String(r.cells[jc] ?? '') : '', desc, pay };
  });
}
function monthStats(mi) {
  const d = st.data[mi]; if (!d) return null;
  const bud = budOf(mi), budget = bud.reduce((s, b) => s + b.budget, 0), spent = bud.reduce((s, b) => s + b.spent, 0);
  const inc = rowsOf(d.inc, 'inc'), sav = rowsOf(d.sav, 'sav'), exp = rowsOf(d.exp, 'exp', mi);
  return { budget, spent, inc, sav, exp, incSum: inc.reduce((s, r) => s + r.amt, 0), savSum: sav.reduce((s, r) => s + r.amt, 0) };
}
function liquid() {
  if (!st.bank) return null;
  if (st.xl) { const x = st.xl; return { bank: st.bank.v, at: st.bank.at, inA: x.inA, outA: x.sav + x.cash, card: x.card, fixed: x.fixed, av: x.av }; }
  const U = st.bank.at, T = todaySerial(), lines = [];
  // כל הוצאה שהתאריך שלה אחרי עדכון היתרה עוד לא ירדה מהעו״ש (אשראי נרשם בתאריך החיוב)
  let inA = 0, outA = 0, card = 0, fixed = 0;
  for (const mi of [st.cur - 1, st.cur]) {
    const d = st.data[mi]; if (!d) continue;
    for (const r of rowsOf(d.inc, 'inc')) if (r.date > U && r.date <= T) inA += r.amt;
    for (const r of rowsOf(d.sav, 'sav')) if (r.date > U && r.date <= T) outA += r.amt;
    for (const r of rowsOf(d.exp, 'exp', mi)) if (r.date > U) { if (r.pay === CREDIT) card += r.amt; else outA += r.amt; }
    // קבועות באשראי של חודש נספרות רק מה-10 בו; קבועות מהעו״ש מתחילת החודש (כמו בגיליון הגדרות)
    for (const r of rowsOf(d.fix, 'fix')) if (r.date > U) { if (r.date !== creditDate(mi)) fixed += r.amt; else if (T >= toSerial(CFG.year, mi + 1, 10)) card += r.amt; } // קבועה ב-10 לחודש הבא = באשראי
  }
  // אשראי מהשנה הקודמת שיורד ב-10.1 (כללי P11), רק אם היתרה עודכנה לפני החיוב
  if (U < toSerial(CFG.year, 1, 10)) card += st.prevCard || 0;
  return { bank: st.bank.v, at: st.bank.at, inA, outA, card, fixed, av: st.bank.v + inA - outA - card - fixed };
}

// ---------- UI ----------
let tt;
function toast(m, err) { window.fx && fx.toast && fx.toast(m, err); const t = $('toast'); t.textContent = m; t.classList.toggle('err', !!err); t.classList.add('show'); clearTimeout(tt); tt = setTimeout(() => t.classList.remove('show'), err ? 5000 : 2800); }
function setSync() {
  const s = $('sync');
  s.className = 'sync' + (queue.length || failed.length ? ' wait' : '');
  s.textContent = st.loading ? (queue.length ? 'שומר…' : 'מסנכרן…') : queue.length ? `ממתין לשליחה: ${queue.length}` : failed.length ? `לא נשמרו: ${failed.length}` : st.err === 'offline' ? 'אין חיבור' : st.err ? 'שגיאה ↻' : 'מסונכרן ↻';
}
function head() {
  $('mName').textContent = MONTHS[st.m] + ' ' + CFG.year;
  $('prevM').disabled = st.m === 0; $('nextM').disabled = st.m === 11;
  $('leftCard').style.display = st.tab === 'save' ? 'none' : '';
  const s = monthStats(st.m); if (!s) return;
  const left = s.budget - s.spent;
  $('leftN').textContent = nis(left);
  $('leftOf').textContent = `הוצאת ${nis(s.spent)} מתוך ${nis(s.budget)}`;
  $('leftBar').style.width = Math.max(0, Math.min(100, s.budget ? left / s.budget * 100 : 0)) + '%';
  $('leftCard').classList.toggle('over', left < 0);
}
function orderedCats() {
  const ord = CFG.categoryOrder || [], hid = CFG.hiddenCategories || [];
  const rank = c => { const i = ord.indexOf(c); return i < 0 ? 999 : i; };
  return st.cats.filter(c => !hid.includes(c)).sort((a, b) => rank(a) - rank(b));
}
function catsFor() { return st.type === 'הוצאה' ? orderedCats() : st.type === 'חיסכון' ? (st.goalNames || []) : []; }

const RECENT = 'budget.recentCats';
function recentCats(c) { let r = []; try { r = JSON.parse(localStorage.getItem(RECENT) || '[]'); } catch (e) {} return r.filter(x => c.includes(x)).slice(0, 3); }
function pushRecent(x) { if (!x) return; let r = []; try { r = JSON.parse(localStorage.getItem(RECENT) || '[]'); } catch (e) {} localStorage.setItem(RECENT, JSON.stringify([x, ...r.filter(v => v !== x)].slice(0, 6))); }
function catPicker(c) {
  return `<label class="l">קטגוריה</label>
  <button class="pick" id="pickCat" data-pick="1"><span id="pickTxt">${esc(st.cat)}</span><svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round"><path d="M6 9l6 6 6-6"/></svg></button>`;
}
function setCat(x) {
  st.cat = x;
  document.querySelectorAll('#screen [data-cat]').forEach(b => b.classList.toggle('on', b.dataset.cat === x));
  if ($('pickTxt')) $('pickTxt').textContent = x;
}
function openSheet() {
  const c = catsFor();
  let sh = $('sheet');
  if (!sh) { sh = document.createElement('div'); sh.id = 'sheet'; sh.className = 'sheet'; $('app').appendChild(sh); sh.onclick = e => { const b = e.target.closest('[data-sc]'); if (b) setCat(b.dataset.sc); if (b || e.target === sh) closeSheet(); }; }
  sh.innerHTML = `<div class="sbox" role="dialog" aria-label="בחירת קטגוריה"><div class="grab"></div><div class="stitle">בחר קטגוריה</div><div class="slist">${c.map(x => `<button data-sc="${esc(x)}" class="${x === st.cat ? 'on' : ''}"><span>${esc(x)}</span>${x === st.cat ? '<b>✓</b>' : ''}</button>`).join('')}</div></div>`;
  sh.hidden = false; requestAnimationFrame(() => sh.classList.add('show'));
}
function closeSheet() { const sh = $('sheet'); if (!sh) return; sh.classList.remove('show'); setTimeout(() => { sh.hidden = true; }, 220); }
function vAdd() {
  const c = catsFor(); if (c.length && !c.includes(st.cat)) st.cat = (st.type === 'הוצאה' && recentCats(c)[0]) || c[0];
  const [y, m, d] = todayParts();
  const E = st.edit;
  const def = E ? (E.date && !(E.t === 'exp' && E.pay === CREDIT) ? isoOf(...serialParts(E.date)) : isoOf(CFG.year, E.m + 1, E.date === creditDate(E.m) ? 15 : 1)) : y === CFG.year ? isoOf(y, m, d) : isoOf(CFG.year, st.m + 1, 1);
  $('screen').innerHTML = `${E ? `<div class="editbar"><b>עריכת רישום</b><button id="cancelEdit">ביטול</button></div>` : `<div class="seg">${['הוצאה', 'הכנסה', 'חיסכון'].map(t => `<button data-type="${t}" class="${t === st.type ? 'on' : ''}">${t}</button>`).join('')}</div>`}
  ${st.type === 'חיסכון' ? `<div class="chips dir">${[['dep', 'הפקדה'], ['wd', 'משיכה']].map(([k, t]) => `<button data-dir="${k}" class="${k === (st.dir || 'dep') ? 'on' : ''}">${t}</button>`).join('')}</div>` : ''}
  <label class="l" for="amt">סכום</label><div class="amt"><input id="amt" inputmode="decimal" placeholder="0" autocomplete="off"><span>₪</span></div>
  ${c.length && st.type === 'הוצאה' ? catPicker(c) : c.length ? `<label class="l">מטרה</label><div class="chips">${c.map(x => `<button data-cat="${esc(x)}" class="${x === st.cat ? 'on' : ''}">${esc(x)}</button>`).join('')}</div>` : ''}
  ${st.type === 'הוצאה' ? `<label class="l">אמצעי תשלום</label><div class="chips">${[[CASH, 'עו״ש / ביט / מזומן'], [CREDIT, 'אשראי']].map(([k, t]) => `<button data-pay="${k}" class="${k === st.pay ? 'on' : ''}">${t}</button>`).join('')}</div>` : ''}
  <div class="row2"><div><label class="l" for="desc">תיאור</label><input class="f" id="desc" placeholder="${st.type === 'הכנסה' ? 'למשל: משכורת' : st.type === 'חיסכון' ? (st.dir === 'wd' ? 'למשל: ריהוט לבית' : 'לא חובה') : 'למשל: קפה עם נועה'}" autocomplete="off"></div>
  <div><label class="l" for="day">תאריך</label><input class="f" id="day" type="date" value="${def}" min="${CFG.year}-01-01" max="${CFG.year}-12-31"></div></div>
  <button class="go" id="go" disabled></button>`;
  const amt = $('amt'), go = $('go'), day = $('day');
  if (E) { amt.value = Math.abs(E.amt); if ($('desc')) $('desc').value = E.desc || ''; $('cancelEdit').onclick = () => { st.edit = null; st.tab = 'month'; render(); }; }
  const label = () => { const mm = +day.value.slice(5, 7), M = MONTHS[mm - 1] || MONTHS[st.m]; go.textContent = E ? 'שמור שינויים' : st.type === 'חיסכון' && st.dir === 'wd' ? 'רשום משיכה ב' + M : 'הוסף ל' + M; };
  vAdd.label = label;
  const ok = () => { go.disabled = !(num(amt.value) > 0) || !day.value || (st.type === 'הכנסה' && !$('desc').value.trim()); };
  label(); amt.oninput = ok; day.onchange = () => { label(); ok(); }; if ($('desc')) $('desc').oninput = ok;
  go.onclick = async () => {
    const a = num(amt.value); if (!(a > 0)) return;
    const [yy, mm, dd] = day.value.split('-').map(Number);
    const desc = $('desc') ? $('desc').value.trim() : '';
    const k = st.type === 'הוצאה' ? 'exp' : st.type === 'הכנסה' ? 'inc' : 'sav';
    const wd = k === 'sav' && st.dir === 'wd';
    const vals = { cat: st.cat, desc: desc || (k === 'exp' ? st.cat : ''), date: toSerial(yy, mm, dd), amt: wd ? -a : a, pay: st.pay };
    const op = E ? { k: 'upd', t: E.t, m: E.m, i: E.i, sig: E.sig, nm: mm - 1, vals, old: { amt: E.amt, cat: E.cat, desc: E.desc } } : { k, m: mm - 1, vals };
    go.disabled = true; go.textContent = 'שומר…';
    if (E) { st.edit = null; st.tab = 'month'; }
    await submit(op, E ? 'הרישום עודכן ✓' : wd ? `נרשמה משיכה של ${nis(a)} מ${st.cat} ✓` : `נוסף ${nis(a)} ל${MONTHS[mm - 1]} ✓`);
    st.dir = 'dep';
    if (k === 'exp') pushRecent(vals.cat);
    st.pay = CASH;
    if (st.tab === 'add') { render(); }
  };
}
function vMonth() {
  const s = monthStats(st.m), d = st.data[st.m];
  if (!s) { $('screen').innerHTML = '<p class="small">טוען…</p>'; return; }
  const rows = budOf(st.m).filter(b => b.budget > 0 || b.spent > 0).map(({ name, budget: b, spent: x }) => {
    const cls = x > b ? 'red' : b && x >= b * .8 ? 'warn' : '', p = b ? Math.min(100, x / b * 100) : 100;
    return `<div class="cat"><div class="h"><span>${esc(name)}</span><span class="n ${cls}">${nis(x)} / ${nis(b)}</span></div><div class="cbar"><i class="${cls === 'red' ? 'over' : cls}" style="width:${p}%"></i></div></div>`;
  }).join('');
  const fix = rowsOf(d.fix, 'fix').map(r => ({ ...r, t: 'fix' })), SS = stamps(), SD = savDescs();
  const all = [...[...s.exp.map(r => ({ ...r, t: 'exp' })), ...s.inc.map(r => ({ ...r, t: 'inc', cat: 'הכנסה' })), ...s.sav.map(r => { const dd = r.desc || SD[MONTHS[st.m] + ':' + r.i] || ''; return { ...r, t: 'sav', desc: (r.amt < 0 ? 'משיכה' : 'הפקדה') + (dd ? ' · ' + dd : ''), raw: dd }; })]
    .map(r => ({ ...r, ts: SS[MONTHS[st.m] + ':' + r.t + ':' + r.i] || 0 })).sort((a, b) => b.ts - a.ts || (a.t === b.t ? b.i - a.i : b.date - a.date)).slice(0, 40), ...fix.sort((a, b) => a.date - b.date)];
  const ov = [...st.applied.map(o => ({ ...o, done: 1 })), ...queue];
  const hide = new Set(ov.filter(o => (o.k === 'del' || o.k === 'upd') && o.m === st.m).map(o => o.t + ':' + o.i));
  const pend = ov.filter(o => o.vals && ((TBL[o.k] && o.m === st.m) || (o.k === 'upd' && o.nm === st.m))).reverse().map(o => { const t = o.k === 'upd' ? o.t : o.k, out = t === 'exp' || o.vals.amt < 0;
    return `<div class="ent"><div><div>${esc(o.vals.desc || o.vals.cat)}</div><div class="${o.done ? 'd' : 'pend'}">${o.done ? 'נשמר באקסל · ' + esc(t === 'inc' ? 'הכנסה' : o.vals.cat) : 'ממתין לשליחה'}</div></div><span class="v ${out ? '' : 'in'}">${out ? '−' : '+'}${nis(Math.abs(o.vals.amt))}</span></div>`; }).join('');
  const fail = failed.map(o => `<div class="ent failed"><div><div>${esc(opName(o))}${o.vals ? ' · ' + nis(Math.abs(o.vals.amt)) : ''}</div><div class="pend">לא נשמר: ${esc(o.err || '')}</div></div><div style="display:flex;gap:4px"><button class="mini" data-retry="${o.id}">שוב</button><button class="mini" data-drop="${o.id}">ביטול</button></div></div>`).join('');
  const ents = all.filter(r => r.t === 'fix' || !hide.has(r.t + ':' + r.i)).map((r, k, all) => `${r.t === 'fix' && (k === 0 || all[k - 1].t !== 'fix') ? '<h3>הוצאות קבועות</h3>' : ''}<div class="ent${r.t === 'fix' ? ' fixed' : ''}"${r.t === 'fix' ? '' : ` data-edit="${r.t}:${r.i}" role="button" tabindex="0"`}><div><div>${esc(r.desc || r.cat)}</div><div class="d">${r.t === 'fix' ? 'קבועה · ' + fmtDay(r.date) : r.t === 'exp' && r.pay === CREDIT ? 'אשראי' : fmtDay(r.date)} · ${esc(r.cat)}</div></div>
    <div style="display:flex;align-items:center;gap:2px"><span class="v ${r.t === 'exp' || r.t === 'fix' || r.amt < 0 ? '' : 'in'}">${r.t === 'exp' || r.t === 'fix' ? '−' : r.amt < 0 ? '−' : '+'}${nis(Math.abs(r.amt))}</span>${r.t === 'fix' ? '<span class="x"></span>' : `<button class="x" data-del="${r.t}:${r.i}" aria-label="מחיקה">×</button>`}</div></div>`).join('');
  $('screen').innerHTML = `${d.todo ? `<div class="todo"><b>מה עושים החודש</b><p>${esc(d.todo)}</p></div>` : ''}<h3>תקציב חודשי</h3>${rows}${fail ? `<h3>לא נשמרו</h3>${fail}` : ''}<h3>רישומים אחרונים</h3>${pend}${ents || '<p class="small">אין רישומים בחודש הזה עדיין</p>'}<p class="small">לחיצה על רישום פותחת אותו לעריכה. הוצאות קבועות נערכות באקסל.</p>`;
  st.lastList = all;
}
// פירוט החיובים שעוד לא ירדו, לפי מה שנטען מהאקסל
function pendingItems() {
  if (!st.bank) return { card: [], fixed: [] };
  const U = st.bank.at, T = todaySerial(), card = [], fixed = [];
  for (const mi of [st.cur - 1, st.cur]) {
    const d = st.data[mi]; if (!d) continue;
    for (const r of rowsOf(d.exp, 'exp', mi)) if (r.date > U && r.pay === CREDIT) card.push({ n: r.desc || r.cat, d: r.date, a: r.amt });
    for (const r of rowsOf(d.fix, 'fix')) if (r.date > U && (r.date !== creditDate(mi) || T >= toSerial(CFG.year, mi + 1, 10))) (r.date === creditDate(mi) ? card : fixed).push({ n: r.desc || r.cat, d: r.date, a: r.amt });
  }
  if (U < toSerial(CFG.year, 1, 10) && st.prevCard) card.unshift({ n: 'אשראי מ-' + (CFG.year - 1), d: toSerial(CFG.year, 1, 10), a: st.prevCard });
  const by = (a, b) => a.d - b.d; return { card: card.sort(by), fixed: fixed.sort(by) };
}
function vBal() {
  const s = monthStats(st.m), L = liquid(), P = pendingItems();
  const xpRow = (k, t, v, items) => `<tr class="xp"><td><button class="xpb" data-xp="${k}" aria-expanded="${st.xp === k}">${t} <span class="xc">${st.xp === k ? '▲' : '▼'}</span></button></td><td>−${nis(v)}</td></tr>` + (st.xp === k ? (items.length ? items : [{ n: 'אין פירוט לחודש הזה', d: 0, a: 0 }]).map(i => `<tr class="sub"><td>${esc(i.n)}${i.d ? ' · ' + fmtDay(i.d) : ''}</td><td>${i.a ? '−' + nis(i.a) : ''}</td></tr>`).join('') : '');
  const upd = `<label class="l" for="bankIn">עדכון יתרה מאפליקציית הבנק</label><div class="upd"><input class="f" id="bankIn" inputmode="decimal" placeholder="${L ? Math.round(L.bank) : 'יתרה בעו״ש'}" autocomplete="off"><button data-upd="1">עדכן</button></div>
  <p class="small">מספיק לעדכן פעם בשבוע. בין העדכונים היתרה מתעדכנת לפי מה שאתה רושם.</p>`;
  let top;
  if (!L) top = `<div class="avail" style="cursor:default"><div class="small">כסף נזיל</div><div class="small" style="margin-top:6px">עוד לא הוזנה יתרת עו״ש. הזן אותה כאן מתחת.</div></div>${upd}`;
  else top = `<button class="avail" data-open="1" aria-expanded="${st.open}"><span class="chev">${st.open ? 'הסתר ▲' : 'פירוט ▼'}</span><div class="small">כסף נזיל</div><div class="big">${nis(L.av)}</div><div class="small">עו״ש פחות חיובים שעוד לא ירדו</div></button>
  ${st.open ? `<table class="calc"><tr><td>יתרה בעו״ש (עודכנה ב-${fmtDay(L.at)})</td><td>${nis(L.bank)}</td></tr>
  ${L.inA ? `<tr><td>הכנסות שנכנסו מאז</td><td>+${nis(L.inA)}</td></tr>` : ''}${L.outA ? `<tr><td>הוצאות מהעו״ש והפקדות מאז</td><td>−${nis(L.outA)}</td></tr>` : ''}
  ${L.card ? xpRow('card', 'אשראי שעוד לא חויב', L.card, P.card) : ''}${L.fixed ? xpRow('fixed', 'הוצאות קבועות שעוד לא ירדו', L.fixed, P.fixed) : ''}
  <tr class="tot"><td>נזיל</td><td>${nis(L.av)}</td></tr></table>${upd}` : ''}`;
  const k = s ? `<h3>מאזן ${MONTHS[st.m]}</h3><div class="kpis"><div class="kpi"><b>${nis(s.incSum)}</b><span>הכנסות</span></div><div class="kpi"><b>${nis(s.spent)}</b><span>הוצאות</span></div><div class="kpi"><b>${nis(s.savSum)}</b><span>הופקד לחיסכון</span></div><div class="kpi"><b>${nis(s.incSum - s.spent - s.savSum)}</b><span>נטו</span></div></div>` : '';
  $('screen').innerHTML = top + k;
}
function vSave() {
  $('screen').innerHTML = '<h3>חסכונות</h3>' + (st.goals.map(({ name, now, target }) => {
    const p = target ? Math.min(100, now / target * 100) : 0;
    return `<div class="goal"><div class="h"><span>${esc(name)}</span><span>${target ? Math.round(p) + '%' : ''}</span></div><div class="n">${nis(now)}${target ? ' מתוך ' + nis(target) : ''}</div><div class="cbar"><i style="width:${p}%"></i></div></div>`;
  }).join('') || '<p class="small">אין מטרות בטבלת החסכונות</p>') +
  `<div class="foot"><button id="termT">${document.body.classList.contains('term') ? 'מצב רגיל' : 'מצב טרמינל >_'}</button><button id="logout">התנתקות</button><button id="reload">טעינה מחדש</button></div>`;
  $('logout').onclick = () => msalApp.logoutRedirect({ postLogoutRedirectUri: location.origin + location.pathname });
  $('reload').onclick = () => location.reload();
  $('termT').onclick = () => { window.fx && fx.toggle(); render(); };
}
function render() {
  if ($("sheet") && !$("sheet").hidden) closeSheet();
  head(); setSync();
  ({ add: vAdd, month: vMonth, bal: vBal, save: vSave })[st.tab]();
  document.querySelectorAll('#tabs button').forEach(b => b.classList.toggle('on', b.dataset.t === st.tab));
  window.fx && fx.render && fx.render(st.tab);
}

// ---------- events ----------
let pendingDel = null;
$('tabs').onclick = e => { const b = e.target.closest('button'); if (b) { st.tab = b.dataset.t; st.edit = null; render(); $('screen').scrollTop = 0; } };
$('prevM').onclick = () => { if (st.m > 0) { st.m--; render(); loadAll(); } };
$('nextM').onclick = () => { if (st.m < 11) { st.m++; render(); loadAll(); } };
$('sync').onclick = () => loadAll();
$('screen').onclick = e => {
  const b = e.target.closest('button');
  if (!b) {
    const en = e.target.closest('[data-edit]'); if (!en) return;
    const [t, i] = en.dataset.edit.split(':'); const r = (st.lastList || []).find(x => x.t === t && x.i === +i); if (!r) return;
    st.edit = { ...r, m: st.m }; st.type = { exp: 'הוצאה', inc: 'הכנסה', sav: 'חיסכון' }[t]; st.cat = r.cat; st.pay = r.pay; st.dir = r.amt < 0 ? 'wd' : 'dep'; if (t === 'sav') st.edit.desc = r.raw || ''; st.tab = 'add'; render(); $('screen').scrollTop = 0; return;
  }
  if (b.dataset.type) { st.type = b.dataset.type; st.cat = ''; st.dir = 'dep'; render(); }
  else if (b.dataset.dir) { st.dir = b.dataset.dir; b.parentNode.querySelectorAll('button').forEach(x => x.classList.toggle('on', x === b)); vAdd.label && vAdd.label(); if ($('desc')) $('desc').placeholder = st.dir === 'wd' ? 'למשל: ריהוט לבית' : 'לא חובה'; }
  else if (b.dataset.retry) retryFailed(b.dataset.retry);
  else if (b.dataset.drop) dropFailed(b.dataset.drop);
  else if (b.dataset.xp) { st.xp = st.xp === b.dataset.xp ? null : b.dataset.xp; render(); }
  else if (b.dataset.pick) { openSheet(); }
  else if (b.dataset.cat) { setCat(b.dataset.cat); }
  else if (b.dataset.pay) { st.pay = b.dataset.pay; b.parentNode.querySelectorAll('button').forEach(x => x.classList.toggle('on', x === b)); }
  else if (b.dataset.open) { st.open = !st.open; render(); }
  else if (b.dataset.upd) {
    const v = num($('bankIn').value); if (!$('bankIn').value.trim()) return;
    st.bank = { v, at: todaySerial() }; st.xl = null; st.open = true;
    submit({ k: 'bank', v, at: todaySerial() }, 'יתרת העו״ש עודכנה ✓');
  } else if (b.dataset.del) {
    const [t, i] = b.dataset.del.split(':'); const r = (st.lastList || []).find(x => x.t === t && x.i === +i); if (!r) return;
    pendingDel = { k: 'del', t, m: st.m, i: r.i, sig: r.sig, old: { amt: r.amt, cat: r.cat, desc: r.desc || r.cat } };
    $('dlgT').textContent = `למחוק את "${r.desc || r.cat}" (${nis(r.amt)}) מהקובץ?`; $('dlg').hidden = false;
  }
};
$('dlgNo').onclick = () => { $('dlg').hidden = true; pendingDel = null; };
$('dlgYes').onclick = () => { $('dlg').hidden = true; if (pendingDel) submit(pendingDel, 'נמחק מהקובץ'); pendingDel = null; };
$('loginBtn').onclick = () => msalApp.loginRedirect({ scopes: SCOPES }).catch(e => showLogin(e.message));
window.addEventListener('online', () => loadAll());
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible' && st.fileId) loadAll(); });

// ---------- no zoom (pinch / double tap) ----------
for (const ev of ['gesturestart', 'gesturechange', 'gestureend']) document.addEventListener(ev, e => e.preventDefault(), { passive: false });
// לחיצה כפולה: מטופל ב-CSS (touch-action: manipulation), כך שלחיצות מהירות על החצים עדיין עובדות

// ---------- start ----------
if ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').catch(() => {});
(async () => {
  render();
  if (!CFG.clientId || CFG.clientId.startsWith('PASTE')) { showLogin('חסר מזהה אפליקציה בקובץ config.js'); return; }
  try {
    window.SPL && SPL.set(25); await msalApp.initialize();
    const res = await msalApp.handleRedirectPromise();
    if (res && res.account) msalApp.setActiveAccount(res.account);
  } catch (e) { showLogin('הכניסה נכשלה: ' + e.message); return; }
  if (!msalApp.getAllAccounts().length) { showLogin(); return; }
  $('login').hidden = true; window.SPL && SPL.set(40);
  loadAll();
})();
}
