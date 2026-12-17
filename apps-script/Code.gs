/**
 * SplitBook – Google Apps Script backend
 * Paste this into Extensions > Apps Script of your Google Sheet.
 *
 * After pasting: check the password for each person below, pick "setup" at the top
 * and press Run once (it adds the new tabs), then
 * Deploy > Manage deployments > Edit > Version: New version > Deploy.
 *
 * ===== EDIT THESE =====
 */
const PEOPLE = ['kahaf', 'fehmida'];          // exactly two names, e.g. ['kahaf', 'fehmida']
// Each person has their OWN password. The password tells the app who is using the phone,
// so each phone only receives that person's private data. Use two different passwords.
const PINS = {
  kahaf: 'PUT-KAHAF-PASSWORD-HERE',
  fehmida: 'PUT-FEHMIDA-PASSWORD-HERE',
};
const CURRENCY = 'KRW';                 // KRW, USD, EUR, .. .
const CATEGORIES = ['Groceries', 'Food & Dining', 'Rent', 'Utilities', 'Household', 'House Items', 'Transport', 'Personal', 'Other'];
/* ====================== */

const EXP = 'Expenses';
const SET = 'Settlements';
const OWED = 'Owed';
const PROF = 'Profiles';
const INC = 'Income';
const EXP_HEADERS = ['ID', 'Created', 'Date', 'Paid By', 'Category', 'Amount', 'Split', 'Note', 'Month'];
const SET_HEADERS = ['ID', 'Created', 'Date', 'From', 'To', 'Amount', 'Note'];
// Money owed with friends outside the split. Owner = whose list it is.
// Direction: "in" = someone pays the owner, "out" = the owner pays someone. Status: "open" or "paid".
const OWED_HEADERS = ['ID', 'Created', 'Due', 'Owner', 'Direction', 'Person', 'Amount', 'Note', 'Status', 'Paid On'];
// Each person's own settings: payday (day of the month salary arrives) and a fixed budget per category
// for each pay period. Budget = total of the category budgets.
// The Salary column is no longer used – each salary goes in Income, because it changes every month.
const PROF_HEADERS = ['Person', 'Salary', 'Budget', 'Updated', 'Payday', 'Category budgets'];
// Money in: each salary, side job, gift... as its own row, so it can differ every month.
const INC_HEADERS = ['ID', 'Created', 'Date', 'Owner', 'Source', 'Amount', 'Note', 'Month'];
// Privacy: "personal" (individual) expenses, Owed, Income and Profiles are only sent to their owner's phone.
// Split values: "split" = 50/50, "personal" = only the payer's, "full" = paid entirely for the other person

/** Run this ONCE from the editor (select "setup" and press Run) to create the tabs. Safe to run again. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  [[EXP, EXP_HEADERS], [SET, SET_HEADERS], [OWED, OWED_HEADERS], [PROF, PROF_HEADERS], [INC, INC_HEADERS]].forEach(([name, headers]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (name === PROF && sh.getLastRow() > 0 && sh.getLastColumn() < headers.length) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold'); // add the new columns
    }
    if (sh.getLastRow() === 0) {
      sh.appendRow(headers);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }
    if (name !== PROF) sh.getRange('C:C').setNumberFormat('@'); // keep dates as plain yyyy-mm-dd text
    if (name === EXP) sh.getRange('I:I').setNumberFormat('@');
    if (name === OWED) sh.getRange('J:J').setNumberFormat('@');
    if (name === INC) sh.getRange('H:H').setNumberFormat('@');
  });

  // A live balance you can see directly in Google Sheets
  const sum = ss.getSheetByName('Summary') || ss.insertSheet('Summary');
  sum.clear();
  const [A, B] = PEOPLE;
  const paid = (p, split) => `SUMIFS(Expenses!F:F,Expenses!D:D,"${p}",Expenses!G:G,"${split}")`;
  const sent = (p) => `SUMIFS(Settlements!F:F,Settlements!D:D,"${p}")`;
  const net = `=${paid(A, 'split')}/2+${paid(A, 'full')}-${paid(B, 'split')}/2-${paid(B, 'full')}+${sent(A)}-${sent(B)}`;
  sum.getRange('A1:B6').setValues([
    ['SplitBook summary', ''],
    [`${B} owes ${A} (negative = ${A} owes ${B})`, net],
    ['Last settlement date', `=IFERROR(INDEX(SORT(Settlements!C2:C,1,FALSE),1),"never")`],
    [`Total paid by ${A}`, `=SUMIFS(Expenses!F:F,Expenses!D:D,"${A}")`],
    [`Total paid by ${B}`, `=SUMIFS(Expenses!F:F,Expenses!D:D,"${B}")`],
    ['', ''],
  ]);
  sum.getRange('A1').setFontWeight('bold').setFontSize(14);
  sum.getRange('B2').setFontWeight('bold');

  // Monthly breakdowns – update automatically as rows are added
  sum.getRange('A8').setValue('Per month, per category').setFontWeight('bold');
  sum.getRange('A9').setFormula(
    `=IFERROR(QUERY(Expenses!C:I,"select I, sum(F) where F is not null group by I pivot E order by I desc label I 'Month'",1),"No data yet")`);
  sum.getRange('A22').setValue('Per month, who paid (and split type)').setFontWeight('bold');
  sum.getRange('A23').setFormula(
    `=IFERROR(QUERY(Expenses!C:I,"select I, D, G, sum(F) where F is not null group by I, D, G order by I desc label I 'Month', D 'Paid by', G 'Split', sum(F) 'Total'",1),"No data yet")`);
  sum.autoResizeColumn(1);

  buildDashboards_();   // chart tabs: Dashboard (shared) and one "My budget" tab per person
}

function doGet(e) { return handle((e && e.parameter) || {}); }

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (_) { p = (e && e.parameter) || {}; }
  return handle(p);
}

function handle(p) {
  try {
    const me = whoIs(p.pin);
    if (!me) throw new Error('Wrong PIN');
    switch (p.action) {
      case 'list': return json(listAll(me));
      case 'add': return withLock(me, () => addExpense(p, me));
      case 'delete': return withLock(me, () => deleteRow(p.sheet === 'settlement' ? SET : EXP, p.id, me));
      case 'settle': return withLock(me, () => addSettlement(p));
      case 'owedAdd': return withLock(me, () => addOwed(p, me));
      case 'owedPaid': return withLock(me, () => markOwedPaid(p.id, me));
      case 'owedDelete': return withLock(me, () => deleteRow(OWED, p.id, me));
      case 'profile': return withLock(me, () => saveProfile(p, me));
      case 'incomeAdd': return withLock(me, () => addIncome(p, me));
      case 'incomeDelete': return withLock(me, () => deleteRow(INC, p.id, me));
      default: return json({ ok: true, message: 'SplitBook is running' });
    }
  } catch (err) {
    return json({ ok: false, error: String(err.message || err) });
  }
}

/** Finds whose password this is. Returns their name, or '' if it matches nobody. */
function whoIs(pin) {
  pin = String(pin || '');
  if (!pin) return '';
  const vals = PEOPLE.map(n => String(PINS[n] || ''));
  if (vals[0] === vals[1]) throw new Error('Both passwords in Code.gs are the same – give each person their own');
  const i = vals.indexOf(pin);
  return i >= 0 && !/^PUT-/.test(pin) ? PEOPLE[i] : '';
}

function withLock(me, fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    fn(); SpreadsheetApp.flush();
    try { refreshDashboard(); } catch (_) {}   // keep charts current; never blocks a save
    return json(listAll(me));
  }
  finally { lock.releaseLock(); }
}

function addExpense(p, me) {
  const amount = Number(p.amount);
  if (!(amount > 0)) throw new Error('Amount must be more than 0');
  if (PEOPLE.indexOf(p.paidBy) < 0) throw new Error('Unknown payer: ' + p.paidBy);
  const split = ['split', 'personal', 'full'].indexOf(p.split) >= 0 ? p.split : 'split';
  if (split === 'personal' && p.paidBy !== me) throw new Error('Individual costs can only be added by that person on their own phone');
  const date = cleanDate(p.date);
  sheet(EXP).appendRow([
    Utilities.getUuid(), new Date(), date, p.paidBy,
    String(p.category || 'Other'), amount, split, String(p.note || ''), date.slice(0, 7),
  ]);
}

function addSettlement(p) {
  const amount = Number(p.amount);
  if (!(amount > 0)) throw new Error('Amount must be more than 0');
  if (PEOPLE.indexOf(p.from) < 0 || PEOPLE.indexOf(p.to) < 0 || p.from === p.to) throw new Error('Bad people');
  sheet(SET).appendRow([
    Utilities.getUuid(), new Date(), cleanDate(p.date), p.from, p.to, amount, String(p.note || ''),
  ]);
}

function addOwed(p, me) {
  const amount = Number(p.amount);
  const person = String(p.person || '').trim();
  if (!(amount > 0)) throw new Error('Amount must be more than 0');
  if (!person) throw new Error('Enter a name');
  if (p.dir !== 'in' && p.dir !== 'out') throw new Error('Pick who owes whom');
  const due = /^\d{4}-\d{2}-\d{2}$/.test(String(p.due || '')) ? String(p.due) : ''; // due date is optional
  sheet(OWED).appendRow([
    Utilities.getUuid(), new Date(), due, me, p.dir, person, amount, String(p.note || ''), 'open', '',
  ]);
}

function markOwedPaid(id, me) {
  const sh = sheet(OWED);
  const ids = sh.getRange(1, 1, sh.getLastRow(), 4).getValues();
  for (let i = ids.length - 1; i >= 1; i--) {
    if (ids[i][0] === id && ids[i][3] === me) { sh.getRange(i + 1, 9, 1, 2).setValues([['paid', cleanDate('')]]); return; }
  }
  throw new Error('Entry not found');
}

function deleteRow(name, id, me) {
  const sh = sheet(name);
  const rows = sh.getRange(1, 1, sh.getLastRow(), Math.min(sh.getLastColumn(), 7)).getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (rows[i][0] !== id) continue;
    if (!canSee(name, rows[i], me)) break; // someone else's private row
    sh.deleteRow(i + 1); return;
  }
  throw new Error('Entry not found');
}

/** Private rows: an individual expense belongs to its payer, an Owed row to its owner. */
function canSee(name, r, me) {
  if (name === EXP) return r[6] !== 'personal' || r[3] === me;
  if (name === OWED || name === INC) return r[3] === me;
  return true;
}

function addIncome(p, me) {
  const amount = Number(p.amount);
  if (!(amount > 0)) throw new Error('Amount must be more than 0');
  const date = cleanDate(p.date);
  sheet(INC).appendRow([
    Utilities.getUuid(), new Date(), date, me, String(p.source || 'Other').trim() || 'Other', amount, String(p.note || ''), date.slice(0, 7),
  ]);
}

function saveProfile(p, me) {
  const num = (v) => Math.max(0, Number(String(v || '').replace(/[^0-9.]/g, '')) || 0);
  const sh = sheet(PROF);
  const names = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues();
  const payday = Math.min(31, Math.max(1, Math.round(num(p.payday)) || 13));
  const budgets = {};
  CATEGORIES.forEach(c => { const v = num((p.budgets || {})[c]); if (v) budgets[c] = v; });
  const total = Object.keys(budgets).reduce((s, c) => s + budgets[c], 0);
  const row = [me, '', total || num(p.budget), new Date(), payday, JSON.stringify(budgets)];
  for (let i = 1; i < names.length; i++) {
    if (names[i][0] === me) { sh.getRange(i + 1, 1, 1, 6).setValues([row]); return; }
  }
  sh.appendRow(row);
}

function listAll(me) {
  const ss = SpreadsheetApp.getActive();
  const tz = ss.getSpreadsheetTimeZone();
  const rows = (name) => {
    const sh = sheet(name);
    if (sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  };
  const d = (v) => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v);
  const t = (v) => v instanceof Date ? v.getTime() : Number(new Date(v)) || 0;
  return {
    ok: true,
    me: me, people: PEOPLE, currency: CURRENCY, categories: CATEGORIES,
    expenses: rows(EXP).filter(r => canSee(EXP, r, me)).map(r => ({ id: r[0], created: t(r[1]), date: d(r[2]), paidBy: r[3], category: r[4], amount: Number(r[5]), split: r[6], note: r[7] })),
    settlements: rows(SET).map(r => ({ id: r[0], created: t(r[1]), date: d(r[2]), from: r[3], to: r[4], amount: Number(r[5]), note: r[6] })),
    // Until setup() has been run again there is no Owed tab; the app then shows a "one more step" note.
    owed: ss.getSheetByName(OWED) ? rows(OWED).filter(r => canSee(OWED, r, me)).map(r => ({ id: r[0], created: t(r[1]), due: d(r[2]), owner: r[3], dir: r[4], person: String(r[5]), amount: Number(r[6]), note: String(r[7]), status: r[8] || 'open', paidOn: d(r[9]) })) : undefined,
    income: ss.getSheetByName(INC) ? rows(INC).filter(r => canSee(INC, r, me)).map(r => ({ id: r[0], created: t(r[1]), date: d(r[2]), owner: r[3], source: String(r[4]), amount: Number(r[5]), note: String(r[6]) })) : undefined,
    profile: (() => {
      if (!ss.getSheetByName(PROF)) return undefined;
      const r = rows(PROF).find(x => x[0] === me);
      let budgets = {};
      try { budgets = r && r[5] ? JSON.parse(r[5]) : {}; } catch (_) {}
      return { salary: r ? Number(r[1]) || 0 : 0, budget: r ? Number(r[2]) || 0 : 0, payday: r ? Number(r[4]) || 13 : 13, budgets: budgets };
    })(),
  };
}

function sheet(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error(`Tab "${name}" missing – run setup() once in Apps Script`);
  return sh;
}

function cleanDate(v) {
  return /^\d{4}-\d{2}-\d{2}$/.test(String(v || '')) ? String(v)
    : Utilities.formatDate(new Date(), SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* =====================================================================
   DASHBOARDS – charts in the spreadsheet (Settings > Open spreadsheet)
   "Dashboard"            shared costs only (no individual costs, no salary)
   "My budget – <name>"   that person's income, spending and budgets
   Note: anyone who can open the spreadsheet can see every tab.
   Tables are rewritten after every change in the app; charts follow them.
   ===================================================================== */
const DASH = 'Dashboard';
const MONTHS_SHOWN = 12;
const myTab_ = (name) => 'My budget – ' + name;

function buildDashboards_() {
  const ss = SpreadsheetApp.getActive();
  [DASH].concat(PEOPLE.map(myTab_)).forEach(n => ss.getSheetByName(n) || ss.insertSheet(n));
  refreshDashboard();
  dashCharts_(ss.getSheetByName(DASH));
  PEOPLE.forEach(n => personCharts_(ss.getSheetByName(myTab_(n))));
}

/** Reads every row (all people) – only used to fill the chart tables. */
function readAll_() {
  const ss = SpreadsheetApp.getActive(), tz = ss.getSpreadsheetTimeZone();
  const d = (v) => v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v);
  const rows = (name) => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).getValues();
  };
  const profiles = {};
  rows(PROF).forEach(r => { let b = {}; try { b = r[5] ? JSON.parse(r[5]) : {}; } catch (_) {} profiles[r[0]] = { payday: Number(r[4]) || 13, budgets: b }; });
  return {
    today: Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd'),
    expenses: rows(EXP).map(r => ({ date: d(r[2]), paidBy: r[3], category: r[4], amount: Number(r[5]) || 0, split: r[6] })),
    income: rows(INC).map(r => ({ date: d(r[2]), owner: r[3], amount: Number(r[5]) || 0 })),
    profiles: profiles,
  };
}

function ymAdd_(ym, k) { const [y, m] = ym.split('-').map(Number); const t = new Date(y, m - 1 + k, 1); return t.getFullYear() + '-' + String(t.getMonth() + 1).padStart(2, '0'); }
function daysIn_(ym) { const [y, m] = ym.split('-').map(Number); return new Date(y, m, 0).getDate(); }
// What one person really spent from an expense (same rule as the app)
function realCost_(e, person) {
  if (e.split === 'split') return e.amount / 2;
  if (e.split === 'personal') return e.paidBy === person ? e.amount : 0;
  return e.paidBy === person ? 0 : e.amount; // "full": paid entirely for the other person
}

function refreshDashboard() {
  const ss = SpreadsheetApp.getActive();
  if (!ss.getSheetByName(DASH)) return;
  const all = readAll_(), cur = all.today.slice(0, 7);
  const months = []; for (let k = MONTHS_SHOWN - 1; k >= 0; k--) months.push(ymAdd_(cur, -k));
  const shared = all.expenses.filter(e => e.split !== 'personal');
  const sumIf = (arr, f) => arr.filter(f).reduce((s, e) => s + e.amount, 0);

  // ---- shared Dashboard ----
  const sh = ss.getSheetByName(DASH);
  sh.getRange(1, 1, 60, CATEGORIES.length + 2).clearContent();
  const t1 = [['Month', 'Shared total'].concat(CATEGORIES)].concat(months.map(m =>
    [m, sumIf(shared, e => e.date.slice(0, 7) === m)].concat(CATEGORIES.map(c => sumIf(shared, e => e.date.slice(0, 7) === m && e.category === c)))));
  sh.getRange(1, 1, t1.length, t1[0].length).setValues(t1);
  const t2 = [['Month'].concat(PEOPLE.map(p => p + ' paid'))].concat(months.map(m => [m].concat(PEOPLE.map(p => sumIf(shared, e => e.date.slice(0, 7) === m && e.paidBy === p)))));
  sh.getRange(16, 1, t2.length, t2[0].length).setValues(t2);
  const t3 = [['Category', 'This month']].concat(CATEGORIES.map(c => [c, sumIf(shared, e => e.date.slice(0, 7) === cur && e.category === c)]));
  sh.getRange(31, 1, t3.length, 2).setValues(t3);
  sh.getRange(1, 1, 1, t1[0].length).setFontWeight('bold');
  [16, 31].forEach(r => sh.getRange(r, 1, 1, 3).setFontWeight('bold'));

  // ---- one tab per person ----
  PEOPLE.forEach(person => {
    const ps = ss.getSheetByName(myTab_(person));
    if (!ps) return;
    const prof = all.profiles[person] || { payday: 13, budgets: {} };
    const start = (ym) => ym + '-' + String(Math.min(prof.payday, daysIn_(ym))).padStart(2, '0');
    const curP = all.today >= start(cur) ? cur : ymAdd_(cur, -1);
    const periods = []; for (let k = MONTHS_SHOWN - 1; k >= 0; k--) periods.push(ymAdd_(curP, -k));
    const range = (ym) => { const a = start(ym), next = start(ymAdd_(ym, 1)); return (d) => d >= a && d < next; };
    const totalBudget = Object.keys(prof.budgets).reduce((s, c) => s + Number(prof.budgets[c] || 0), 0);
    ps.getRange(1, 1, 60, 6).clearContent();
    const p1 = [['Pay period (from)', 'Income', 'Spent', 'Budget', 'Left over']].concat(periods.map(ym => {
      const inP = range(ym);
      const income = all.income.filter(i => i.owner === person && inP(i.date)).reduce((s, i) => s + i.amount, 0);
      const spent = Math.round(all.expenses.filter(e => inP(e.date)).reduce((s, e) => s + realCost_(e, person), 0));
      return [start(ym), income, spent, totalBudget, income - spent];
    }));
    ps.getRange(1, 1, p1.length, 5).setValues(p1);
    const inCur = range(curP);
    const spentBy = (c) => Math.round(all.expenses.filter(e => inCur(e.date) && e.category === c).reduce((s, e) => s + realCost_(e, person), 0));
    const p2 = [['Category (this pay period)', 'Budget', 'Spent', 'Left (minus = over)']].concat(CATEGORIES.map(c => {
      const b = Number(prof.budgets[c] || 0), sp = spentBy(c);
      return [c, b, sp, b ? b - sp : ''];
    }));
    ps.getRange(16, 1, p2.length, 4).setValues(p2);
    const p3 = [['Category', 'Spent this pay period']].concat(CATEGORIES.map(c => [c, spentBy(c)]));
    ps.getRange(31, 1, p3.length, 2).setValues(p3);
    [1, 16, 31].forEach(r => ps.getRange(r, 1, 1, 5).setFontWeight('bold'));
  });
}

function dashCharts_(sh) {
  if (sh.getCharts().length) return; // already built
  const col = CATEGORIES.length + 4, n = MONTHS_SHOWN + 1;
  const add = (b, row, title) => sh.insertChart(b.setPosition(row, col, 0, 0).setOption('title', title).setOption('width', 620).setOption('height', 340).build());
  add(sh.newChart().asColumnChart().addRange(sh.getRange(1, 1, n, 2)).setNumHeaders(1).setOption('legend', { position: 'none' }), 1, 'Shared spending per month');
  add(sh.newChart().asPieChart().addRange(sh.getRange(31, 1, CATEGORIES.length + 1, 2)).setNumHeaders(1).setOption('pieHole', 0.45), 19, 'This month by category (shared)');
  add(sh.newChart().asColumnChart().addRange(sh.getRange(1, 1, n, 1)).addRange(sh.getRange(1, 3, n, CATEGORIES.length)).setNumHeaders(1).setStacked(), 37, 'Each month by category (shared)');
  add(sh.newChart().asColumnChart().addRange(sh.getRange(16, 1, n, PEOPLE.length + 1)).setNumHeaders(1), 55, 'Who paid each month (shared)');
}

function personCharts_(sh) {
  if (sh.getCharts().length) return;
  const n = MONTHS_SHOWN + 1;
  const add = (b, row, title) => sh.insertChart(b.setPosition(row, 7, 0, 0).setOption('title', title).setOption('width', 620).setOption('height', 340).build());
  add(sh.newChart().asColumnChart().addRange(sh.getRange(1, 1, n, 4)).setNumHeaders(1), 1, 'Income vs spent vs budget, per pay period');
  add(sh.newChart().asBarChart().addRange(sh.getRange(16, 1, CATEGORIES.length + 1, 3)).setNumHeaders(1), 19, 'Budget vs spent by category (this pay period)');
  add(sh.newChart().asPieChart().addRange(sh.getRange(31, 1, CATEGORIES.length + 1, 2)).setNumHeaders(1).setOption('pieHole', 0.45), 37, 'Where my money went (this pay period)');
}
