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
  try { fn(); SpreadsheetApp.flush(); return json(listAll(me)); }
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
