/**
 * SplitBook – Google Apps Script backend
 * Paste this into Extensions > Apps Script of your Google Sheet.
 *
 * After pasting: pick "setup" at the top and press Run once (it adds the new
 * "Owed" tab), then Deploy > Manage deployments > Edit > Version: New version > Deploy.
 *
 * ===== EDIT THESE =====
 */
const PEOPLE = ['kahaf', 'fehmida'];          // exactly two names, e.g. ['kahaf', 'fehmida']
const PIN = 'CHANGE-ME';                     // shared secret – change it! Both phones enter this once.
const CURRENCY = 'KRW';                 // KRW, USD, EUR, .. .
const CATEGORIES = ['Groceries', 'Food & Dining', 'Rent', 'Utilities', 'Household', 'House Items', 'Transport', 'Personal', 'Other'];
/* ====================== */

const EXP = 'Expenses';
const SET = 'Settlements';
const OWED = 'Owed';
const EXP_HEADERS = ['ID', 'Created', 'Date', 'Paid By', 'Category', 'Amount', 'Split', 'Note', 'Month'];
const SET_HEADERS = ['ID', 'Created', 'Date', 'From', 'To', 'Amount', 'Note'];
// Money owed with friends outside the split. Owner = whose list it is.
// Direction: "in" = someone pays the owner, "out" = the owner pays someone. Status: "open" or "paid".
const OWED_HEADERS = ['ID', 'Created', 'Due', 'Owner', 'Direction', 'Person', 'Amount', 'Note', 'Status', 'Paid On'];
// Split values: "split" = 50/50, "personal" = only the payer's, "full" = paid entirely for the other person

/** Run this ONCE from the editor (select "setup" and press Run) to create the tabs. Safe to run again. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  [[EXP, EXP_HEADERS], [SET, SET_HEADERS], [OWED, OWED_HEADERS]].forEach(([name, headers]) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(headers);
      sh.setFrozenRows(1);
      sh.getRange(1, 1, 1, headers.length).setFontWeight('bold');
    }
    sh.getRange('C:C').setNumberFormat('@'); // keep dates as plain yyyy-mm-dd text
    if (name === EXP) sh.getRange('I:I').setNumberFormat('@');
    if (name === OWED) sh.getRange('J:J').setNumberFormat('@');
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
    if (String(p.pin) !== String(PIN)) throw new Error('Wrong PIN');
    switch (p.action) {
      case 'list': return json(listAll());
      case 'add': return withLock(() => addExpense(p));
      case 'delete': return withLock(() => deleteRow(p.sheet === 'settlement' ? SET : EXP, p.id));
      case 'settle': return withLock(() => addSettlement(p));
      case 'owedAdd': return withLock(() => addOwed(p));
      case 'owedPaid': return withLock(() => markOwedPaid(p.id));
      case 'owedDelete': return withLock(() => deleteRow(OWED, p.id));
      default: return json({ ok: true, message: 'SplitBook is running' });
    }
  } catch (err) {
    return json({ ok: false, error: String(err.message || err) });
  }
}

function withLock(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { fn(); SpreadsheetApp.flush(); return json(listAll()); }
  finally { lock.releaseLock(); }
}

function addExpense(p) {
  const amount = Number(p.amount);
  if (!(amount > 0)) throw new Error('Amount must be more than 0');
  if (PEOPLE.indexOf(p.paidBy) < 0) throw new Error('Unknown payer: ' + p.paidBy);
  const split = ['split', 'personal', 'full'].indexOf(p.split) >= 0 ? p.split : 'split';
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

function addOwed(p) {
  const amount = Number(p.amount);
  const person = String(p.person || '').trim();
  if (!(amount > 0)) throw new Error('Amount must be more than 0');
  if (!person) throw new Error('Enter a name');
  if (PEOPLE.indexOf(p.owner) < 0) throw new Error('Choose your name in Settings first');
  if (p.dir !== 'in' && p.dir !== 'out') throw new Error('Pick who owes whom');
  const due = /^\d{4}-\d{2}-\d{2}$/.test(String(p.due || '')) ? String(p.due) : ''; // due date is optional
  sheet(OWED).appendRow([
    Utilities.getUuid(), new Date(), due, p.owner, p.dir, person, amount, String(p.note || ''), 'open', '',
  ]);
}

function markOwedPaid(id) {
  const sh = sheet(OWED);
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = ids.length - 1; i >= 1; i--) {
    if (ids[i][0] === id) { sh.getRange(i + 1, 9, 1, 2).setValues([['paid', cleanDate('')]]); return; }
  }
  throw new Error('Entry not found');
}

function deleteRow(name, id) {
  const sh = sheet(name);
  const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = ids.length - 1; i >= 1; i--) {
    if (ids[i][0] === id) { sh.deleteRow(i + 1); return; }
  }
  throw new Error('Entry not found');
}

function listAll() {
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
    people: PEOPLE, currency: CURRENCY, categories: CATEGORIES,
    expenses: rows(EXP).map(r => ({ id: r[0], created: t(r[1]), date: d(r[2]), paidBy: r[3], category: r[4], amount: Number(r[5]), split: r[6], note: r[7] })),
    settlements: rows(SET).map(r => ({ id: r[0], created: t(r[1]), date: d(r[2]), from: r[3], to: r[4], amount: Number(r[5]), note: r[6] })),
    // Until setup() has been run again there is no Owed tab; the app then shows a "one more step" note.
    owed: ss.getSheetByName(OWED) ? rows(OWED).map(r => ({ id: r[0], created: t(r[1]), due: d(r[2]), owner: r[3], dir: r[4], person: String(r[5]), amount: Number(r[6]), note: String(r[7]), status: r[8] || 'open', paidOn: d(r[9]) })) : undefined,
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
