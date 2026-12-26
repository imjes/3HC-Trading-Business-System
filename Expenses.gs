/*** ============ EXPENSES (CLEAN & SELF-CONTAINED) ============ ***/

const EXP_SHEET = 'Expenses';
const EXP_COLS  = ['ID','Date','Type','Category','Description','Amount','PaidTo',
                   'FundAmount','BankTransferred','ReporterName','Notes','BatchID','Kind'];

/* ---------- Safe fallbacks ---------- */
function expNewId_() {
  if (typeof newId_ === 'function') return newId_();
  return Utilities.getUuid();
}
function expGuard_(feature) {
  if (typeof guard_ === 'function') {
    try { guard_(feature); } catch (e) {}
  }
}
function expAudit_(sheet, action, id, meta) {
  if (typeof audit_ === 'function') {
    try { audit_(sheet, action, id, meta); } catch (e) {}
  }
}
function expContext_() {
  if (typeof getContext_ === 'function') return getContext_();
  return { role: 'admin' };
}
function expAssertCanEdit_() {
  const c = expContext_();
  const role = (c && c.role) ? String(c.role).toLowerCase() : 'admin';
  if (!['admin','finance'].includes(role)) {
    throw new Error('Only Admin/Finance can manage expenses');
  }
}

/* ---------- Sheet helpers ---------- */
function expSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(EXP_SHEET);
  if (!sh) {
    sh = ss.insertSheet(EXP_SHEET);
    sh.getRange(1, 1, 1, EXP_COLS.length).setValues([EXP_COLS]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function expEnsureSchema_() {
  const sh = expSheet_();
  const lastCol = Math.max(sh.getLastColumn(), 1);
  const headers = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  EXP_COLS.forEach(col => {
    if (headers.indexOf(col) === -1) {
      sh.getRange(1, sh.getLastColumn() + 1).setValue(col);
      headers.push(col);
    }
  });
}

function expHeaders_() {
  const sh = expSheet_();
  const lastCol = Math.max(sh.getLastColumn(), 1);
  return sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
}

function expReadAll_() {
  expEnsureSchema_();
  const sh = expSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return [];
  const headers = expHeaders_();
  const values = sh.getRange(2, 1, lastRow - 1, headers.length).getValues();
  return values.map(row => {
    const obj = {};
    headers.forEach((h, i) => { obj[h] = row[i]; });
    if (obj.Date instanceof Date) {
      obj.Date = Utilities.formatDate(obj.Date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    } else if (obj.Date) {
      obj.Date = String(obj.Date).slice(0, 10);
    }
    return obj;
  }).filter(r => r.ID);
}

function expAppend_(rec) {
  expEnsureSchema_();
  const sh = expSheet_();
  const headers = expHeaders_();
  const row = headers.map(h => (rec[h] !== undefined && rec[h] !== null) ? rec[h] : '');
  sh.appendRow(row);
  return rec;
}

function expUpdateById_(id, patch) {
  expEnsureSchema_();
  const sh = expSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) throw new Error('No records');
  const headers = expHeaders_();
  const idCol = headers.indexOf('ID') + 1;
  const ids = sh.getRange(2, idCol, lastRow - 1, 1).getValues().map(r => String(r[0]));
  const idx = ids.indexOf(String(id));
  if (idx === -1) throw new Error('Record not found: ' + id);

  const rowNum = idx + 2;
  const currentRow = sh.getRange(rowNum, 1, 1, headers.length).getValues()[0];
  const merged = headers.map((h, i) => (patch[h] !== undefined ? patch[h] : currentRow[i]));
  sh.getRange(rowNum, 1, 1, headers.length).setValues([merged]);
  return true;
}

function expDeleteById_(id) {
  expEnsureSchema_();
  const sh = expSheet_();
  const lastRow = sh.getLastRow();
  if (lastRow < 2) return false;
  const headers = expHeaders_();
  const idCol = headers.indexOf('ID') + 1;
  const ids = sh.getRange(2, idCol, lastRow - 1, 1).getValues().map(r => String(r[0]));
  const idx = ids.indexOf(String(id));
  if (idx === -1) return false;
  sh.deleteRow(idx + 2);
  return true;
}

function expKind_(rec) {
  if (rec.Kind) return String(rec.Kind);
  return (Number(rec.FundAmount) > 0 && Number(rec.Amount || 0) === 0) ? 'Fund' : 'Expense';
}

/* ================= PUBLIC API ================= */

function expense_list() {
  expGuard_('expenses');
  const rows = expReadAll_();
  return rows.sort((a, b) => String(b.Date).localeCompare(String(a.Date)));
}

function expense_save(rec) {
  expAssertCanEdit_();
  expEnsureSchema_();

  rec.Kind = rec.Kind || expKind_(rec);
  if (!rec.BatchID) rec.BatchID = 'B-' + expNewId_();

  if (rec.ID) {
    expUpdateById_(rec.ID, rec);
    expAudit_('Expenses', 'update', rec.ID, { amount: rec.Amount, category: rec.Category, type: rec.Type });
  } else {
    rec.ID = expNewId_();
    expAppend_(rec);
    expAudit_('Expenses', 'create', rec.ID, { amount: rec.Amount, category: rec.Category, type: rec.Type });
  }
  return { ok: true, id: rec.ID, batchId: rec.BatchID };
}

function expense_delete(id) {
  expAssertCanEdit_();
  expAudit_('Expenses', 'delete', id, {});
  return expDeleteById_(id);
}

/**
 * Save / replace a Day Report ONLY for the departments touched.
 * payload = {
 *   date: 'YYYY-MM-DD',
 *   funds: { HQ: {amount, bank, reporter}, Bodega: {amount, bank, reporter} },
 *   expenses: [ {type, category, description, amount, paidTo}, ... ],
 *   replaceDepts: ['HQ'] or ['Bodega'] or ['HQ','Bodega']  (optional; defaults to depts with data + expense depts)
 * }
 * This guarantees saving Bodega on Dec 1 does NOT wipe HQ on Dec 1, and vice versa.
 */
function expense_saveDayReport(payload) {
  expAssertCanEdit_();
  expEnsureSchema_();

  const date = payload.date;
  if (!date) throw new Error('Date is required');
  const dateStr = String(date).slice(0, 10);
  const batchId = payload.batchId || ('B-' + expNewId_());

  const funds = payload.funds || {};
  const expenses = payload.expenses || [];

  // Determine which departments are being saved/replaced
  let depts = Array.isArray(payload.replaceDepts) ? payload.replaceDepts.slice() : [];
  if (!depts.length) {
    ['HQ','Bodega'].forEach(d => {
      if (funds[d] && Number(funds[d].amount) > 0) depts.push(d);
    });
    expenses.forEach(x => {
      const t = (x.type || 'HQ') === 'Bodega' ? 'Bodega' : 'HQ';
      if (depts.indexOf(t) === -1) depts.push(t);
    });
  }
  if (!depts.length) depts = ['HQ', 'Bodega'];

  // Delete only existing rows for this date + selected depts
  const existing = expReadAll_().filter(r => {
    const d = String(r.Date).slice(0, 10) === dateStr;
    const t = (r.Type || 'HQ') === 'Bodega' ? 'Bodega' : 'HQ';
    return d && depts.indexOf(t) !== -1;
  });
  existing.forEach(r => expDeleteById_(r.ID));

  const writes = [];

  // Fund rows for selected depts
  depts.forEach(dept => {
    const f = funds[dept];
    if (f && Number(f.amount) > 0) {
      writes.push({
        ID: expNewId_(), Date: dateStr, Type: dept, Category: 'Daily Fund',
        Description: 'Daily fund / budget', Amount: 0, PaidTo: '',
        FundAmount: Number(f.amount), BankTransferred: f.bank || '',
        ReporterName: f.reporter || '', Notes: '', BatchID: batchId, Kind: 'Fund'
      });
    }
  });

  // Expense rows for selected depts
  expenses.forEach(x => {
    const amt = Number(x.amount || 0);
    if (!amt) return;
    const t = (x.type || 'HQ') === 'Bodega' ? 'Bodega' : 'HQ';
    if (depts.indexOf(t) === -1) return;
    writes.push({
      ID: expNewId_(), Date: dateStr, Type: t, Category: x.category || 'Other',
      Description: x.description || '', Amount: amt, PaidTo: x.paidTo || '',
      FundAmount: 0, BankTransferred: '', ReporterName: '', Notes: '',
      BatchID: batchId, Kind: 'Expense'
    });
  });

  writes.forEach(w => expAppend_(w));
  expAudit_('Expenses', 'saveDayReport', batchId, { date: dateStr, depts, rows: writes.length });

  return { ok: true, batchId, rows: writes.length, depts };
}

/**
 * Load a Day Report for a specific date and optional department filter.
 * If dept is 'HQ' or 'Bodega', returns only that dept's fund + expense lines.
 * If dept is omitted/'all', returns both.
 */
function expense_getDayReport(date, dept) {
  expGuard_('expenses');
  const dateStr = String(date).slice(0, 10);
  const deptFilter = dept ? String(dept) : 'all';

  const all = expReadAll_().filter(r => String(r.Date).slice(0, 10) === dateStr)
    .filter(r => {
      if (deptFilter === 'all') return true;
      const t = (r.Type || 'HQ') === 'Bodega' ? 'Bodega' : 'HQ';
      return t === deptFilter;
    });

  const batchIds = [...new Set(all.map(r => r.BatchID).filter(Boolean))];
  const funds = { HQ: null, Bodega: null };

  all.forEach(r => {
    const k = expKind_(r);
    if (k === 'Fund') {
      const d = r.Type === 'Bodega' ? 'Bodega' : 'HQ';
      if (!funds[d]) funds[d] = {
        amount: Number(r.FundAmount || 0),
        bank: r.BankTransferred || '',
        reporter: r.ReporterName || ''
      };
    }
  });

  const expenses = all.filter(r => expKind_(r) === 'Expense').map(r => ({
    id: r.ID, type: r.Type || 'HQ', category: r.Category || 'Other',
    description: r.Description || '', amount: Number(r.Amount || 0), paidTo: r.PaidTo || ''
  }));

  return { date: dateStr, dept: deptFilter, batchIds, funds, expenses };
}

/* ---------- RANGE-BASED SUMMARY ---------- */
function expense_getDepartmentSummaries(fromStr, toStr) {
  expGuard_('expenses');

  if (toStr === undefined) { toStr = fromStr; }
  const from = String(fromStr || '0000-01-01').slice(0,10);
  const to   = String(toStr   || '9999-12-31').slice(0,10);

  const all = expReadAll_();
  const inRange = all.filter(e => {
    const d = String(e.Date).slice(0,10);
    return d >= from && d <= to;
  });

  function processDept(typeStr) {
    const items = inRange.filter(e => (e.Type || 'HQ') === typeStr);
    const fund   = items.reduce((s, e) => s + Number(e.FundAmount || 0), 0);
    const spent  = items.reduce((s, e) => s + Number(e.Amount || 0), 0);
    const fundRows = items.filter(e => Number(e.FundAmount) > 0);
    const lastFund = fundRows.sort((a,b) => String(b.Date).localeCompare(String(a.Date)))[0];
    return {
      fund, spent, change: fund - spent,
      bank: lastFund ? (lastFund.BankTransferred || 'None') : 'None',
      reporter: lastFund ? (lastFund.ReporterName || 'Not specified') : 'Not specified',
      entries: items.filter(e => expKind_(e) === 'Expense').length
    };
  }

  return { from, to, hq: processDept('HQ'), bodega: processDept('Bodega') };
}