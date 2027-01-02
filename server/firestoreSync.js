import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const CONFIG_PATH = path.resolve(__dirname, '..', 'firebase-applet-config.json');

let cachedConfig = null;
function loadConfig() {
  if (cachedConfig) return cachedConfig;
  if (!fs.existsSync(CONFIG_PATH)) {
    throw new Error('Missing firebase-applet-config.json');
  }
  cachedConfig = JSON.parse(fs.readFileSync(CONFIG_PATH, 'utf8'));
  return cachedConfig;
}

export function getFirebasePublicConfig() {
  return loadConfig();
}

export const BOOTSTRAPPED_ADMIN_EMAIL = 'imjes24@gmail.com';
const ID_REGEX = /^[a-zA-Z0-9_\-]+$/;

function safeId(val, fallback = '') {
  const s = String(val ?? '').replace(/[^a-zA-Z0-9_\-]/g, '-').slice(0, 128);
  if (s && ID_REGEX.test(s)) return s;
  return fallback;
}

function safeStr(val, maxLen) {
  return String(val ?? '').slice(0, maxLen);
}

function safeNum(val, min = -1000000000, max = 1000000000, nonNegative = false) {
  const n = Number(val);
  if (!Number.isFinite(n)) return 0;
  const clamped = Math.min(max, Math.max(nonNegative ? 0 : min, n));
  return Math.round(clamped * 10000) / 10000;
}

function safeBool(val) {
  if (typeof val === 'boolean') return val;
  const s = String(val ?? '').toLowerCase().trim();
  return s === 'true' || s === 'yes' || s === '1';
}

function safeEnum(val, allowed, fallback) {
  const s = String(val ?? '').trim();
  return allowed.includes(s) ? s : fallback;
}

function safeEmail(val) {
  return safeStr(String(val ?? '').toLowerCase().trim(), 200);
}

function firestoreBaseUrl() {
  const cfg = loadConfig();
  return `https://firestore.googleapis.com/v1/projects/${encodeURIComponent(cfg.projectId)}/databases/${encodeURIComponent(cfg.firestoreDatabaseId)}/documents`;
}

function firestoreCommitUrl() {
  const cfg = loadConfig();
  return `https://firestore.googleapis.com/v1/projects/${encodeURIComponent(cfg.projectId)}/databases/${encodeURIComponent(cfg.firestoreDatabaseId)}/documents:commit`;
}

function firestoreRunQueryUrl() {
  const cfg = loadConfig();
  return `https://firestore.googleapis.com/v1/projects/${encodeURIComponent(cfg.projectId)}/databases/${encodeURIComponent(cfg.firestoreDatabaseId)}/documents:runQuery`;
}

function docName(collection, docId) {
  const cfg = loadConfig();
  return `projects/${cfg.projectId}/databases/${cfg.firestoreDatabaseId}/documents/${collection}/${docId}`;
}

export async function verifyFirebaseIdToken(idToken) {
  const tok = String(idToken || '').trim();
  if (!tok) return { ok: false, error: 'Missing Firebase ID token.' };
  const cfg = loadConfig();
  const url = `https://identitytoolkit.googleapis.com/v1/accounts:lookup?key=${encodeURIComponent(cfg.apiKey)}`;
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ idToken: tok })
  });
  if (!res.ok) {
    return { ok: false, error: 'Invalid or expired sign-in token.' };
  }
  const data = await res.json();
  const user = data?.users?.[0];
  if (!user || !user.localId || !user.email) {
    return { ok: false, error: 'Account information could not be verified.' };
  }
  if (!user.emailVerified) {
    return { ok: false, code: 'EMAIL_NOT_VERIFIED', error: 'Please verify your email address before signing in. Check your inbox for the verification link.' };
  }
  return {
    ok: true,
    uid: user.localId,
    email: String(user.email).toLowerCase().trim(),
    emailVerified: Boolean(user.emailVerified),
    name: user.displayName || String(user.email).split('@')[0],
    photoUrl: user.photoUrl || ''
  };
}

// ---------- Value Encoders / Decoders ----------
function toFirestoreValue(val) {
  if (val === null || val === undefined) return { nullValue: null };
  if (typeof val === 'boolean') return { booleanValue: val };
  if (typeof val === 'number') {
    if (!Number.isFinite(val)) return { integerValue: '0' };
    if (Number.isInteger(val)) return { integerValue: String(val) };
    return { doubleValue: val };
  }
  if (Array.isArray(val)) {
    return { arrayValue: { values: val.map((item) => toFirestoreValue(item)) } };
  }
  if (typeof val === 'object') {
    const fields = {};
    for (const [k, v] of Object.entries(val)) {
      if (v !== undefined) fields[k] = toFirestoreValue(v);
    }
    return { mapValue: { fields } };
  }
  return { stringValue: String(val) };
}

function toFirestoreFields(obj) {
  const fields = {};
  for (const [k, v] of Object.entries(obj)) {
    if (v !== undefined) fields[k] = toFirestoreValue(v);
  }
  return fields;
}

function fromFirestoreValue(v) {
  if (!v || typeof v !== 'object') return '';
  if ('stringValue' in v) return v.stringValue;
  if ('booleanValue' in v) return v.booleanValue;
  if ('integerValue' in v) return Number(v.integerValue);
  if ('doubleValue' in v) return Number(v.doubleValue);
  if ('timestampValue' in v) return v.timestampValue;
  if ('nullValue' in v) return '';
  if ('arrayValue' in v) {
    return (v.arrayValue?.values || []).map((item) => fromFirestoreValue(item));
  }
  if ('mapValue' in v) {
    const out = {};
    for (const [k, val] of Object.entries(v.mapValue?.fields || {})) {
      out[k] = fromFirestoreValue(val);
    }
    return out;
  }
  return '';
}

function fromFirestoreDoc(docObj) {
  const parts = String(docObj.name || '').split('/');
  const docId = parts[parts.length - 1] || '';
  const data = {};
  for (const [k, v] of Object.entries(docObj.fields || {})) {
    data[k] = fromFirestoreValue(v);
  }
  return { id: docId, data };
}

// ---------- Low-Level REST Helpers ----------
async function fsFetch(url, idToken, options = {}) {
  const res = await fetch(url, {
    ...options,
    headers: {
      Authorization: `Bearer ${idToken}`,
      'Content-Type': 'application/json',
      ...(options.headers || {})
    }
  });
  if (res.status === 404) return { ok: false, status: 404, notFound: true, data: null };
  const text = await res.text();
  let json = null;
  try { json = text ? JSON.parse(text) : null; } catch { json = null; }
  if (!res.ok) {
    const message = json?.error?.message || text || `Firestore HTTP ${res.status}`;
    return { ok: false, status: res.status, error: message, data: json };
  }
  return { ok: true, status: res.status, data: json };
}

export async function getDoc(idToken, collection, docId) {
  const url = `${firestoreBaseUrl()}/${encodeURIComponent(collection)}/${encodeURIComponent(docId)}`;
  const r = await fsFetch(url, idToken, { method: 'GET' });
  if (!r.ok) return r;
  return { ok: true, status: r.status, doc: fromFirestoreDoc(r.data) };
}

async function listCollectionBounded(idToken, collection, pageSize = 100, maxPages = 5) {
  const docs = [];
  let pageToken = '';
  for (let p = 0; p < maxPages; p++) {
    const qs = new URLSearchParams({ pageSize: String(pageSize) });
    if (pageToken) qs.set('pageToken', pageToken);
    const url = `${firestoreBaseUrl()}/${encodeURIComponent(collection)}?${qs.toString()}`;
    const r = await fsFetch(url, idToken, { method: 'GET' });
    if (!r.ok) return r;
    for (const d of r.data?.documents || []) docs.push(fromFirestoreDoc(d));
    pageToken = r.data?.nextPageToken || '';
    if (!pageToken) break;
  }
  return { ok: true, docs };
}

async function queryByField(idToken, collection, fieldName, fieldVal, limit = 100) {
  const body = {
    structuredQuery: {
      from: [{ collectionId: collection }],
      where: {
        fieldFilter: {
          field: { fieldPath: fieldName },
          op: 'EQUAL',
          value: toFirestoreValue(fieldVal)
        }
      },
      limit
    }
  };
  const r = await fsFetch(firestoreRunQueryUrl(), idToken, {
    method: 'POST',
    body: JSON.stringify(body)
  });
  if (!r.ok) return r;
  const docs = [];
  for (const row of Array.isArray(r.data) ? r.data : []) {
    if (row.document) docs.push(fromFirestoreDoc(row.document));
  }
  return { ok: true, docs };
}

async function commitWrites(idToken, writes) {
  if (!writes.length) return { ok: true, count: 0 };
  const CHUNK = 40;
  let total = 0;
  for (let i = 0; i < writes.length; i += CHUNK) {
    const slice = writes.slice(i, i + CHUNK);
    const r = await fsFetch(firestoreCommitUrl(), idToken, {
      method: 'POST',
      body: JSON.stringify({ writes: slice })
    });
    if (!r.ok) {
      return { ok: false, status: r.status, error: r.error, committed: total };
    }
    total += slice.length;
  }
  return { ok: true, count: total };
}

function buildCreateWrite(collection, docId, fieldsObj, timestampFields = ['createdAt', 'updatedAt']) {
  return {
    update: {
      name: docName(collection, docId),
      fields: toFirestoreFields(fieldsObj)
    },
    currentDocument: { exists: false },
    updateTransforms: timestampFields.map((fp) => ({
      fieldPath: fp,
      setToServerValue: 'REQUEST_TIME'
    }))
  };
}

function buildUpdateWrite(collection, docId, fieldsObj, mutableFieldNames, timestampField = 'updatedAt') {
  const picked = {};
  for (const key of mutableFieldNames) {
    if (key in fieldsObj) picked[key] = fieldsObj[key];
  }
  const maskFields = Object.keys(picked);
  const w = {
    update: {
      name: docName(collection, docId),
      fields: toFirestoreFields(picked)
    },
    updateMask: { fieldPaths: maskFields },
    currentDocument: { exists: true }
  };
  if (timestampField) {
    w.updateTransforms = [{ fieldPath: timestampField, setToServerValue: 'REQUEST_TIME' }];
  }
  return w;
}

function buildDeleteWrite(collection, docId) {
  return { delete: docName(collection, docId) };
}

// ---------- Sheet ↔ Firestore Schema Mappers (aligned 1:1 with firebase-blueprint.json) ----------
const SHEET_DEFS = {
  Employees: {
    collection: 'employees',
    idField: 'ID',
    headers: ['ID', 'EmpNo', 'Name', 'Position', 'Department', 'Rate', 'RateType', 'HireDate', 'Status', 'Email', 'Phone', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun', 'PayrollMode'],
    mutable: ['empNo', 'name', 'position', 'department', 'rate', 'rateType', 'hireDate', 'status', 'email', 'phone', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat', 'sun', 'payrollMode'],
    toDoc: (r, uid) => ({
      id: safeId(r.ID),
      empNo: safeStr(r.EmpNo, 40),
      name: safeStr(r.Name || 'Unnamed', 160) || 'Unnamed',
      position: safeStr(r.Position, 120),
      department: safeStr(r.Department, 120),
      rate: safeNum(r.Rate, 0, 1000000000, true),
      rateType: safeStr(r.RateType, 32),
      hireDate: safeStr(r.HireDate, 32),
      status: safeEnum(r.Status, ['Active', 'Inactive', 'Suspended'], 'Active'),
      email: safeEmail(r.Email),
      phone: safeStr(r.Phone, 40),
      mon: safeBool(r.Mon),
      tue: safeBool(r.Tue),
      wed: safeBool(r.Wed),
      thu: safeBool(r.Thu),
      fri: safeBool(r.Fri),
      sat: safeBool(r.Sat),
      sun: safeBool(r.Sun),
      payrollMode: safeStr(r.PayrollMode, 32),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', EmpNo: d.empNo || '', Name: d.name || '', Position: d.position || '',
      Department: d.department || '', Rate: Number(d.rate || 0), RateType: d.rateType || 'Daily',
      HireDate: d.hireDate || '', Status: d.status || 'Active', Email: d.email || '', Phone: d.phone || '',
      Mon: Boolean(d.mon), Tue: Boolean(d.tue), Wed: Boolean(d.wed), Thu: Boolean(d.thu),
      Fri: Boolean(d.fri), Sat: Boolean(d.sat), Sun: Boolean(d.sun), PayrollMode: d.payrollMode || 'Semi-Monthly'
    })
  },
  SuspensionLog: {
    collection: 'suspensionLog',
    idField: 'ID',
    headers: ['ID', 'EmpID', 'StartDate', 'EndDate', 'Reason', 'Status'],
    mutable: ['startDate', 'endDate', 'reason', 'status'],
    toDoc: (r, uid) => ({
      id: safeId(r.ID),
      empId: safeId(r.EmpID, 'UNKNOWN'),
      startDate: safeStr(r.StartDate, 32),
      endDate: safeStr(r.EndDate, 32),
      reason: safeStr(r.Reason, 500),
      status: safeStr(r.Status, 32),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', EmpID: d.empId || '', StartDate: d.startDate || '',
      EndDate: d.endDate || '', Reason: d.reason || '', Status: d.status || ''
    })
  },
  Attendance: {
    collection: 'attendance',
    idField: 'ID',
    headers: ['ID', 'EmpID', 'Date', 'TimeIn1', 'TimeOut1', 'Hours1', 'TimeIn2', 'TimeOut2', 'Hours2', 'TimeIn3', 'TimeOut3', 'Hours3', 'TotalHours', 'Status', 'Notes', 'SelfieIn1', 'SelfieOut1', 'SelfieIn2', 'SelfieOut2', 'SelfieIn3', 'SelfieOut3'],
    mutable: ['employeeEmail', 'date', 'timeIn1', 'timeOut1', 'hours1', 'timeIn2', 'timeOut2', 'hours2', 'timeIn3', 'timeOut3', 'hours3', 'totalHours', 'status', 'notes'],
    toDoc: (r, uid, empEmails) => ({
      id: safeId(r.ID),
      empId: safeId(r.EmpID, 'UNKNOWN'),
      employeeEmail: safeEmail(empEmails.get(r.EmpID) || ''),
      date: safeStr(r.Date, 32),
      timeIn1: safeStr(r.TimeIn1, 16),
      timeOut1: safeStr(r.TimeOut1, 16),
      hours1: safeNum(r.Hours1, 0, 24, true),
      timeIn2: safeStr(r.TimeIn2, 16),
      timeOut2: safeStr(r.TimeOut2, 16),
      hours2: safeNum(r.Hours2, 0, 24, true),
      timeIn3: safeStr(r.TimeIn3, 16),
      timeOut3: safeStr(r.TimeOut3, 16),
      hours3: safeNum(r.Hours3, 0, 24, true),
      totalHours: safeNum(r.TotalHours, 0, 48, true),
      status: safeStr(r.Status, 40),
      notes: safeStr(r.Notes, 500),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', EmpID: d.empId || '', Date: d.date || '',
      TimeIn1: d.timeIn1 || '', TimeOut1: d.timeOut1 || '', Hours1: d.hours1 ?? '',
      TimeIn2: d.timeIn2 || '', TimeOut2: d.timeOut2 || '', Hours2: d.hours2 ?? '',
      TimeIn3: d.timeIn3 || '', TimeOut3: d.timeOut3 || '', Hours3: d.hours3 ?? '',
      TotalHours: Number(d.totalHours || 0), Status: d.status || '', Notes: d.notes || '',
      SelfieIn1: '', SelfieOut1: '', SelfieIn2: '', SelfieOut2: '', SelfieIn3: '', SelfieOut3: ''
    })
  },
  LeaveRequests: {
    collection: 'leaveRequests',
    idField: 'ID',
    headers: ['ID', 'EmpID', 'Type', 'StartDate', 'EndDate', 'Days', 'Reason', 'Status', 'ApprovedBy', 'ApprovedAt'],
    mutable: ['type', 'startDate', 'endDate', 'days', 'reason', 'status', 'approvedBy', 'approvedAt'],
    toDoc: (r, uid, empEmails) => ({
      id: safeId(r.ID),
      empId: safeId(r.EmpID, 'UNKNOWN'),
      employeeEmail: safeEmail(empEmails.get(r.EmpID) || ''),
      type: safeStr(r.Type || 'Leave', 64) || 'Leave',
      startDate: safeStr(r.StartDate, 32),
      endDate: safeStr(r.EndDate, 32),
      days: safeNum(r.Days, 0, 365, true),
      reason: safeStr(r.Reason, 1000),
      status: safeEnum(r.Status, ['Pending', 'Approved', 'Rejected'], 'Pending'),
      approvedBy: safeStr(r.ApprovedBy, 200),
      approvedAt: safeStr(r.ApprovedAt, 64),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', EmpID: d.empId || '', Type: d.type || '', StartDate: d.startDate || '',
      EndDate: d.endDate || '', Days: Number(d.days || 0), Reason: d.reason || '',
      Status: d.status || 'Pending', ApprovedBy: d.approvedBy || '', ApprovedAt: d.approvedAt || ''
    })
  },
  Loans: {
    collection: 'loans',
    idField: 'ID',
    headers: ['ID', 'EmpID', 'Type', 'Amount', 'Balance', 'Installment', 'StartDate', 'Status', 'Notes'],
    mutable: ['type', 'amount', 'balance', 'installment', 'startDate', 'status', 'notes'],
    toDoc: (r, uid, empEmails) => ({
      id: safeId(r.ID),
      empId: safeId(r.EmpID, 'UNKNOWN'),
      employeeEmail: safeEmail(empEmails.get(r.EmpID) || ''),
      type: safeStr(r.Type || 'Cash Advance', 64) || 'Cash Advance',
      amount: safeNum(r.Amount, 0, 1000000000, true),
      balance: safeNum(r.Balance, 0, 1000000000, true),
      installment: safeNum(r.Installment, 0, 1000000000, true),
      startDate: safeStr(r.StartDate, 32),
      status: safeEnum(r.Status, ['Active', 'Paid', 'Cancelled'], 'Active'),
      notes: safeStr(r.Notes, 1000),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', EmpID: d.empId || '', Type: d.type || '', Amount: Number(d.amount || 0),
      Balance: Number(d.balance || 0), Installment: Number(d.installment || 0),
      StartDate: d.startDate || '', Status: d.status || 'Active', Notes: d.notes || ''
    })
  },
  Payroll: {
    collection: 'payroll',
    idField: 'ID',
    headers: ['ID', 'EmpID', 'PeriodStart', 'PeriodEnd', 'Hours', 'GrossPay', 'Deductions', 'LoanDeduct', 'NetPay', 'SSS', 'PhilHealth', 'PagIBIG', 'Status', 'GeneratedAt', 'PayslipUrl'],
    mutable: ['hours', 'grossPay', 'deductions', 'loanDeduct', 'netPay', 'sss', 'philHealth', 'pagIbig', 'status', 'generatedAt', 'payslipUrl'],
    toDoc: (r, uid, empEmails) => ({
      id: safeId(r.ID),
      empId: safeId(r.EmpID, 'UNKNOWN'),
      employeeEmail: safeEmail(empEmails.get(r.EmpID) || ''),
      periodStart: safeStr(r.PeriodStart, 32),
      periodEnd: safeStr(r.PeriodEnd, 32),
      hours: safeNum(r.Hours),
      grossPay: safeNum(r.GrossPay),
      deductions: safeNum(r.Deductions),
      loanDeduct: safeNum(r.LoanDeduct),
      netPay: safeNum(r.NetPay),
      sss: safeNum(r.SSS),
      philHealth: safeNum(r.PhilHealth),
      pagIbig: safeNum(r.PagIBIG),
      status: safeEnum(r.Status, ['Draft', 'Approved', 'Paid'], 'Draft'),
      generatedAt: safeStr(r.GeneratedAt, 64),
      payslipUrl: safeStr(r.PayslipUrl, 500),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', EmpID: d.empId || '', PeriodStart: d.periodStart || '', PeriodEnd: d.periodEnd || '',
      Hours: Number(d.hours || 0), GrossPay: Number(d.grossPay || 0), Deductions: Number(d.deductions || 0),
      LoanDeduct: Number(d.loanDeduct || 0), NetPay: Number(d.netPay || 0), SSS: Number(d.sss || 0),
      PhilHealth: Number(d.philHealth || 0), PagIBIG: Number(d.pagIbig || 0), Status: d.status || 'Draft',
      GeneratedAt: d.generatedAt || '', PayslipUrl: d.payslipUrl || ''
    })
  },
  Products: {
    collection: 'products',
    idField: 'ID',
    headers: ['ID', 'SKU', 'Name', 'Cost', 'BasePricePct', 'BasePrice', 'Stock', 'Status'],
    mutable: ['sku', 'name', 'cost', 'basePricePct', 'basePrice', 'stock', 'status'],
    toDoc: (r, uid) => ({
      id: safeId(r.ID),
      sku: safeStr(r.SKU, 64),
      name: safeStr(r.Name || 'Product', 200) || 'Product',
      cost: safeNum(r.Cost, 0, 1000000000, true),
      basePricePct: safeNum(r.BasePricePct, 0, 1000000000, true),
      basePrice: safeNum(r.BasePrice, 0, 1000000000, true),
      stock: safeNum(r.Stock),
      status: safeEnum(r.Status, ['Active', 'Inactive'], 'Active'),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', SKU: d.sku || '', Name: d.name || '', Cost: Number(d.cost || 0),
      BasePricePct: Number(d.basePricePct || 0), BasePrice: Number(d.basePrice || 0),
      Stock: Number(d.stock || 0), Status: d.status || 'Active'
    })
  },
  Sales: {
    collection: 'sales',
    idField: 'ID',
    headers: ['ID', 'Date', 'Type', 'ItemsJSON', 'Total', 'Discount', 'Customer', 'Contact', 'Address', 'Payment', 'Notes', 'Status', 'Salesperson'],
    mutable: ['date', 'type', 'items', 'total', 'discount', 'customer', 'contact', 'address', 'payment', 'notes', 'status', 'salesperson'],
    toDoc: (r, uid) => {
      let items = [];
      try {
        const parsed = typeof r.ItemsJSON === 'string' ? JSON.parse(r.ItemsJSON || '[]') : r.ItemsJSON;
        if (Array.isArray(parsed)) {
          items = parsed.slice(0, 50).map((it) => ({
            id: safeStr(it?.id, 64),
            name: safeStr(it?.name, 200),
            qty: safeNum(it?.qty, 0, 1000000, true),
            price: safeNum(it?.price, 0, 100000000, true),
            total: safeNum(it?.total, 0, 100000000, true)
          }));
        }
      } catch {
        items = [];
      }
      return {
        id: safeId(r.ID),
        date: safeStr(r.Date, 32),
        type: safeStr(r.Type, 32),
        items,
        total: safeNum(r.Total, 0, 1000000000, true),
        discount: safeNum(r.Discount, 0, 1000000000, true),
        customer: safeStr(r.Customer, 200),
        contact: safeStr(r.Contact, 100),
        address: safeStr(r.Address, 300),
        payment: safeStr(r.Payment, 64),
        notes: safeStr(r.Notes, 1000),
        status: safeStr(r.Status, 32),
        salesperson: safeStr(r.Salesperson, 160),
        ownerId: safeId(uid)
      };
    },
    fromDoc: (d) => ({
      ID: d.id || '', Date: d.date || '', Type: d.type || 'Invoice',
      ItemsJSON: JSON.stringify(Array.isArray(d.items) ? d.items : []),
      Total: Number(d.total || 0), Discount: Number(d.discount || 0),
      Customer: d.customer || '', Contact: d.contact || '', Address: d.address || '',
      Payment: d.payment || '', Notes: d.notes || '', Status: d.status || 'Paid',
      Salesperson: d.salesperson || ''
    })
  },
  Expenses: {
    collection: 'expenses',
    idField: 'ID',
    headers: ['ID', 'Date', 'Type', 'Category', 'Description', 'Amount', 'PaidTo', 'FundAmount', 'BankTransferred', 'ReporterName', 'Notes', 'BatchID', 'Kind'],
    mutable: ['date', 'type', 'category', 'description', 'amount', 'paidTo', 'fundAmount', 'bankTransferred', 'reporterName', 'notes', 'batchId', 'kind'],
    toDoc: (r, uid) => ({
      id: safeId(r.ID),
      date: safeStr(r.Date, 32),
      type: safeStr(r.Type, 40),
      category: safeStr(r.Category, 80),
      description: safeStr(r.Description, 500),
      amount: safeNum(r.Amount, 0, 1000000000, true),
      paidTo: safeStr(r.PaidTo, 160),
      fundAmount: safeNum(r.FundAmount, 0, 1000000000, true),
      bankTransferred: safeStr(r.BankTransferred, 80),
      reporterName: safeStr(r.ReporterName, 160),
      notes: safeStr(r.Notes, 1000),
      batchId: safeStr(r.BatchID, 64),
      kind: safeEnum(r.Kind, ['Expense', 'Fund'], 'Expense'),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', Date: d.date || '', Type: d.type || 'HQ', Category: d.category || '',
      Description: d.description || '', Amount: Number(d.amount || 0), PaidTo: d.paidTo || '',
      FundAmount: Number(d.fundAmount || 0), BankTransferred: d.bankTransferred || '',
      ReporterName: d.reporterName || '', Notes: d.notes || '', BatchID: d.batchId || '',
      Kind: d.kind || 'Expense'
    })
  },
  Announcements: {
    collection: 'announcements',
    idField: 'ID',
    headers: ['ID', 'Title', 'Body', 'Author', 'PostedAt', 'Pinned', 'MediaURL'],
    mutable: ['title', 'body', 'pinned', 'mediaUrl'],
    toDoc: (r, uid) => ({
      id: safeId(r.ID),
      title: safeStr(r.Title || 'Announcement', 200) || 'Announcement',
      body: safeStr(r.Body, 4000),
      author: safeStr(r.Author, 160),
      postedAt: safeStr(r.PostedAt, 64),
      pinned: safeBool(r.Pinned),
      mediaUrl: safeStr(r.MediaURL, 500),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', Title: d.title || '', Body: d.body || '', Author: d.author || '',
      PostedAt: d.postedAt || '', Pinned: Boolean(d.pinned), MediaURL: d.mediaUrl || ''
    })
  },
  ForumThreads: {
    collection: 'forumThreads',
    idField: 'ID',
    headers: ['ID', 'Title', 'Body', 'Author', 'PostedAt', 'Pinned', 'MediaURL'],
    mutable: ['title', 'body', 'mediaUrl'],
    toDoc: (r, uid) => ({
      id: safeId(r.ID),
      title: safeStr(r.Title || 'Thread', 200) || 'Thread',
      body: safeStr(r.Body, 4000),
      author: safeStr(r.Author, 160),
      postedAt: safeStr(r.PostedAt, 64),
      pinned: safeBool(r.Pinned),
      mediaUrl: safeStr(r.MediaURL, 500),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', Title: d.title || '', Body: d.body || '', Author: d.author || '',
      PostedAt: d.postedAt || '', Pinned: Boolean(d.pinned), MediaURL: d.mediaUrl || ''
    })
  },
  ForumPosts: {
    collection: 'forumPosts',
    idField: 'ID',
    headers: ['ID', 'ThreadID', 'Body', 'Author', 'PostedAt'],
    createOnly: true,
    timestampFields: ['createdAt'],
    toDoc: (r, uid) => ({
      id: safeId(r.ID),
      threadId: safeId(r.ThreadID, 'UNKNOWN'),
      body: safeStr(r.Body || '...', 3000) || '...',
      author: safeStr(r.Author, 160),
      postedAt: safeStr(r.PostedAt, 64),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', ThreadID: d.threadId || '', Body: d.body || '',
      Author: d.author || '', PostedAt: d.postedAt || ''
    })
  },
  AuditLog: {
    collection: 'auditLog',
    idField: 'ID',
    headers: ['ID', 'When', 'Email', 'Name', 'Role', 'Module', 'Action', 'RecordID', 'Details'],
    createOnly: true,
    timestampFields: ['createdAt'],
    toDoc: (r, uid) => ({
      id: safeId(r.ID),
      when: safeStr(r.When, 64),
      email: safeEmail(r.Email),
      name: safeStr(r.Name, 160),
      role: safeStr(r.Role, 32),
      module: safeStr(r.Module, 64),
      action: safeStr(r.Action, 64),
      recordId: safeStr(r.RecordID, 64),
      details: safeStr(r.Details, 2000),
      ownerId: safeId(uid)
    }),
    fromDoc: (d) => ({
      ID: d.id || '', When: d.when || '', Email: d.email || '', Name: d.name || '',
      Role: d.role || '', Module: d.module || '', Action: d.action || '',
      RecordID: d.recordId || '', Details: d.details || ''
    })
  }
};

// Dependency-ordered sheet sync (ForumThreads must precede ForumPosts)
const SYNC_ORDER = [
  'Employees',
  'SuspensionLog',
  'Attendance',
  'LeaveRequests',
  'Loans',
  'Payroll',
  'Products',
  'Sales',
  'Expenses',
  'Announcements',
  'ForumThreads',
  'ForumPosts',
  'AuditLog'
];

function buildEmpEmailMap(snap) {
  const map = new Map();
  for (const row of snap.sheets?.Employees || []) {
    if (row.ID) map.set(row.ID, safeEmail(row.Email));
  }
  return map;
}

export async function ensureUserAccountInFirestore(idToken, userInfo, desiredRole = 'employee', empId = '') {
  const { uid, email, name } = userInfo;
  const isBootAdmin = email === BOOTSTRAPPED_ADMIN_EMAIL;

  // Ensure bootstrapped admin marker exists.
  if (isBootAdmin) {
    const existingAdmin = await getDoc(idToken, 'admins', uid);
    if (existingAdmin.notFound) {
      await commitWrites(idToken, [
        buildCreateWrite('admins', uid, {
          email,
          grantedBy: safeId(uid)
        }, ['createdAt'])
      ]);
    }
  }

  const existingUser = await getDoc(idToken, 'users', uid);
  if (existingUser.ok && existingUser.doc) {
    return { ok: true, role: existingUser.doc.data.role || (isBootAdmin ? 'admin' : 'employee'), empId: existingUser.doc.data.empId || empId, isNew: false };
  }

  const assignedRole = isBootAdmin ? 'admin' : (desiredRole === 'admin' ? 'employee' : desiredRole);
  const safeRole = safeEnum(assignedRole, ['admin', 'hr', 'finance', 'employee', 'guest'], 'employee');
  const createRes = await commitWrites(idToken, [
    buildCreateWrite('users', uid, {
      email: safeEmail(email),
      role: safeRole,
      empId: safeId(empId, ''),
      name: safeStr(name || email.split('@')[0], 160),
      ownerId: safeId(uid)
    })
  ]);
  if (!createRes.ok) {
    return { ok: false, error: createRes.error };
  }
  return { ok: true, role: safeRole, empId: safeId(empId, ''), isNew: true };
}

export async function checkCloudSeeded(idToken) {
  const r = await getDoc(idToken, 'settings', 'seedState');
  if (r.ok && r.doc) {
    return { ok: true, seeded: true, seededAt: r.doc.data.value || '' };
  }
  if (r.notFound) {
    return { ok: true, seeded: false, seededAt: '' };
  }
  return { ok: false, seeded: false, error: r.error || 'Could not check cloud database status.' };
}

export async function pullAllFromFirestore(idToken, userInfo, role) {
  const privileged = role === 'admin' || role === 'hr' || role === 'finance';
  const resultSheets = {};
  const resultProps = {};

  for (const sheetName of SYNC_ORDER) {
    const def = SHEET_DEFS[sheetName];
    let res;
    if (sheetName === 'AuditLog') {
      if (role !== 'admin') continue;
      res = await listCollectionBounded(idToken, def.collection, 100, 3);
    } else if (sheetName === 'SuspensionLog') {
      if (role !== 'admin' && role !== 'hr') continue;
      res = await listCollectionBounded(idToken, def.collection, 100, 3);
    } else if (['Products', 'Sales', 'Expenses'].includes(sheetName)) {
      if (!privileged) continue;
      res = await listCollectionBounded(idToken, def.collection, 100, 5);
    } else if (['Announcements', 'ForumThreads', 'ForumPosts'].includes(sheetName)) {
      res = await listCollectionBounded(idToken, def.collection, 100, 3);
    } else if (sheetName === 'Employees') {
      res = privileged
        ? await listCollectionBounded(idToken, def.collection, 100, 3)
        : await queryByField(idToken, def.collection, 'email', userInfo.email, 20);
    } else {
      // Attendance, LeaveRequests, Loans, Payroll
      res = privileged
        ? await listCollectionBounded(idToken, def.collection, 100, 5)
        : await queryByField(idToken, def.collection, 'employeeEmail', userInfo.email, 100);
    }

    if (res && res.ok) {
      resultSheets[sheetName] = {
        headers: def.headers,
        rows: res.docs.map((d) => def.fromDoc(d.data))
      };
    } else if (res && !res.notFound) {
      console.warn(`[firestoreSync] pull ${sheetName} skipped:`, res.error);
    }
  }

  const settingsRes = await listCollectionBounded(idToken, 'settings', 50, 1);
  if (settingsRes.ok) {
    for (const d of settingsRes.docs) {
      if (d.id !== 'seedState' && d.data?.value !== undefined) {
        resultProps[d.id] = String(d.data.value);
      }
    }
  }

  return { ok: true, sheets: resultSheets, props: resultProps };
}

export async function seedAllToFirestore(idToken, uid, snapshot) {
  const already = await checkCloudSeeded(idToken);
  if (already.ok && already.seeded) {
    return { ok: true, alreadySeeded: true, seededAt: already.seededAt, written: 0 };
  }

  const empEmails = buildEmpEmailMap(snapshot);
  let totalWritten = 0;

  for (const sheetName of SYNC_ORDER) {
    const def = SHEET_DEFS[sheetName];
    const rows = snapshot.sheets?.[sheetName] || [];
    const writes = [];
    for (const row of rows) {
      const docId = safeId(row[def.idField]);
      if (!docId) continue;
      const fieldsObj = def.toDoc(row, uid, empEmails);
      writes.push(buildCreateWrite(def.collection, docId, fieldsObj, def.timestampFields || ['createdAt', 'updatedAt']));
    }
    if (writes.length) {
      const r = await commitWrites(idToken, writes);
      if (!r.ok) {
        // Ignore ALREADY_EXISTS on idempotent retry if seed was partially interrupted.
        const msg = String(r.error || '');
        if (!msg.includes('ALREADY_EXISTS')) {
          return { ok: false, error: `Failed seeding ${sheetName}: ${msg}`, written: totalWritten };
        }
      } else {
        totalWritten += r.count;
      }
    }
  }

  // Write global pricing settings + seedState sentinel.
  const settingWrites = [];
  for (const [key, value] of Object.entries(snapshot.props || {})) {
    const skey = safeId(key);
    if (!skey || skey === 'seedState') continue;
    settingWrites.push(buildCreateWrite('settings', skey, {
      key: skey,
      value: safeStr(value, 500),
      updatedBy: safeId(uid)
    }, ['updatedAt']));
  }
  const seededAt = new Date().toISOString();
  settingWrites.push(buildCreateWrite('settings', 'seedState', {
    key: 'seedState',
    value: seededAt,
    updatedBy: safeId(uid)
  }, ['updatedAt']));

  const setRes = await commitWrites(idToken, settingWrites);
  if (!setRes.ok && !String(setRes.error || '').includes('ALREADY_EXISTS')) {
    return { ok: false, error: `Failed saving settings: ${setRes.error}`, written: totalWritten };
  }
  totalWritten += setRes.count || 0;

  return { ok: true, alreadySeeded: false, seededAt, written: totalWritten };
}

export async function syncSnapshotDiffToFirestore(idToken, uid, beforeSnap, afterSnap) {
  const prevEmpEmails = buildEmpEmailMap(beforeSnap);
  const empEmails = buildEmpEmailMap(afterSnap);
  let totalWrites = 0;
  const errors = [];

  for (const sheetName of SYNC_ORDER) {
    const def = SHEET_DEFS[sheetName];
    const beforeRows = beforeSnap.sheets?.[sheetName] || [];
    const afterRows = afterSnap.sheets?.[sheetName] || [];

    const beforeMap = new Map();
    for (const r of beforeRows) {
      const id = safeId(r[def.idField]);
      if (id) beforeMap.set(id, r);
    }
    const afterMap = new Map();
    for (const r of afterRows) {
      const id = safeId(r[def.idField]);
      if (id) afterMap.set(id, r);
    }

    const writes = [];

    for (const [id, row] of afterMap) {
      const prev = beforeMap.get(id);
      if (!prev) {
        const docObj = def.toDoc(row, uid, empEmails);
        writes.push(buildCreateWrite(def.collection, id, docObj, def.timestampFields || ['createdAt', 'updatedAt']));
      } else if (!def.createOnly) {
        const prevDoc = def.toDoc(prev, uid, prevEmpEmails);
        const nextDoc = def.toDoc(row, uid, empEmails);
        const changed = def.mutable.filter((field) => JSON.stringify(prevDoc[field]) !== JSON.stringify(nextDoc[field]));
        if (changed.length > 0) {
          writes.push(buildUpdateWrite(def.collection, id, nextDoc, changed, 'updatedAt'));
        }
      }
    }

    if (!def.createOnly) {
      for (const id of beforeMap.keys()) {
        if (!afterMap.has(id)) {
          writes.push(buildDeleteWrite(def.collection, id));
        }
      }
    }

    if (writes.length) {
      const r = await commitWrites(idToken, writes);
      if (!r.ok) {
        console.warn(`[firestoreSync] diff sync ${sheetName} failed (${r.status}):`, r.error);
        errors.push({ sheet: sheetName, status: r.status || 0, error: r.error || 'Unknown Firestore error' });
      } else {
        totalWrites += r.count;
      }
    }
  }

  // Sync changed scriptProps -> settings collection.
  const propWrites = [];
  const beforeProps = beforeSnap.props || {};
  const afterProps = afterSnap.props || {};
  for (const [key, val] of Object.entries(afterProps)) {
    const skey = safeId(key);
    if (!skey || skey === 'seedState') continue;
    if (!(skey in beforeProps)) {
      propWrites.push(buildCreateWrite('settings', skey, {
        key: skey,
        value: safeStr(val, 500),
        updatedBy: safeId(uid)
      }, ['updatedAt']));
    } else if (String(beforeProps[skey]) !== String(val)) {
      propWrites.push(buildUpdateWrite('settings', skey, {
        value: safeStr(val, 500),
        updatedBy: safeId(uid)
      }, ['value', 'updatedBy'], 'updatedAt'));
    }
  }
  if (propWrites.length) {
    const r = await commitWrites(idToken, propWrites);
    if (!r.ok) {
      console.warn(`[firestoreSync] settings diff sync failed (${r.status}):`, r.error);
      errors.push({ sheet: 'settings', status: r.status || 0, error: r.error || 'Unknown Firestore error' });
    } else {
      totalWrites += r.count;
    }
  }

  return { ok: errors.length === 0, writes: totalWrites, errors };
}
